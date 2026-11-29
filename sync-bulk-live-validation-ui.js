// Explicitly gated Slice 9 live validation. Up to 200 explicitly reviewed new Outlook
// appointments per approval. Ordinary sync remains the default and untouched.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const get=id=>document.getElementById(id);
const destination=get('googleCalendarId'),reviewButton=get('bulkLiveReviewButton');
const applyButton=get('bulkLiveApplyButton'),approve=get('bulkLiveApprove');
const status=get('bulkLiveStatus'),progress=get('bulkLiveProgress');
const approvalRow=approve.closest('label');
const recoveryReviewButton=get('bulkRecoveryReviewButton');
const recoveryApplyButton=get('bulkRecoveryApplyButton');
const recoveryApprove=get('bulkRecoveryApprove');
const recoveryStatus=get('bulkRecoveryStatus');
if(!destination||!reviewButton||!applyButton||!approve||!status||!progress)return;
let reviewed=null,recoveryReviewed=null,busy=false;
function invalidate(){
 reviewed=null;approve.checked=false;applyButton.disabled=true;
 if(approvalRow)approvalRow.hidden=true;
 applyButton.hidden=true;progress.hidden=true;
 const proposed=get('bulkLiveProposedPanel');
 if(proposed)proposed.hidden=true;
 recoveryReviewed=null;
 if(recoveryApprove)recoveryApprove.checked=false;
 if(recoveryApplyButton)recoveryApplyButton.disabled=true;
 progress.value=0;progress.max=1;
}
destination.addEventListener('input',invalidate);
for(const key of ['timezone','exportDays','calendarName',
 'includeDeclined','includeOOO']){
 const el=get(key);
 if(el)el.addEventListener('change',invalidate);
}
async function token(){
 const value=await chrome.identity.getAuthToken({interactive:true});
 const t=typeof value==='string'?value:value?.token;
 if(!t)throw Error('Google authentication required');
 return t;
}
async function account(t){
 const response=await fetch(
  'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
  {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
 if(!response.ok)throw Error('Google account verification HTTP '+response.status);
 const id=(await response.json()).id;
 if(!id)throw Error('Google account identity unavailable');
 return id;
}
async function outlookPreview(){
 const [tab]=await chrome.tabs.query({active:true,currentWindow:true});
 if(!tab?.id)throw Error('Open Outlook Calendar first');
 return new Promise((resolve,reject)=>{
  chrome.tabs.sendMessage(tab.id,{
   action:'exportCalendar',destination:'preview',
   timezone:get('timezone').value,
   exportDays:Number(get('exportDays').value),
   calendarName:get('calendarName').value.trim()||null,
   includeDeclined:get('includeDeclined').checked,
   includeOOO:get('includeOOO').checked
  },r=>{
   if(chrome.runtime.lastError||!r?.success||
      r.delivery!=='preview'||!r.ics)
    reject(Error(r?.error||'Outlook extraction failed'));
   else resolve(r);
  });
 });
}
async function setup(t,acct,calendarId){
 const profiler=window.CalendarBridgeSyncProfiler.makeProfiler();
 const measure=(name,fn)=>profiler.measure(name,fn);
 const journal=window.CalendarBridgeHistoryJournal;
 const rawStore=window.CalendarBridgeDriveJournal.makeStore(
   fetch,t,journal,()=>crypto.randomUUID());
 const store=profiler.wrap(
   profiler.wrap(rawStore,'read','history-read'),
   'append','history-append');
 const rawBackup=window.CalendarBridgeBackup.makeBackup(fetch,t);
 const backup=profiler.wrap(rawBackup,'verify','google-verify');
 const reader=profiler.wrap(
   window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId),
   'getById','calendar-lookup');
 const rawWriter=window.CalendarBridgeBulkInsert.makeWriter(
   fetch,t,calendarId,()=>crypto.randomUUID());
 const writer=profiler.wrap(rawWriter,'insertGroup','calendar-create');
 const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
   chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
 const browserLock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
 const scope=window.CalendarBridgeBulkLock.makeScope({
   accountId:acct,calendarId,
   runExclusive:(a,c,fn)=>browserLock.runExclusive(a,c,fn)
 });
 const stager=window.CalendarBridgeBulkIntent.makeStager({
   accountId:acct,calendarId,deviceId,store,journal,
   planner:window.CalendarBridgeSync,subtle:crypto.subtle,
   runExclusive:scope.within
 });
 const committer=window.CalendarBridgeBulkCommit.makeCommitter({
   accountId:acct,calendarId,deviceId,store,journal,
   planner:window.CalendarBridgeSync,reader,subtle:crypto.subtle,
   runExclusive:scope.within
 });
 async function readOutlook(){
   const p=await measure('outlook',outlookPreview);
   if(p?.skippedCount!==0||!Number.isSafeInteger(p.eventCount)||
      p.eventCount<1)throw Error('Outlook export is incomplete');
   const events=window.CalendarBridgePreview.parseICS(p.ics);
   if(events.length!==p.eventCount)
     throw Error('Outlook export count mismatch');
   return {complete:true,events};
 }
 async function readGoogle(){
   const g=await measure('google',()=>backup.capture(calendarId));
   if(g?.calendar?.id!==calendarId||
      g.backup?.calendar?.id!==calendarId||
      g.eventCount!==g.backup?.events?.length||
      !/^[a-f0-9]{64}$/.test(g.sha256||'')||
      g.backup.checksum?.value!==g.sha256)
     throw Error('Incomplete Google calendar scan');
   await backup.verify(g.backup);
   window.CalendarBridgeGoogleEventView.noActiveRecurrences(g.backup.events);
   // A backup retains cancelled recurrence exceptions, but the planner
   // operates only on active standalone calendar events.
   const active=window.CalendarBridgeGoogleEventView.active(g.backup.events);
   return {complete:true,calendarId,accessRole:g.calendar.accessRole,
      events:active};
 }
 async function authorizeGroup({events,googleEvents}){
   // Independently verify a fresh full destination backup and invoke
   // the same write gate used by the ordinary single-appointment workflow.
   const g=await measure('google',()=>backup.capture(calendarId));
   if(g?.calendar?.id!==calendarId||
      g.backup?.calendar?.id!==calendarId||
      g.eventCount!==g.backup?.events?.length||
      g.backup.checksum?.value!==g.sha256)
      throw Error('Google backup changed or incomplete');
   await backup.verify(g.backup);
   const active=window.CalendarBridgeGoogleEventView.active(g.backup.events);
   if(window.CalendarBridgeBulkEngine.googleKey(active)!==
      window.CalendarBridgeBulkEngine.googleKey(googleEvents))
      throw Error('Google changed during batch approval');
   const permit={schema:1,userApproved:true,accountId:acct,calendarId,
      calendarName:g.calendar.summary,
      destination:{id:calendarId,summary:g.calendar.summary,
        accessRole:g.calendar.accessRole},
      backup:{verified:true,accountId:acct,calendarId,
        backupId:'sync-sha256:'+g.sha256,checksum:g.sha256,
        eventCount:g.eventCount},
      scan:{completeOutlook:true,completeGoogle:true,
        outlookCount:events.length,googleCount:active.length}};
   window.CalendarBridgeWriteGate.assertAuthorized(permit,acct,calendarId);
 }
 const recovery=window.CalendarBridgeBulkRecovery.makeRecovery({
   accountId:acct,calendarId,deviceId,store,journal,reader,committer,
   readGoogle,subtle:crypto.subtle,runExclusive:scope.run
 });
 const engine=window.CalendarBridgeBulkEngine.makeEngine({
   accountId:acct,calendarId,deviceId,store,journal,
   readOutlook,readGoogle,reader,stager,committer,writer,
   subtle:crypto.subtle,runExclusive:scope.run,authorizeGroup
 });
 return {engine,recovery,profiler};
}
reviewButton.addEventListener('click',async()=>{
 if(busy)return;
 invalidate();busy=true;reviewButton.disabled=true;
 status.textContent='Reviewing new Outlook appointments (read-only)…';
 try{
   const calendarId=destination.value.trim();
   if(!calendarId||calendarId==='primary')
     throw Error('Select the resolved Google calendar ID');
   const t=await token(),acct=await account(t);
   const {engine,profiler}=await setup(t,acct,calendarId);
   const review=await engine.inspect();
   if(!review.ready)
     throw Error('Import blocked: '+review.blockers.join(', '));
   if(review.newCount<1){
     status.textContent='No NEW appointments to import. Your existing Google appointments are unchanged. '+profiler.format();
     return;
   }
   if(review.newCount>200||!Array.isArray(review.proposed)||
     review.proposed.length!==review.newCount)
     throw Error('More than 200 new appointments: use a smaller Outlook range and review again');
   reviewed={...review,accountId:acct};
   const list=get('bulkLiveProposedList');
   if(!list)throw Error('Complete approval list unavailable');
   list.replaceChildren();
   for(const [i,e] of review.proposed.entries()){
     const line=document.createElement('li');
     line.textContent=(i+1)+'. '+e.summary+' — '+e.start+
       (e.end?' to '+e.end:'');
     list.appendChild(line);
   }
   get('bulkLiveProposedPanel').hidden=false;
   progress.max=review.newCount;
   status.textContent='BULK IMPORT REVIEW: '+review.newCount+
     ' NEW appointment(s). Inspect the complete list below. '+
     'Existing appointments, manual edits and deletions will be unchanged. '+
     profiler.format();
   applyButton.disabled=false;
   if(approvalRow)approvalRow.hidden=false;
   applyButton.hidden=false;progress.hidden=false;
 }catch(e){
   status.textContent='Review stopped: '+(e?.message||String(e))+
     '. No appointments changed.';
 }finally{busy=false;reviewButton.disabled=false;}
});
applyButton.addEventListener('click',async()=>{
 if(busy||!reviewed||!approve.checked||
   reviewed.calendarId!==destination.value.trim()){
   status.textContent='Review the complete appointment list and approve the import first.';
   return;
 }
 const review=reviewed;invalidate();progress.max=review.newCount;
 progress.hidden=false;busy=true;
 reviewButton.disabled=true;applyButton.disabled=true;
 let confirmed=0;
 status.textContent='Bulk import running: '+review.newCount+' approved new appointments. Keep popup open…';
 try{
   const t=await token(),acct=await account(t);
   if(acct!==review.accountId)throw Error('Google account changed');
   const {engine,profiler}=await setup(t,acct,review.calendarId);
   const result=await engine.run({review,approved:true,
     maxGroups:Math.ceil(review.newCount/10),groupSize:10,onProgress:p=>{
       confirmed=p.created;progress.value=confirmed;
       status.textContent='Confirmed '+confirmed+
         ' of '+review.newCount+' approved Google appointments…';
     }});
   status.textContent='Bulk import '+result.state+': '+
     result.created+' verified and mapped. '+
     (result.state==='halted'?'STOP: '+result.reason+
      '. Recover pending items before attempting any additional sync.':
      'Review your Google calendar and rerun read-only sync review.')+
      ' '+profiler.format();
 }catch(e){
   status.textContent='Bulk import STOPPED after '+confirmed+
     ' confirmed: '+(e.message||String(e))+
     '. Do not retry blindly; inspect pending history.';
 }finally{busy=false;reviewButton.disabled=false;}
});

if(recoveryReviewButton&&recoveryApplyButton&&recoveryApprove&&recoveryStatus){
 recoveryReviewButton.addEventListener('click',async()=>{
  if(busy)return;
  invalidate();busy=true;recoveryReviewButton.disabled=true;
  recoveryStatus.textContent='Inspecting pending Google IDs (read-only)…';
  try{
   const calendarId=destination.value.trim();
   if(!calendarId||calendarId==='primary')throw Error('Select resolved calendar ID');
   const t=await token(),acct=await account(t);
   const {recovery,profiler}=await setup(t,acct,calendarId);
   const review=await recovery.inspect();
   if(review.updatePending)throw Error('Pending updates need ordinary recovery');
   if(!review.count){
    recoveryStatus.textContent='No pending new appointments to recover. '+profiler.format();
    return;
   }
   if(review.count>10)
    throw Error('More than ten pending appointments; manual review required');
   recoveryReviewed={...review,accountId:acct};
   recoveryStatus.textContent='Pending creations: '+review.count+
     '. This recovery ONLY checks Google events by ID and records verified mappings. '+
     'It NEVER creates appointments. '+profiler.format();
   recoveryApplyButton.disabled=false;
  }catch(e){
   recoveryStatus.textContent='Recovery review stopped: '+(e.message||String(e));
  }finally{busy=false;recoveryReviewButton.disabled=false;}
 });
 recoveryApplyButton.addEventListener('click',async()=>{
  if(busy||!recoveryReviewed||!recoveryApprove.checked||
     recoveryReviewed.calendarId!==destination.value.trim()){
   recoveryStatus.textContent='Review pending items and explicitly approve recovery.';
   return;
  }
  const review=recoveryReviewed;
  invalidate();busy=true;recoveryReviewButton.disabled=true;
  recoveryStatus.textContent='Reconciling Google events by ID; no new writes…';
  try{
   const t=await token(),acct=await account(t);
   if(acct!==review.accountId)throw Error('Google account changed');
   const {recovery,profiler}=await setup(t,acct,review.calendarId);
   const result=await recovery.recover({review,approved:true});
   recoveryStatus.textContent='GET-only recovery '+result.state+': '+
    result.verified+' mapping(s) confirmed; '+result.unresolved.length+
    ' still unresolved. '+profiler.format();
  }catch(e){
   recoveryStatus.textContent='Recovery STOPPED: '+(e.message||String(e))+
    '. Do not start a new bulk import until pending items are resolved.';
  }finally{busy=false;recoveryReviewButton.disabled=false;}
 });
}

});
