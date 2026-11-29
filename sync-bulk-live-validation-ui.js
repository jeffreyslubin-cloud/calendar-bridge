// Explicitly gated Slice 9 live validation. Maximum three new Outlook
// appointments per approval. Ordinary sync remains the default and untouched.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const get=id=>document.getElementById(id);
const destination=get('googleCalendarId'),reviewButton=get('bulkLiveReviewButton');
const applyButton=get('bulkLiveApplyButton'),approve=get('bulkLiveApprove');
const status=get('bulkLiveStatus'),progress=get('bulkLiveProgress');
if(!destination||!reviewButton||!applyButton||!approve||!status||!progress)return;
let reviewed=null,busy=false;
function invalidate(){
 reviewed=null;approve.checked=false;applyButton.disabled=true;
 progress.value=0;progress.max=3;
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
   if(active.length!==googleEvents.length||
      active.some(x=>!googleEvents.some(y=>y.id===x.id)))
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
 const engine=window.CalendarBridgeBulkEngine.makeEngine({
   accountId:acct,calendarId,deviceId,store,journal,
   readOutlook,readGoogle,reader,stager,committer,writer,
   subtle:crypto.subtle,runExclusive:scope.run,authorizeGroup
 });
 return {engine,profiler};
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
   reviewed={...review,accountId:acct};
   const first=review.preview.map(x=>x.summary+' ('+x.start+')').join('; ');
   status.textContent='LIVE TEST ONLY: '+review.newCount+
     ' new appointment(s) found. Up to '+Math.min(3,review.newCount)+
     ' will be created in your selected Google calendar: '+first+
     '. All other appointments remain unchanged. '+profiler.format();
   applyButton.disabled=false;
 }catch(e){
   status.textContent='Review stopped: '+(e?.message||String(e))+
     '. No appointments changed.';
 }finally{busy=false;reviewButton.disabled=false;}
});
applyButton.addEventListener('click',async()=>{
 if(busy||!reviewed||!approve.checked||
   reviewed.calendarId!==destination.value.trim()){
   status.textContent='Review exact appointments and approve the test first.';
   return;
 }
 const review=reviewed;invalidate();busy=true;
 reviewButton.disabled=true;applyButton.disabled=true;
 let confirmed=0;
 status.textContent='LIVE TEST running: max THREE new appointments. Keep popup open…';
 try{
   const t=await token(),acct=await account(t);
   if(acct!==review.accountId)throw Error('Google account changed');
   const {engine,profiler}=await setup(t,acct,review.calendarId);
   const result=await engine.run({review,approved:true,
     maxGroups:1,groupSize:3,onProgress:p=>{
       confirmed=p.created;progress.value=confirmed;
       status.textContent='Confirmed '+confirmed+
         ' Google appointment(s) in the live test…';
     }});
   status.textContent='Live bulk test '+result.state+': '+
     result.created+' verified and mapped. '+
     (result.state==='halted'?'STOP: '+result.reason+
      '. Recover pending items before attempting any additional sync.':
      'Review your Google calendar and rerun read-only sync review.')+
      ' '+profiler.format();
 }catch(e){
   status.textContent='Live test STOPPED after up to '+confirmed+
     ' confirmed: '+(e.message||String(e))+
     '. Do not retry blindly; inspect pending history.';
 }finally{busy=false;reviewButton.disabled=false;}
});
});
