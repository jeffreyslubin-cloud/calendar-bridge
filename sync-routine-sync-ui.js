// Primary routine sync UI: one review, one explicit approval.
// Source-origin changes may be inserted/conditionally updated; Google
// manual corrections/deletions remain untouched. Never deletes Google events.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const reviewButton=document.getElementById('syncNowReviewButton');
const applyButton=document.getElementById('syncNowApplyButton');
const consent=document.getElementById('syncNowApprove');
const status=document.getElementById('syncNowStatus');
const progress=document.getElementById('syncNowProgress');
const approvalRow=consent.closest('label');
if(!idInput||!reviewButton||!applyButton||!consent||!status||!progress)return;
let review=null,busy=false;
function invalidate(){
  review=null;consent.checked=false;applyButton.disabled=true;
  progress.value=0;
  if(approvalRow)approvalRow.hidden=true;
  progress.hidden=true;applyButton.hidden=true;
}
idInput.addEventListener('input',invalidate);
for(const key of ['timezone','exportDays','calendarName',
  'includeDeclined','includeOOO']){
  const field=document.getElementById(key);
  if(field)field.addEventListener('change',invalidate);
}
function settingsSnapshot(){
  return JSON.stringify(['timezone','exportDays','calendarName',
    'includeDeclined','includeOOO'].map(id=>{
      const element=document.getElementById(id);
      return element?.type==='checkbox'?element.checked:element?.value;
    }));
}
async function activeOutlookTab(){
  const [tab]=await chrome.tabs.query({active:true,currentWindow:true});
  const host=tab?.url?new URL(tab.url).hostname.toLowerCase():'';
  const allowed=['outlook.office.com','outlook.office365.com',
    'outlook.live.com','outlook.cloud.microsoft',
    'outlook.office.com.mcas.ms','outlook.cloud.microsoft.mcas.ms',
    'outlook-sdf.office.com','outlook-sdf.office365.com'];
  if(!tab?.id||!tab.url?.startsWith('https://')||
     !allowed.some(domain=>host===domain||host.endsWith('.'+domain)))
    throw Error('Open Outlook Calendar in the active tab before approving');
  return tab.id;
}
async function token(){
  const a=await chrome.identity.getAuthToken({interactive:true});
  const t=typeof a==='string'?a:a?.token;
  if(!t)throw Error('Google authentication failed');
  return t;
}
async function account(t){
  const r=await fetch(
    'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
    {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
  if(!r.ok)throw Error('Google account HTTP '+r.status);
  const id=(await r.json()).id;
  if(!id)throw Error('Google account ID missing');
  return id;
}
async function outlookPreview(){
  const [tab]=await chrome.tabs.query({active:true,currentWindow:true});
  if(!tab?.id)throw Error('Open Outlook Calendar first');
  return new Promise((resolve,reject)=>{
    chrome.tabs.sendMessage(tab.id,{
      action:'exportCalendar',destination:'preview',
      timezone:document.getElementById('timezone').value,
      exportDays:Number(document.getElementById('exportDays').value),
      calendarName:document.getElementById('calendarName').value.trim()||null,
      includeDeclined:document.getElementById('includeDeclined').checked,
      includeOOO:document.getElementById('includeOOO').checked
    },r=>{
      if(chrome.runtime.lastError||!r?.success||r.delivery!=='preview'||!r.ics)
        reject(Error(r?.error||'Outlook scan failed'));
      else resolve(r);
    });
  });
}
async function makeService(t,acct,calendarId){
  const profiler=window.CalendarBridgeSyncProfiler.makeProfiler();
  const timed=(name,run)=>profiler.measure(name,run);
  const journal=window.CalendarBridgeHistoryJournal;
  const rawStore=window.CalendarBridgeDriveJournal.makeStore(
    fetch,t,journal,()=>crypto.randomUUID());
  const store=profiler.wrap(
    profiler.wrap(rawStore,'read','history-read'),
    'append','history-append');
  const backup=window.CalendarBridgeBackup.makeBackup(fetch,t);
  const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
    chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
  const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
  const reader=profiler.wrap(
    window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId),
    'getById','calendar-lookup');
  const writer=profiler.wrap(
    window.CalendarBridgeIsolatedInsert.makeWriter(fetch,t,calendarId),
    'insertOnce','calendar-create');
  const patcher=profiler.wrap(
    window.CalendarBridgeIsolatedPatch.makePatcher(fetch,t,calendarId),
    'patchOnce','calendar-update');
  const verifiedBackup=profiler.wrap(backup,'verify','google-verify');
  const createTransaction=authorization=>
    window.CalendarBridgeTransactionSandbox.makeTransaction({
      store,planner:window.CalendarBridgeSync,journal,
      safety:window.CalendarBridgeCreateSafety,
      recovery:window.CalendarBridgeCreateRecovery,
      intent:window.CalendarBridgeCreateIntent,reader,writer,
      accountId:acct,calendarId,subtle:crypto.subtle,
      writeGate:window.CalendarBridgeWriteGate,
      authorization,deviceId,
      runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
    });
  const updateTransaction=authorization=>
    window.CalendarBridgeUpdateTransaction.makeTransaction({
      store,planner:window.CalendarBridgeSync,journal,
      intent:window.CalendarBridgeUpdateIntent,
      recovery:window.CalendarBridgeCreateRecovery,
      reader,patcher,accountId:acct,calendarId,
      deviceId,writeGate:window.CalendarBridgeWriteGate,
      authorization,runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
    });
  async function groupCreate({events,approvedNew,onProgress}){
    // Ordinary review already authenticated and fingerprinted the complete
    // Outlook export; no second ~24-second Outlook navigation is necessary.
    const scoped=window.CalendarBridgeBulkLock.makeScope({
      accountId:acct,calendarId,
      runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
    });
    const stager=window.CalendarBridgeBulkIntent.makeStager({
      accountId:acct,calendarId,deviceId,store,journal,
      planner:window.CalendarBridgeSync,subtle:crypto.subtle,
      runExclusive:scoped.within
    });
    const committer=window.CalendarBridgeBulkCommit.makeCommitter({
      accountId:acct,calendarId,deviceId,store,journal,
      planner:window.CalendarBridgeSync,reader,subtle:crypto.subtle,
      runExclusive:scoped.within
    });
    const groupWriter=profiler.wrap(
      window.CalendarBridgeBulkInsert.makeWriter(fetch,t,calendarId,
        ()=>crypto.randomUUID()),'insertGroup','calendar-create');
    async function readGoogle(){
      const g=await timed('google',()=>backup.capture(calendarId));
      if(g?.calendar?.id!==calendarId||
        !['owner','writer'].includes(g.calendar.accessRole)||
        g.backup?.calendar?.id!==calendarId||
        !Array.isArray(g.backup.events)||
        g.eventCount!==g.backup.events.length||
        g.backup.checksum?.value!==g.sha256)
        throw Error('Incomplete bulk destination scan');
      await verifiedBackup.verify(g.backup);
      const active=window.CalendarBridgeGoogleEventView.active(g.backup.events);
      return {complete:true,calendarId,
        accessRole:g.calendar.accessRole,
        events:active.filter(e=>!e.recurrence&&!e.recurringEventId)};
    }
    async function authorizeGroup({events:sourceEvents,googleEvents}){
      const g=await timed('google',()=>backup.capture(calendarId));
      if(g?.calendar?.id!==calendarId||
        g.backup?.calendar?.id!==calendarId||
        !Array.isArray(g.backup.events)||
        g.eventCount!==g.backup.events.length||
        g.backup.checksum?.value!==g.sha256)
        throw Error('Incomplete authorization backup');
      await verifiedBackup.verify(g.backup);
      const active=window.CalendarBridgeGoogleEventView.active(
        g.backup.events).filter(e=>!e.recurrence&&!e.recurringEventId);
      if(window.CalendarBridgeBulkEngine.googleKey(active)!==
        window.CalendarBridgeBulkEngine.googleKey(googleEvents))
        throw Error('Google changes detected since grouped scan');
      const permit={schema:1,userApproved:true,accountId:acct,calendarId,
        calendarName:g.calendar.summary,
        destination:{id:calendarId,summary:g.calendar.summary,
          accessRole:g.calendar.accessRole},
        backup:{verified:true,accountId:acct,calendarId,
          backupId:'sync-sha256:'+g.sha256,checksum:g.sha256,
          eventCount:g.eventCount},
        scan:{completeOutlook:true,completeGoogle:true,
          outlookCount:sourceEvents.length,googleCount:active.length}};
      window.CalendarBridgeWriteGate.assertAuthorized(
        permit,acct,calendarId);
    }
    const engine=window.CalendarBridgeBulkEngine.makeEngine({
      accountId:acct,calendarId,deviceId,store,journal,
      readOutlook:async()=>({complete:true,events}),
      readGoogle,reader,stager,committer,writer:groupWriter,
      subtle:crypto.subtle,runExclusive:scoped.run,authorizeGroup
    });
    const fresh=await engine.inspect();
    const ordered=list=>JSON.stringify(list.slice().sort(
      (a,b)=>a.uid.localeCompare(b.uid)));
    if(!fresh.ready||fresh.newCount!==approvedNew.length||
       !Array.isArray(fresh.proposed)||
       ordered(fresh.proposed)!==ordered(approvedNew))
      throw Error('Grouped additions differ from the exact approved review');
    return engine.run({review:fresh,approved:true,
      groupSize:10,maxGroups:Math.ceil(approvedNew.length/10),
      onProgress});
  }
  const sync=window.CalendarBridgeRoutineSync.makeSync({
    accountId:acct,calendarId,deviceId,
    outlookPreview:()=>timed('outlook',outlookPreview),
    parseICS:window.CalendarBridgePreview.parseICS,
    captureGoogle:id=>timed('google',()=>backup.capture(id)),
    store,journal,planner:window.CalendarBridgeSync,
    backupTool:verifiedBackup,writeGate:window.CalendarBridgeWriteGate,
    createTransaction,updateTransaction,groupCreate
  });
  return {sync,profiler};
}
reviewButton.addEventListener('click',async()=>{
  if(busy)return;
  invalidate();busy=true;reviewButton.disabled=true;
  status.textContent='Reviewing safe changes against your complete Google calendar…';
  try{
    const calendarId=idInput.value.trim();
    if(!calendarId||calendarId==='primary')
      throw Error('Select your dedicated Work Schedule calendar');
    const t=await token(),acct=await account(t);
    const {sync,profiler}=await makeService(t,acct,calendarId);
    const result=await sync.inspect();
    review={...result,accountId:acct,calendarId,
      settingsSnapshot:settingsSnapshot(),
      outlookTabId:await activeOutlookTab()};
    const total=result.newCount+result.updateCount;
    const conflicts=(result.collisionGroups||[]).map(group=>
      group.appointments.map(e=>e.summary+' ('+e.start+')').join(' / '));
    const collisionWarning=conflicts.length?
      'ATTENTION: '+result.collisionCount+' Outlook appointments have conflicting IDs and '+
      'will NOT be synced: '+conflicts.join('; ')+'. '+
      'Only the other, unambiguous changes can be approved. ':'';
    const otherBlocked=result.blockedIdentities||[];
    const relatedRecurrences=otherBlocked.filter(e=>e.type==='recurrence');
    const otherIdentities=otherBlocked.filter(e=>e.type!=='recurrence');
    const recurrenceWarning=relatedRecurrences.length?
      'PROTECTED: '+relatedRecurrences.length+' Outlook appointment(s) may '+
      'belong to an existing Google recurring series and will NOT be changed: '+
      relatedRecurrences.map(e=>e.summary+' ('+e.start+')').join('; ')+'. ':'';
    const otherWarning=otherIdentities.length?
      'ATTENTION: '+otherIdentities.length+' appointment(s) need separate identity '+
      'review and will NOT be synced: '+
      otherIdentities.map(e=>e.summary+' ('+e.start+'): '+e.reason).join('; ')+
      '. Only independently verified changes can be approved. ':'';
    const duplicateInfo=result.exactDuplicates?
      ' '+result.exactDuplicates+' exact duplicate Outlook record(s) collapsed.':'';
    progress.max=Math.max(1,Math.min(total,25));
    status.textContent=collisionWarning+recurrenceWarning+otherWarning+'Sync review for '+result.calendarName+': '+
      result.newCount+' NEW, '+result.updateCount+' rescheduled, '+
      result.unchanged+' unchanged; '+result.googleEditsPreserved+
      ' manual Google edits protected; '+result.deletedInGooglePreserved+
      ' missing Google events preserved. '+
      result.historyOutsideWindow+' mapped events outside Outlook export window.'+
      (total?' Approve to apply up to 25 safe changes using this review (no second Outlook scan; review expires after 5 minutes).':
        (conflicts.length||otherBlocked.length?' No unambiguous changes need syncing.':
         ' Already synchronized; no changes required.'))+
      ' No events changed during review.'+duplicateInfo+
      ' '+profiler.format();
    applyButton.disabled=total===0;
    if(approvalRow)approvalRow.hidden=total===0;
    applyButton.hidden=total===0;progress.hidden=total===0;
  }catch(e){
    status.textContent='Sync review stopped: '+(e?.message||String(e))+
      '. No events changed.';
  }finally{busy=false;reviewButton.disabled=false;}
});
applyButton.addEventListener('click',async()=>{
  if(busy||!review||consent.checked!==true||
    idInput.value.trim()!==review.calendarId){
    status.textContent='Review changes and explicitly approve before syncing.';
    return;
  }
  const approvedReview=review;
  invalidate();progress.hidden=false;busy=true;reviewButton.disabled=true;
  status.textContent='Applying reviewed safe changes. Keep popup open…';
  let added=0,updated=0;
  try{
    const t=await token(),acct=await account(t);
    if(acct!==approvedReview.accountId)
      throw Error('Google account changed since review');
    if(settingsSnapshot()!==approvedReview.settingsSnapshot||
       await activeOutlookTab()!==approvedReview.outlookTabId)
      throw Error('Outlook tab or export settings changed; run Review changes again');
    const {sync,profiler}=await makeService(t,acct,approvedReview.calendarId);
    const result=await sync.run({
      review:approvedReview,approved:true,maxWrites:25,
      onProgress:p=>{
        added=p.added;updated=p.updated;
        progress.value=added+updated;
        status.textContent='Synced '+(added+updated)+' changes ('+
          added+' new, '+updated+' updated). Last: '+p.last+
          '. Keep the popup open.';
      }
    });
    if(result.state==='complete')
      status.textContent='Sync complete: '+result.added+' new and '+
        result.updated+' updated. '+
        (approvedReview.collisionCount?
          approvedReview.collisionCount+' ID-conflicting Outlook appointments were EXCLUDED. ':'')+
        (approvedReview.blockedCount?
          approvedReview.blockedCount+' adoption/ambiguous appointments were EXCLUDED. ':'')+
        result.skippedGoogleEdits+
        ' Google edits preserved, '+result.preservedGoogleDeletions+
        ' deleted/missing Google events untouched. '+
        profiler.format();
    else if(result.state==='limit-reached')
      status.textContent='Synced '+result.added+' new and '+
        result.updated+' updated; '+result.remaining+
        ' safe changes remain. Review again to continue. '+
        profiler.format();
    else
      status.textContent='Sync stopped after '+result.added+' new and '+
        result.updated+' updated: '+result.reason+
        '. Do not retry blindly; inspect history if a write is pending. '+
        profiler.format();
  }catch(e){
    status.textContent='Sync stopped after up to '+added+' new and '+
      updated+' updated: '+(e?.message||String(e))+
      '. Inspect history before retrying.';
  }finally{busy=false;reviewButton.disabled=false;}
});
});
