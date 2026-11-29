// Explicitly approved initial batch import. No recurring/background operation,
// no Calendar PATCH/DELETE, and no second-import fallback.
// The popup must stay open while the batch runs. Closing it safely interrupts
// execution; reopening and re-reviewing resumes from persisted history.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const previewButton=document.getElementById('syncBatchPreviewButton');
const status=document.getElementById('syncBatchStatus');
const backupInput=document.getElementById('syncBatchBackupFile');
const approval=document.getElementById('syncBatchApprove');
const startButton=document.getElementById('syncBatchStartButton');
const progress=document.getElementById('syncBatchProgress');
if(!idInput||!previewButton||!status||!backupInput||
   !approval||!startButton||!progress)return;
let reviewed=null,busy=false;
function invalidate(){
    reviewed=null;approval.checked=false;startButton.disabled=true;
    progress.value=0;progress.max=170;
}
idInput.addEventListener('input',invalidate);
for(const key of ['timezone','exportDays','calendarName',
    'includeDeclined','includeOOO']){
    const input=document.getElementById(key);
    if(input)input.addEventListener('change',invalidate);
}
backupInput.addEventListener('change',invalidate);
async function token(){
    const auth=await chrome.identity.getAuthToken({interactive:true});
    const value=typeof auth==='string'?auth:auth?.token;
    if(!value)throw Error('Google authentication failed');
    return value;
}
async function accountId(t){
    const r=await fetch(
      'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
      {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
    if(!r.ok)throw Error('Cannot verify Google account: HTTP '+r.status);
    const id=(await r.json()).id;
    if(!id)throw Error('Google account identity missing');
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
            if(chrome.runtime.lastError||!r?.success||
               r.delivery!=='preview'||!r.ics)
                reject(Error(r?.error||'Outlook scan failed'));
            else resolve(r);
        });
    });
}
function dependencies(t,acct,calendarId,profiler){
    const journal=window.CalendarBridgeHistoryJournal;
    const rawStore=window.CalendarBridgeDriveJournal.makeStore(
        fetch,t,journal,()=>crypto.randomUUID());
    const store=profiler.wrap(profiler.wrap(rawStore,'read','history-read'),
        'append','history-append');
    const rawBackup=window.CalendarBridgeBackup.makeBackup(fetch,t);
    const backupTool=profiler.wrap(rawBackup,'verify','google-verify');
    const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
    const reader=profiler.wrap(
        window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId),
        'getById','calendar-lookup');
    const writer=profiler.wrap(
        window.CalendarBridgeIsolatedInsert.makeWriter(fetch,t,calendarId),
        'insertOnce','calendar-create');
    return {journal,store,backupTool,lock,reader,writer};
}
async function makeBatch(t,acct,calendarId,parts,profiler) {
    const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
        chrome.storage.local,()=>crypto.randomUUID(),navigator.locks)
        .getOrCreate();
    const transactionFactory=authorization=>
      window.CalendarBridgeTransactionSandbox.makeTransaction({
        store:parts.store,planner:window.CalendarBridgeSync,
        journal:parts.journal,safety:window.CalendarBridgeCreateSafety,
        recovery:window.CalendarBridgeCreateRecovery,
        intent:window.CalendarBridgeCreateIntent,
        reader:parts.reader,writer:parts.writer,accountId:acct,
        calendarId,subtle:crypto.subtle,writeGate:window.CalendarBridgeWriteGate,
        authorization,deviceId,
        runExclusive:(a,c,fn)=>parts.lock.runExclusive(a,c,fn)
      });
    return window.CalendarBridgeInitialBatch.makeBatch({
       accountId:acct,calendarId,deviceId,planner:window.CalendarBridgeSync,
       journal:parts.journal,store:parts.store,
       backupVerifier:window.CalendarBridgeBackupVerify,
       backupTool:parts.backupTool,writeGate:window.CalendarBridgeWriteGate,
       outlookPreview:()=>profiler.measure('outlook',outlookPreview),
       parseICS:window.CalendarBridgePreview.parseICS,
       captureGoogle:id=>profiler.measure('google',()=>parts.backupTool.capture(id)),
       transactionFactory
    });
}
async function selectedBackup(){
    if(backupInput.files?.length!==1)
        throw Error('Select the original saved empty-calendar backup JSON');
    const f=backupInput.files[0];
    if(f.size>50*1024*1024)throw Error('Backup file is too large');
    return JSON.parse(await f.text());
}
previewButton.addEventListener('click',async()=>{
    if(busy)return;
    invalidate();
    busy=true;
    previewButton.disabled=true;
    status.textContent='Preparing first-import review…';
    try{
        const calendarId=idInput.value.trim();
        if(!calendarId||calendarId==='primary')
          throw Error('Use the full Google Calendar ID; for primary, click Use my primary Google Calendar');
        const t=await token(),acct=await accountId(t);
        const profiler=window.CalendarBridgeSyncProfiler.makeProfiler();
        const parts=dependencies(t,acct,calendarId,profiler);
        const b=await selectedBackup();
        const batch=await makeBatch(t,acct,calendarId,parts,profiler);
        const review=await batch.inspect(b);
        if(review.remaining<1)
          throw Error('No appointments remain to import');
        reviewed={...review,calendarId,accountId:acct};
        progress.max=review.remaining;
        status.textContent='Ready: '+review.imported+' already imported; '+
          review.remaining+' remain, including '+review.allDay+
          ' all-day events in the full Outlook scan. Destination: '+
          review.calendarName+'. Keep this popup open during import. '+
          'No appointments changed during review.';
        startButton.disabled=false;
    }catch(e){
        status.textContent='Batch review stopped: '+(e?.message||String(e))+
          '. No appointments changed.';
    }finally{busy=false;previewButton.disabled=false;}
});
startButton.addEventListener('click',async()=>{
    if(busy||!reviewed||approval.checked!==true||
       idInput.value.trim()!==reviewed.calendarId){
        status.textContent='Select backup, review the batch, then explicitly approve.';
        return;
    }
    busy=true;
    previewButton.disabled=true;startButton.disabled=true;
    approval.checked=false;
    let created=0;
    status.textContent='Starting approved import. Keep the extension popup open…';
    const profiler=window.CalendarBridgeSyncProfiler.makeProfiler();
    try{
        const t=await token(),acct=await accountId(t);
        if(acct!==reviewed.accountId)throw Error('Google account changed');
        const b=await selectedBackup();
        const parts=dependencies(t,acct,reviewed.calendarId,profiler);
        const batch=await makeBatch(t,acct,reviewed.calendarId,parts,profiler);
        const result=await batch.run({
            savedBackup:b,approved:true,review:reviewed,
            maxCreates:Math.min(reviewed.remaining,170),
            onProgress:p=>{
                created=p.created;
                progress.value=p.created;
                status.textContent='Imported '+p.created+' of '+
                    reviewed.remaining+' remaining appointments; last: '+
                    p.last+'. Keep this popup open.';
            }
        });
        if(result.state==='complete'||result.state==='limit-reached')
            status.textContent='Batch finished: '+result.created+
               ' appointments added. '+(result.state==='complete'?
               'All Outlook appointments accounted for.':
               'Review again to continue remaining appointments.')+
               ' Existing appointments were not recreated. '+profiler.format();
        else
            status.textContent='Batch STOPPED safely after '+result.created+
              ' additions: '+result.reason+
              '. Do not restart blindly; review the current history first. '+
              profiler.format();
    }catch(e){
        status.textContent='Batch STOPPED after up to '+created+
           ' confirmed additions: '+(e?.message||String(e))+
           '. Do not restart blindly; review current history. '+
           profiler.format();
    }finally{
        reviewed=null;busy=false;previewButton.disabled=false;
        startButton.disabled=true;
    }
});
});
