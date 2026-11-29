// Explicitly authorized ONE Google Calendar event write.
// There is NO automatic full import in this UI. Only the calendar selected
// by the user and backed up with the saved empty-calendar JSON may be written.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const previewButton=document.getElementById('syncOnePreviewButton');
const previewStatus=document.getElementById('syncOnePreviewStatus');
const backupInput=document.getElementById('syncOneBackupFile');
const approval=document.getElementById('syncOneApprove');
const writeButton=document.getElementById('syncOneWriteButton');
const writeStatus=document.getElementById('syncOneWriteStatus');
if(!idInput||!previewButton||!previewStatus||!backupInput||
   !approval||!writeButton||!writeStatus)return;
let preview=null;
function invalidate(){
    preview=null;approval.checked=false;writeButton.disabled=true;
}
idInput.addEventListener('input',invalidate);
// Changing the backup clears approval, but does not force another Outlook preview.
// The file is fully verified again at the moment of the live write.
backupInput.addEventListener('change',()=>{approval.checked=false;});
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
async function getAccountId(token){
    const r=await fetch(
      'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
      {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+token}});
    if(!r.ok)throw Error('Google account verification HTTP '+r.status);
    const id=(await r.json()).id;
    if(!id)throw Error('Google account ID missing');
    return id;
}
async function googleToken(){
    const a=await chrome.identity.getAuthToken({interactive:true});
    const token=typeof a==='string'?a:a?.token;
    if(!token)throw Error('Google authorization unavailable');
    return token;
}
function sourceEvents(response){
    if(!response||response.skippedCount!==0||!Number.isSafeInteger(response.eventCount))
        throw Error('Outlook scan omitted appointments');
    const events=window.CalendarBridgePreview.parseICS(response.ics);
    if(events.length!==response.eventCount||
       new Set(events.map(e=>e.uid)).size!==events.length)
        throw Error('Outlook count or identity mismatch');
    for(const e of events)window.CalendarBridgeEventShape.kind(e);
    return events;
}
previewButton.addEventListener('click',async()=>{
    invalidate();
    previewButton.disabled=true;
    previewStatus.textContent='Reading appointment and calendar details…';
    try{
        const id=idInput.value.trim();
        if(!id||id==='primary')throw Error('Choose the full destination calendar ID using the primary calendar button');
        const token=await googleToken();
        const accountId=await getAccountId(token);
        const response=await outlookPreview();
        const events=sourceEvents(response);
        const backupTool=window.CalendarBridgeBackup.makeBackup(fetch,token);
        const live=await backupTool.capture(id);
        const store=window.CalendarBridgeDriveJournal.makeStore(fetch,token,
            window.CalendarBridgeHistoryJournal,()=>crypto.randomUUID());
        const state=await store.read(accountId,id);
        const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
            chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
        if(state?.state!=='loaded'||state.head?.data?.generation!==0||
           Object.keys(state.history?.entries||{}).length!==0||
           state.history?.writerDeviceId!==deviceId||
           state.history?.accountId!==accountId||
           state.history?.calendarId!==id||
           window.CalendarBridgeGoogleEventView.active(live.backup.events).length!==0||
           !['owner','writer'].includes(live.calendar.accessRole))
            throw Error('This test requires untouched first-run history and an empty work calendar');
        const chosen=events[0];
        if(!chosen)throw Error('No Outlook appointment available');
        const selected={...chosen};
        preview={calendarId:id,accountId,selected};
        previewStatus.textContent='Ready to review ONE appointment in '+
            live.calendar.summary+': '+chosen.summary+' ('+chosen.start+
            ' to '+chosen.end+'). Total Outlook appointments: '+events.length+
            '. No appointment changed.';
        writeButton.disabled=false;
    }catch(e){
        previewStatus.textContent='One-event preview stopped: '+(e?.message||String(e));
    }finally{previewButton.disabled=false;}
});
writeButton.addEventListener('click',async()=>{
    if(!preview||approval.checked!==true||backupInput.files?.length!==1||
       idInput.value.trim()!==preview.calendarId){
        writeStatus.textContent='Preview one event, select the saved JSON backup and explicitly approve.';
        return;
    }
    const selected={...preview.selected};
    const calendarId=preview.calendarId;
    const expectedAccountId=preview.accountId;
    invalidate();
    writeButton.disabled=true;
    previewButton.disabled=true;
    writeStatus.textContent='Checking live calendar and backup before ONE appointment import…';
    try{
        const token=await googleToken();
        const accountId=await getAccountId(token);
        if(accountId!==expectedAccountId)throw Error('Google account changed');
        const file=backupInput.files[0];
        if(file.size>50*1024*1024)throw Error('Backup file is too large');
        const savedBackup=JSON.parse(await file.text());
        const backupTool=window.CalendarBridgeBackup.makeBackup(fetch,token);
        const liveBackup=await backupTool.capture(calendarId);
        const sourceResponse=await outlookPreview();
        const events=sourceEvents(sourceResponse);
        const fresh=events.find(e=>e.uid===selected.uid);
        if(!fresh||['summary','location','start','end'].some(k=>
            String(fresh[k]||'')!==String(selected[k]||'')))
            throw Error('Selected Outlook appointment changed after preview');
        const journal=window.CalendarBridgeHistoryJournal;
        const store=window.CalendarBridgeDriveJournal.makeStore(
            fetch,token,journal,()=>crypto.randomUUID());
        const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
            chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
        const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
        const reader=window.CalendarBridgeReadAdapter.makeReader(fetch,token,calendarId);
        const writer=window.CalendarBridgeIsolatedInsert.makeWriter(fetch,token,calendarId);
        const makeTx=authorization=>
            window.CalendarBridgeTransactionSandbox.makeTransaction({
                store,planner:window.CalendarBridgeSync,journal,
                safety:window.CalendarBridgeCreateSafety,
                recovery:window.CalendarBridgeCreateRecovery,
                intent:window.CalendarBridgeCreateIntent,
                reader,writer,accountId,calendarId,subtle:crypto.subtle,
                writeGate:window.CalendarBridgeWriteGate,authorization,deviceId,
                runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
            });
        const guarded=window.CalendarBridgeLiveOneGuard.makeOne({
            planner:window.CalendarBridgeSync,journal,
            backupVerifier:window.CalendarBridgeBackupVerify,backupTool,store,
            transactionFactory:makeTx,
            parseICS:window.CalendarBridgePreview.parseICS,
            accountId,calendarId,deviceId,writeGate:window.CalendarBridgeWriteGate
        });
        const result=await guarded.execute({
            savedBackup,liveBackup,sourceResponse,
            selectedUid:selected.uid,approved:true
        });
        if(result.state==='created-and-mapped')
            writeStatus.textContent='ONE appointment imported and durably mapped: '+
                selected.summary+'. No other appointments changed.';
        else writeStatus.textContent='Import halted; history may contain a pending entry. '+
            'Do not retry: '+result.state+' ('+(result.reason||'requires review')+').';
    }catch(e){
        writeStatus.textContent='One-event import stopped: '+
            (e?.message||String(e))+
            '. If initialization may have started, do NOT retry; inspect history.';
    }finally{
        previewButton.disabled=false;backupInput.value='';
    }
});
});
