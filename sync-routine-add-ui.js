// Explicit approval for NEW Outlook appointments only.
// Routine source updates and Google deletions remain read-only/blocked.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const reviewButton=document.getElementById('syncRoutineAddReviewButton');
const runButton=document.getElementById('syncRoutineAddRunButton');
const consent=document.getElementById('syncRoutineAddApprove');
const output=document.getElementById('syncRoutineAddStatus');
if(!idInput||!reviewButton||!runButton||!consent||!output)return;
let review=null,working=false;
function invalidate(){
 review=null;consent.checked=false;runButton.disabled=true;
}
idInput.addEventListener('input',invalidate);
for(const key of ['timezone','exportDays','calendarName',
 'includeDeclined','includeOOO']){
 const field=document.getElementById(key);
 if(field)field.addEventListener('change',invalidate);
}
async function getToken(){
 const a=await chrome.identity.getAuthToken({interactive:true});
 const t=typeof a==='string'?a:a?.token;
 if(!t)throw Error('Google authentication unavailable');
 return t;
}
async function getAccountId(t){
 const r=await fetch(
  'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
  {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
 if(!r.ok)throw Error('Google account HTTP '+r.status);
 const id=(await r.json()).id;
 if(!id)throw Error('Google account ID not found');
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
async function service(t,acct,calendarId){
 const journal=window.CalendarBridgeHistoryJournal;
 const store=window.CalendarBridgeDriveJournal.makeStore(
   fetch,t,journal,()=>crypto.randomUUID());
 const backup=window.CalendarBridgeBackup.makeBackup(fetch,t);
 const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
   chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
 const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
 const reader=window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId);
 const writer=window.CalendarBridgeIsolatedInsert.makeWriter(fetch,t,calendarId);
 const transactionFactory=authorization=>
   window.CalendarBridgeTransactionSandbox.makeTransaction({
     store,planner:window.CalendarBridgeSync,journal,
     safety:window.CalendarBridgeCreateSafety,
     recovery:window.CalendarBridgeCreateRecovery,
     intent:window.CalendarBridgeCreateIntent,reader,writer,
     accountId:acct,calendarId,subtle:crypto.subtle,
     writeGate:window.CalendarBridgeWriteGate,authorization,deviceId,
     runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
   });
 return window.CalendarBridgeRoutineAdd.makeAdd({
   accountId:acct,calendarId,deviceId,outlookPreview,
   parseICS:window.CalendarBridgePreview.parseICS,
   captureGoogle:id=>backup.capture(id),
   store,journal,planner:window.CalendarBridgeSync,
   backupTool:backup,writeGate:window.CalendarBridgeWriteGate,
   transactionFactory
 });
}
reviewButton.addEventListener('click',async()=>{
 if(working)return;
 invalidate();working=true;reviewButton.disabled=true;
 output.textContent='Checking newly scheduled appointments…';
 try{
  const calendarId=idInput.value.trim();
  if(!calendarId||calendarId==='primary')
    throw Error('Select the dedicated work calendar');
  const t=await getToken(),acct=await getAccountId(t);
  const controller=await service(t,acct,calendarId);
  const result=await controller.inspect();
  review={...result,calendarId,accountId:acct};
  output.textContent='Reviewed '+result.calendarName+': '+
    result.newCount+' NEW appointments; '+result.unchanged+
    ' unchanged in the current Outlook window. '+
    (result.newCount?'Approve below to add only those appointments. ':
     'Nothing to import. ')+
    'No Calendar events changed.';
  runButton.disabled=result.newCount===0;
 }catch(e){
  output.textContent='New-appointment review stopped: '+
   (e?.message||String(e))+'. No events changed.';
 }finally{reviewButton.disabled=false;working=false;}
});
runButton.addEventListener('click',async()=>{
 if(working||!review||consent.checked!==true||
    idInput.value.trim()!==review.calendarId){
  output.textContent='Review new appointments and explicitly approve first.';
  return;
 }
 const selected=review;
 invalidate();working=true;reviewButton.disabled=true;
 output.textContent='Importing approved new appointments; keep popup open…';
 let created=0;
 try{
  const t=await getToken(),acct=await getAccountId(t);
  if(acct!==selected.accountId)throw Error('Google account changed');
  const controller=await service(t,acct,selected.calendarId);
  const result=await controller.run({
    review:selected,approved:true,maxCreates:25,
    onProgress:p=>{
     created=p.created;
     output.textContent='Added '+p.created+' of '+selected.newCount+
       ' new appointments; last: '+p.last;
    }
  });
  if(result.state==='complete')
    output.textContent='Routine import complete: '+result.created+
      ' new appointments added and mapped. Existing events unchanged.';
  else
    output.textContent='Routine import stopped after '+result.created+
      ' additions: '+(result.reason||result.state)+
      '. Review before trying again.';
 }catch(e){
  output.textContent='Routine import stopped after up to '+created+
    ' confirmed additions: '+(e?.message||String(e))+
    '. Do not blindly retry.';
 }finally{working=false;reviewButton.disabled=false;}
});
});
