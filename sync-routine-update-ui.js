// User-reviewed ONE event source update. Never automatically patches.
// Manual Google corrections are held as conflicts, not overwritten.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const reviewButton=document.getElementById('syncUpdatePreviewButton');
const runButton=document.getElementById('syncUpdateRunButton');
const consent=document.getElementById('syncUpdateApprove');
const status=document.getElementById('syncUpdateStatus');
if(!idInput||!reviewButton||!runButton||!consent||!status)return;
let reviewed=null,working=false;
function invalidate(){reviewed=null;consent.checked=false;runButton.disabled=true;}
idInput.addEventListener('input',invalidate);
for(const field of ['timezone','exportDays','calendarName',
  'includeDeclined','includeOOO']){
  const input=document.getElementById(field);
  if(input)input.addEventListener('change',invalidate);
}
async function googleToken(){
 const a=await chrome.identity.getAuthToken({interactive:true});
 const t=typeof a==='string'?a:a?.token;
 if(!t)throw Error('Google authorization failed');
 return t;
}
async function account(t){
 const r=await fetch(
  'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
  {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
 if(!r.ok)throw Error('Google identity check HTTP '+r.status);
 const x=(await r.json()).id;
 if(!x)throw Error('Missing Google account identity');
 return x;
}
async function outlookPreview(){
 const [tab]=await chrome.tabs.query({active:true,currentWindow:true});
 if(!tab?.id)throw Error('Open Outlook Calendar before reviewing updates');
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
async function controller(t,acct,calendarId){
 const journal=window.CalendarBridgeHistoryJournal;
 const store=window.CalendarBridgeDriveJournal.makeStore(
   fetch,t,journal,()=>crypto.randomUUID());
 const backup=window.CalendarBridgeBackup.makeBackup(fetch,t);
 const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
   chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
 const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
 const reader=window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId);
 const patcher=window.CalendarBridgeIsolatedPatch.makePatcher(fetch,t,calendarId);
 const transactionFactory=authorization=>
  window.CalendarBridgeUpdateTransaction.makeTransaction({
    store,planner:window.CalendarBridgeSync,journal,
    intent:window.CalendarBridgeUpdateIntent,
    recovery:window.CalendarBridgeCreateRecovery,reader,patcher,
    accountId:acct,calendarId,deviceId,writeGate:window.CalendarBridgeWriteGate,
    authorization,runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
  });
 return window.CalendarBridgeRoutineUpdate.makeUpdate({
    accountId:acct,calendarId,deviceId,
    planner:window.CalendarBridgeSync,journal,store,
    backupTool:backup,outlookPreview,
    parseICS:window.CalendarBridgePreview.parseICS,
    captureGoogle:id=>backup.capture(id),
    writeGate:window.CalendarBridgeWriteGate,transactionFactory
 });
}
reviewButton.addEventListener('click',async()=>{
 if(working)return;
 invalidate();working=true;reviewButton.disabled=true;
 status.textContent='Reading source changes and checking Google edit history…';
 try{
   const calendarId=idInput.value.trim();
   if(!calendarId||calendarId==='primary')
     throw Error('Select your dedicated Work Schedule calendar');
   const t=await googleToken(),acct=await account(t);
   const updater=await controller(t,acct,calendarId);
   const result=await updater.inspect();
   if(!result.selected){
     status.textContent='No Outlook schedule changes eligible for update. '+
       result.googleEditsPreserved+' Google edits are protected. No changes made.';
   }else{
     reviewed={...result,calendarId,accountId:acct};
     const before=result.before,after=result.selected;
     status.textContent=result.pendingUpdates+' Outlook changes detected. '+
       result.googleEditsPreserved+' Google edits protected. Proposed ONE update: '+
       after.summary+' — before '+before.start+' to '+before.end+
       '; after '+after.start+' to '+after.end+
       '. Review those details before approving. Nothing changed.';
     runButton.disabled=false;
   }
 }catch(e){
   status.textContent='Update review stopped: '+(e?.message||String(e))+
     '. No events changed.';
 }finally{working=false;reviewButton.disabled=false;}
});
runButton.addEventListener('click',async()=>{
 if(working||!reviewed||consent.checked!==true||
    idInput.value.trim()!==reviewed.calendarId){
   status.textContent='Review the exact appointment change and approve first.';
   return;
 }
 const selected=reviewed;invalidate();working=true;reviewButton.disabled=true;
 status.textContent='Applying ONE approved Outlook update with ETag protection…';
 try{
   const t=await googleToken(),acct=await account(t);
   if(acct!==selected.accountId)throw Error('Google account changed');
   const updater=await controller(t,acct,selected.calendarId);
   const result=await updater.run({review:selected,approved:true});
   if(result.state==='updated-and-mapped')
     status.textContent='ONE Outlook change applied and durably mapped: '+
       selected.selected.summary+'. No other events changed.';
   else status.textContent='Update stopped in '+result.state+': '+
     (result.reason||'Needs manual verification')+
     '. Do not retry blindly; pending intent may exist.';
 }catch(e){
   status.textContent='Update stopped: '+(e?.message||String(e))+
     '. If a pending intent exists, it requires GET-only recovery.';
 }finally{working=false;reviewButton.disabled=false;}
});
});
