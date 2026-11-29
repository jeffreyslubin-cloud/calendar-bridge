// Recovery screen issues Google GET requests only. It can record a verified
// match in Drive history. It cannot create, patch or delete a Calendar event.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const preview=document.getElementById('syncRecoveryPreviewButton');
const run=document.getElementById('syncRecoveryRunButton');
const approval=document.getElementById('syncRecoveryApprove');
const output=document.getElementById('syncRecoveryStatus');
if(!idInput||!preview||!run||!approval||!output)return;
let reviewed=null,busy=false;
function invalidate(){reviewed=null;approval.checked=false;run.disabled=true;}
idInput.addEventListener('input',invalidate);
async function token(){
 const a=await chrome.identity.getAuthToken({interactive:true});
 const t=typeof a==='string'?a:a?.token;
 if(!t)throw Error('Google token unavailable');
 return t;
}
async function account(t){
 const r=await fetch(
  'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
  {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
 if(!r.ok)throw Error('Google account HTTP '+r.status);
 return (await r.json()).id;
}
async function makeService(t,acct,calendarId){
 const journal=window.CalendarBridgeHistoryJournal;
 const store=window.CalendarBridgeDriveJournal.makeStore(
   fetch,t,journal,()=>crypto.randomUUID());
 const backup=window.CalendarBridgeBackup.makeBackup(fetch,t);
 const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
 const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
   chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
 const reader=window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId);
 const base={store,planner:window.CalendarBridgeSync,journal,
   recovery:window.CalendarBridgeCreateRecovery,reader,
   accountId:acct,calendarId,deviceId,
   writeGate:window.CalendarBridgeWriteGate,
   authorization:{},runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)};
 return window.CalendarBridgePendingRecovery.makeRecovery({
   accountId:acct,calendarId,deviceId,store,journal,
   planner:window.CalendarBridgeSync,
   captureGoogle:id=>backup.capture(id),
   createTransaction:()=>window.CalendarBridgeTransactionSandbox.makeTransaction({
      ...base,safety:window.CalendarBridgeCreateSafety,
      intent:window.CalendarBridgeCreateIntent,
      writer:{insertOnce:()=>{throw Error('Recovery cannot insert events');}},
      subtle:crypto.subtle
   }),
   updateTransaction:()=>window.CalendarBridgeUpdateTransaction.makeTransaction({
      ...base,intent:window.CalendarBridgeUpdateIntent,
      patcher:{patchOnce:()=>{throw Error('Recovery cannot patch events');}}
   })
 });
}
preview.addEventListener('click',async()=>{
 if(busy)return;
 invalidate();busy=true;preview.disabled=true;
 output.textContent='Checking durable sync history for interrupted writes…';
 try{
   const calendarId=idInput.value.trim();
   if(!calendarId||calendarId==='primary')throw Error('Select work calendar');
   const t=await token(),acct=await account(t);
   const service=await makeService(t,acct,calendarId);
   const r=await service.inspect();
   if(r.count===0)
      output.textContent='No pending operations. History is already finalized.';
   else if(r.count>1)
      output.textContent=r.count+' pending writes require individual review. '+
        'No Calendar events changed.';
   else{
      reviewed={...r,calendarId,accountId:acct};
      output.textContent='One interrupted '+(r.selected.state==='pending'?
       'creation':'update')+' found: '+r.selected.summary+
       '. Recovery will GET the Google event by ID, verify its exact '+
       'fields, and finalize its history ONLY if it matches. '+
       'It cannot send a new event write.';
      run.disabled=false;
   }
 }catch(e){
    output.textContent='Recovery review stopped: '+(e?.message||String(e));
 }finally{busy=false;preview.disabled=false;}
});
run.addEventListener('click',async()=>{
 if(busy||!reviewed||approval.checked!==true||
    idInput.value.trim()!==reviewed.calendarId){
    output.textContent='Review pending operation and explicitly approve first.';
    return;
 }
 const selected=reviewed;
 invalidate();busy=true;preview.disabled=true;
 output.textContent='Verifying Google event and history without event writes…';
 try{
   const t=await token(),acct=await account(t);
   if(acct!==selected.accountId)throw Error('Google account changed');
   const service=await makeService(t,acct,selected.calendarId);
   const result=await service.recover({review:selected,approved:true});
   if(result.state==='created-and-mapped'||result.state==='updated-and-mapped')
     output.textContent='Pending operation reconciled and durably mapped. '+
       'No Calendar event write was issued.';
   else output.textContent='Pending operation NOT reconciled: '+
       (result.reason||result.state)+
       '. Do not retry a POST or PATCH. Manual investigation required.';
 }catch(e){
   output.textContent='Recovery stopped: '+(e?.message||String(e))+
     '. No Calendar write was issued.';
 }finally{busy=false;preview.disabled=false;}
});
});
