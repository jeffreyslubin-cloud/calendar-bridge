// Explicitly preserve one verified manual Google deletion in Drive history.
// No Google Calendar DELETE, PATCH, or POST is issued from this screen.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const idInput=document.getElementById('googleCalendarId');
const previewButton=document.getElementById('syncDeletionPreviewButton');
const saveButton=document.getElementById('syncDeletionRecordButton');
const approval=document.getElementById('syncDeletionApprove');
const output=document.getElementById('syncDeletionStatus');
if(!idInput||!previewButton||!saveButton||!approval||!output)return;
let review=null,busy=false;
function invalidate(){review=null;approval.checked=false;saveButton.disabled=true;}
idInput.addEventListener('input',invalidate);
for(const k of ['timezone','exportDays','calendarName',
 'includeDeclined','includeOOO']){
 const x=document.getElementById(k);
 if(x)x.addEventListener('change',invalidate);
}
async function token(){
 const x=await chrome.identity.getAuthToken({interactive:true});
 const t=typeof x==='string'?x:x?.token;
 if(!t)throw Error('Google authorization failed');
 return t;
}
async function account(t){
 const r=await fetch(
   'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
   {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
 if(!r.ok)throw Error('Cannot verify Google account HTTP '+r.status);
 const id=(await r.json()).id;
 if(!id)throw Error('Google identity unavailable');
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
      reject(Error(r?.error||'Outlook preview failed'));
   else resolve(r);
  });
 });
}
async function excluder(t,acct,calendarId){
 const journal=window.CalendarBridgeHistoryJournal;
 const store=window.CalendarBridgeDriveJournal.makeStore(
  fetch,t,journal,()=>crypto.randomUUID());
 const backup=window.CalendarBridgeBackup.makeBackup(fetch,t);
 const reader=window.CalendarBridgeReadAdapter.makeReader(fetch,t,calendarId);
 const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
  chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
 const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
 return window.CalendarBridgeConfirmGoogleDeletion.makeExcluder({
  accountId:acct,calendarId,deviceId,store,journal,
  planner:window.CalendarBridgeSync,
  captureGoogle:id=>backup.capture(id),outlookPreview,
  parseICS:window.CalendarBridgePreview.parseICS,
  getById:id=>reader.getById(id),
  runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
 });
}
previewButton.addEventListener('click',async()=>{
 if(busy)return;
 invalidate();busy=true;previewButton.disabled=true;
 output.textContent='Checking missing imported Google appointments…';
 try{
  const calendarId=idInput.value.trim();
  if(!calendarId||calendarId==='primary')
    throw Error('Choose dedicated Work Schedule calendar');
  const t=await token(),acct=await account(t);
  const service=await excluder(t,acct,calendarId);
  const r=await service.inspect();
  if(r.missingCount===0)
    output.textContent='No missing imported appointments. No changes made.';
  else if(r.requiresChoice)
    output.textContent=r.missingCount+' mapped appointments are missing. '+
      'Multiple deletions need a separate selection review; nothing changed.';
  else{
    review={...r,calendarId,accountId:acct};
    output.textContent='ONE previously imported Google event is absent. '+
      'Its Outlook UID is '+r.selected.uid+
      '. You may record this as a permanent exclusion ONLY if you '+
      'intentionally deleted this Google event. '+
      'Two independent Google checks will run before recording it. '+
      'No appointments will be created, updated or deleted.';
    saveButton.disabled=false;
  }
 }catch(e){
  output.textContent='Deletion review stopped: '+(e?.message||String(e))+
    '. Nothing changed.';
 }finally{busy=false;previewButton.disabled=false;}
});
saveButton.addEventListener('click',async()=>{
 if(busy||!review||approval.checked!==true||
    idInput.value.trim()!==review.calendarId){
   output.textContent='Review the missing event and explicitly approve first.';
   return;
 }
 const selected=review;invalidate();busy=true;previewButton.disabled=true;
 output.textContent='Checking Google event identity twice before saving exclusion…';
 try{
  const t=await token(),acct=await account(t);
  if(acct!==selected.accountId)throw Error('Google account changed');
  const service=await excluder(t,acct,selected.calendarId);
  const result=await service.exclude({review:selected,approved:true});
  output.textContent='Verified Google deletion recorded. Outlook appointment '+
     result.uid+' is permanently excluded from future imports. '+
     'No Google Calendar event was created, updated or deleted.';
 }catch(e){
  output.textContent='Deletion exclusion stopped: '+(e?.message||String(e))+
    '. No Google event writes were performed.';
 }finally{busy=false;previewButton.disabled=false;}
});
});
