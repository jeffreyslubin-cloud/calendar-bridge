// Routine synchronization dashboard — READ ONLY until explicit
// incremental sync actions are separately reviewed and authorized.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const button=document.getElementById('syncRoutineReviewButton');
const output=document.getElementById('syncRoutineStatus');
const idInput=document.getElementById('googleCalendarId');
if(!button||!output||!idInput)return;
async function getToken(){
 const a=await chrome.identity.getAuthToken({interactive:true});
 const t=typeof a==='string'?a:a?.token;
 if(!t)throw Error('Google authorization unavailable');
 return t;
}
async function getAccountId(t){
 const r=await fetch(
   'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
   {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+t}});
 if(!r.ok)throw Error('Google identity HTTP '+r.status);
 return (await r.json()).id;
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
   },res=>{
     if(chrome.runtime.lastError||!res?.success||res.delivery!=='preview')
       reject(Error(res?.error||'Outlook extraction failed'));
     else resolve(res);
   });
 });
}
button.addEventListener('click',async()=>{
 button.disabled=true;
 output.textContent='Reading Outlook, Google Calendar and imported history…';
 try{
   const calendarId=idInput.value.trim();
   if(!calendarId||calendarId==='primary')
      throw Error('Choose the dedicated work calendar, not primary');
   const t=await getToken();
   const accountId=await getAccountId(t);
   const journal=window.CalendarBridgeHistoryJournal;
   const store=window.CalendarBridgeDriveJournal.makeStore(
     fetch,t,journal,()=>crypto.randomUUID());
   const backup=window.CalendarBridgeBackup.makeBackup(fetch,t);
   const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
     chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
   const reviewer=window.CalendarBridgeRoutineReview.makeReview({
      outlookPreview,parseICS:window.CalendarBridgePreview.parseICS,
      captureGoogle:id=>backup.capture(id),store,journal,
      planner:window.CalendarBridgeSync,accountId,calendarId,deviceId
   });
   const r=await reviewer.inspect();
   output.textContent='Routine sync review for '+r.calendarName+': '+
      r.active+' imported and mapped; '+r.new+' NEW Outlook appointments; '+
      r.sourceUpdates+' Outlook changes; '+r.googleEdits+
      ' Google-side edits (preserved); '+r.missingMapped+
      ' missing mapped events; '+r.pending+' pending writes; '+
      r.unmappedGoogle+' untracked Google events; '+
      r.historyOnly+' older/out-of-window history entries. '+
      'No events changed. Automatic updates and deletions remain disabled.';
 }catch(e){
   output.textContent='Routine review stopped: '+(e?.message||String(e))+
     '. No events changed.';
 }finally{button.disabled=false;}
});
});
