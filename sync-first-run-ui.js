// Explicit opt-in first-run setup. Writes ONLY a Drive appDataFolder
// history root after verifying the saved backup and a fresh empty calendar.
// No Calendar event insert/update/delete methods are loaded here.
document.addEventListener('DOMContentLoaded',()=>{
 'use strict';
 const button=document.getElementById('syncInitializeHistoryButton');
 const approval=document.getElementById('syncInitializeApproval');
 const file=document.getElementById('syncInitializeBackupFile');
 const output=document.getElementById('syncInitializeStatus');
 const calendarInput=document.getElementById('googleCalendarId');
 if(!button||!approval||!file||!output||!calendarInput)return;
 async function outlookPreview(){
   const [tab]=await chrome.tabs.query({active:true,currentWindow:true});
   if(!tab?.id)throw Error('Open Outlook Calendar before initializing history');
   const req={
     action:'exportCalendar',destination:'preview',
     timezone:document.getElementById('timezone').value,
     exportDays:Number(document.getElementById('exportDays').value),
     calendarName:document.getElementById('calendarName').value.trim()||null,
     includeDeclined:document.getElementById('includeDeclined').checked,
     includeOOO:document.getElementById('includeOOO').checked
   };
   return new Promise((resolve,reject)=>{
     chrome.tabs.sendMessage(tab.id,req,response=>{
       if(chrome.runtime.lastError||!response?.success||response.delivery!=='preview')
         reject(Error(response?.error||'Outlook preview failed'));
       else resolve(response);
     });
   });
 }
 button.addEventListener('click',async()=>{
   const id=calendarInput.value.trim();
   if(id==='primary'||!id){
     output.textContent='Select a Google calendar using its full ID or the Use my primary Google Calendar button.';
     return;
   }
   if(approval.checked!==true||file.files?.length!==1){
     output.textContent='Select your verified backup file and check explicit approval.';
     return;
   }
   button.disabled=true;
   output.textContent='Verifying calendar backup and Outlook scan…';
   try{
     // OAuth is the first await so the user gesture is preserved.
     const auth=await chrome.identity.getAuthToken({interactive:true});
     const token=typeof auth==='string'?auth:auth?.token;
     if(!token)throw Error('Google authorization failed');
     const selected=file.files[0];
     if(selected.size>50*1024*1024)throw Error('Backup file too large');
     const backup=JSON.parse(await selected.text());
     const service=window.CalendarBridgeBackup.makeBackup(fetch,token);
     const verified=await window.CalendarBridgeBackupVerify.verifySelection(
       backup,id,service);
     if(verified.activeEventCount!==0)throw Error('Destination backup contains active appointments');
     const accountResponse=await fetch(
       'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
       {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+token}});
     if(!accountResponse.ok)throw Error('Google identity verification failed');
     const accountId=(await accountResponse.json()).id;
     if(!accountId)throw Error('Google identity unavailable');
     const sourceResponse=await outlookPreview();
     const journal=window.CalendarBridgeHistoryJournal;
     const store=window.CalendarBridgeDriveJournal.makeStore(
       fetch,token,journal,()=>crypto.randomUUID());
     const deviceIdentity=window.CalendarBridgeDeviceIdentity.makeIdentity(
       chrome.storage.local,()=>crypto.randomUUID(),navigator.locks);
     const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
     const result=await window.CalendarBridgeFirstRunController.initialize({
       calendarId:id,accountId,backup,approved:approval.checked,
       sourceResponse,parseICS:window.CalendarBridgePreview.parseICS,
       backupTool:service,backupVerifier:window.CalendarBridgeBackupVerify,
       captureLive:calendarId=>service.capture(calendarId),
       journal,store,deviceIdentity,lock,firstRun:window.CalendarBridgeFirstRun
     });
     output.textContent='Initialized history for '+result.calendarName+
       '. No Google Calendar appointments were created or changed. '+
       'Synchronization is still disabled.';
   }catch(error){
     output.textContent='Initialization stopped: '+(error?.message||String(error))+
       '. No Calendar appointments were changed. If uncertain, run readiness again.';
   }finally{
     button.disabled=false;
     approval.checked=false;
     file.value='';
   }
 });
});
