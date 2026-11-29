// Remember the user's dedicated destination calendar only in Chrome-local
// extension storage. Never synchronize this preference between devices.
// All write guards still revalidate calendar ID, account, role and history.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const input=document.getElementById('googleCalendarId');
if(!input||!chrome?.storage?.local)return;
const KEY='calendarBridgeDedicatedCalendarIdV1';
(async()=>{
 try{
   const data=await chrome.storage.local.get(KEY);
   const id=data?.[KEY];
   if(typeof id==='string'&&id.trim()&&id!=='primary'&&
      input.value==='primary') {
     input.value=id;
     input.dispatchEvent(new Event('change',{bubbles:true}));
   }
 }catch(e){
   // A failed preference read must never silently authorize another calendar.
 }
})();
input.addEventListener('change',async()=>{
 const id=input.value.trim();
 try{
   if(id&&id!=='primary')await chrome.storage.local.set({[KEY]:id});
   // We intentionally retain a last good dedicated ID if user enters primary.
   // The active field still says primary and all writers reject it.
 }catch(e){
   // Failing to persist a preference never changes sync permissions.
 }
});
});
