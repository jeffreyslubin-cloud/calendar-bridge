// Remember the chosen destination calendar only in Chrome-local
// extension storage. Never synchronize this preference between devices.
// All write guards still revalidate calendar ID, account, role and history.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const input=document.getElementById('googleCalendarId');
if(!input||!chrome?.storage?.local)return;
const KEY='calendarBridgeDedicatedCalendarIdV1';
const primaryButton=document.getElementById('syncSelectPrimaryCalendarButton');
const primaryStatus=document.getElementById('syncSelectPrimaryCalendarStatus');
if(primaryButton&&primaryStatus) {
 primaryButton.addEventListener('click',async()=>{
   primaryButton.disabled=true;
   primaryStatus.textContent='Checking your Google primary calendar identity…';
   try {
     // OAuth must be initiated directly from this click (user gesture).
     const auth=await chrome.identity.getAuthToken({interactive:true});
     const token=typeof auth==='string'?auth:auth?.token;
     if(!token)throw Error('Google authorization failed');
     const response=await fetch(
       'https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
       {method:'GET',cache:'no-store',
         headers:{Authorization:'Bearer '+token}});
     if(!response.ok)throw Error('Primary calendar lookup failed: HTTP '+response.status);
     const id=(await response.json()).id;
     if(typeof id!=='string'||!id.trim()||id==='primary')
       throw Error('Google did not return a canonical primary calendar ID');
     // All existing synchronization code uses the actual calendar ID, not
     // Google's shorthand "primary", for backup, history and write identities.
     input.value=id;
     input.dispatchEvent(new Event('input',{bubbles:true}));
     input.dispatchEvent(new Event('change',{bubbles:true}));
     primaryStatus.textContent='Primary Google Calendar selected. No events changed. Back up your calendar and initialize separate sync history before importing.';
   }catch(e){
     primaryStatus.textContent='Could not select primary calendar: '+(e?.message||String(e));
   }finally{primaryButton.disabled=false;}
 });
}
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
   // The literal 'primary' shorthand is not a write destination; the explicit button resolves its canonical ID.
   // The active field still says primary and all writers reject it.
 }catch(e){
   // Failing to persist a preference never changes sync permissions.
 }
});
});
