// Device ownership repair for Chrome extension reinstall. No Calendar writes.
document.addEventListener('DOMContentLoaded',()=>{
'use strict';
const el=id=>document.getElementById(id);
const calendar=el('googleCalendarId'),reviewButton=el('deviceHandoverReviewButton'),
  transferButton=el('deviceHandoverTransferButton'),
  approve=el('deviceHandoverApprove'),status=el('deviceHandoverStatus');
if(!calendar||!reviewButton||!transferButton||!approve||!status)return;
let review=null,busy=false;
function invalidate(){
 review=null;approve.checked=false;transferButton.disabled=true;
}
calendar.addEventListener('input',invalidate);
async function authorization(){
 const result=await chrome.identity.getAuthToken({interactive:true});
 const token=typeof result==='string'?result:result?.token;
 if(!token)throw Error('Google authorization missing');
 const response=await fetch('https://www.googleapis.com/calendar/v3/users/me/calendarList/primary?fields=id',
   {method:'GET',cache:'no-store',headers:{Authorization:'Bearer '+token}});
 if(!response.ok)throw Error('Google account check failed HTTP '+response.status);
 const accountId=(await response.json()).id;
 if(!accountId)throw Error('Google identity missing');
 return {token,accountId};
}
async function service(token,accountId,calendarId){
 const journal=window.CalendarBridgeHistoryJournal;
 const store=window.CalendarBridgeDriveJournal.makeStore(
    fetch,token,journal,()=>crypto.randomUUID());
 const backup=window.CalendarBridgeBackup.makeBackup(fetch,token);
 const deviceId=await window.CalendarBridgeDeviceIdentity.makeIdentity(
    chrome.storage.local,()=>crypto.randomUUID(),navigator.locks).getOrCreate();
 const lock=window.CalendarBridgeBrowserLock.makeLock(navigator.locks);
 return window.CalendarBridgeDeviceHandover.makeRecovery({
    accountId,calendarId,deviceId,store,journal,
    captureGoogle:id=>backup.capture(id),backupTool:backup,
    runExclusive:(a,c,fn)=>lock.runExclusive(a,c,fn)
 });
}
reviewButton.addEventListener('click',async()=>{
 if(busy)return;
 invalidate();busy=true;reviewButton.disabled=true;
 status.textContent='Reading Drive history and verifying your Google calendar (read-only)…';
 try{
   const calendarId=calendar.value.trim();
   if(!calendarId||calendarId==='primary')
      throw Error('Select your resolved calendar ID');
   const {token,accountId}=await authorization();
   const tool=await service(token,accountId,calendarId);
   review=await tool.inspect();
   if(review.alreadyOwner){
     status.textContent='This installation already owns the history. No transfer necessary.';
     invalidate();return;
   }
   status.textContent='History found: '+review.mapped+
      ' existing mapped appointments, '+review.matched+
      ' still on Google with matching ownership markers. Destination: '+
      review.calendarName+'. No history or events changed. '+
      'Approve ownership transfer only if this is your intended Google calendar.';
   transferButton.disabled=false;
 }catch(e){
   status.textContent='Device review STOPPED: '+(e.message||String(e))+
      '. No history or calendar changes.';
 }finally{busy=false;reviewButton.disabled=false;}
});
transferButton.addEventListener('click',async()=>{
 if(busy||!review||!approve.checked||calendar.value.trim()!==review.calendarId){
   status.textContent='Run the read-only review and explicitly approve the correct calendar first.';
   return;
 }
 const approved=review;invalidate();busy=true;reviewButton.disabled=true;
 status.textContent='Verifying history again before transferring writer identity…';
 try{
   const {token,accountId}=await authorization();
   if(accountId!==approved.accountId)
     throw Error('Google account changed since review');
   const tool=await service(token,accountId,approved.calendarId);
   const result=await tool.recover({review:approved,approved:true,
      confirmation:'TRANSFER DEVICE OWNERSHIP'});
   status.textContent='Writer identity '+result.state+
      '. '+result.mapped+' historical mappings preserved. '+
      'No Google Calendar events were created, edited or deleted. '+
      'You may now run the separate read-only fast-import review.';
 }catch(e){
   status.textContent='Device handover STOPPED: '+(e.message||String(e))+
      '. Do not initialize new history or import again.';
 }finally{busy=false;reviewButton.disabled=false;}
});
});
