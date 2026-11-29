// Explicitly record a VERIFIED manual Google Calendar event deletion.
// NEVER calls Google DELETE; writes only an exclusion tombstone in Drive.
// Requires complete scans, independent 404/410 GET checks, calendar access,
// original active UID mapping, stable journal head and explicit approval.
(function(root){
'use strict';
function makeExcluder({accountId,calendarId,deviceId,store,journal,planner,
 captureGoogle,outlookPreview,parseICS,getById,runExclusive}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
   !store||!journal||!planner||typeof captureGoogle!=='function'||
   typeof outlookPreview!=='function'||typeof parseICS!=='function'||
   typeof getById!=='function'||typeof runExclusive!=='function')
    throw Error('Missing deletion exclusion prerequisites');
 async function load(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Missing valid history');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||
     s.history.calendarId!==calendarId||
     s.history.writerDeviceId!==deviceId)
     throw Error('History account/calendar/owner mismatch');
   return s;
 }
 async function scan(){
   const r=await outlookPreview();
   if(r?.success!==true||r.delivery!=='preview'||r.skippedCount!==0||
      !Number.isSafeInteger(r.eventCount)||r.eventCount<1)
      throw Error('Outlook scan incomplete');
   const e=parseICS(r.ics);
   if(e.length!==r.eventCount||new Set(e.map(x=>x.uid)).size!==e.length)
      throw Error('Outlook identity/count mismatch');
   const g=await captureGoogle(calendarId);
   if(g?.calendar?.id!==calendarId||
      !['owner','writer'].includes(g.calendar.accessRole)||
      !Array.isArray(g.backup?.events)||
      g.backup.events.length!==g.eventCount)
      throw Error('Google calendar access or scan unavailable');
   return {events:e,google:g};
 }
 function candidates(events,g,s){
   const plan=planner.plan(events,g.backup.events,s.history,{
     calendarId,completeOutlook:true,completeGoogle:true});
   const missing=plan.actions.verifyMissing.filter(x=>
     s.history.entries[x.uid]?.state==='active');
   return missing;
 }
 async function inspect(){
   const [s,scans]=await Promise.all([load(),scan()]);
   const missing=candidates(scans.events,scans.google,s);
   return {headId:s.head.fileId,missingCount:missing.length,
     selected:missing.length===1?
       {uid:missing[0].uid,id:missing[0].googleId}:null,
     requiresChoice:missing.length>1};
 }
 async function exclude({review,approved}){
   if(approved!==true||!review?.headId||!review?.selected?.uid||
      !review?.selected?.id)
      throw Error('Explicit approved missing-event choice required');
   return runExclusive(accountId,calendarId,async()=>{
     let s=await load();
     if(s.head.fileId!==review.headId)
       throw Error('History changed since deletion review');
     const scans=await scan();
     const matching=candidates(scans.events,scans.google,s).filter(x=>
       x.uid===review.selected.uid&&x.googleId===review.selected.id);
     if(matching.length!==1)
       throw Error('Google event no longer eligible for exclusion');
     const id=review.selected.id;
     // Google can retain a deleted event as a readable tombstone with
     // status=cancelled (HTTP 200), even when the default list omits it.
     // Require two consistent direct GET outcomes and confirmed calendar access.
     const deletionEvidence=response=>{
       if(response?.state==='not-found-unconfirmed'&&
          [404,410].includes(response.status))return 'missing';
       if(response?.state==='found'&&response.event?.id===id&&
          response.event.status==='cancelled')return 'cancelled';
       return null;
     };
     const first=await getById(id);
     const firstKind=deletionEvidence(first);
     if(!firstKind)
       throw Error('Google deletion not verified by first GET ('+
         (first?.state||'unknown')+
         (first?.event?.status?'/'+first.event.status:'')+')');
     // Independent second Google event GET and fresh calendar access probe.
     const second=await getById(id);
     const accessible=await captureGoogle(calendarId);
     if(deletionEvidence(second)!==firstKind||
        accessible?.calendar?.id!==calendarId||
        !['owner','writer'].includes(accessible.calendar.accessRole))
       throw Error('Google deletion not verified by repeated GET');
     const updated=planner.confirmDeletion(s.history,review.selected.uid,id,{
       firstStatus:first.status,secondStatus:second.status,
       eventStatus:firstKind==='cancelled'?'cancelled':undefined,
       calendarAccessible:true});
     const saved=await store.append(s.head.fileId,updated,accountId,calendarId);
     s=await load();
     if(saved?.fileId!==s.head.fileId||
        s.history.entries[review.selected.uid]?.state!=='excluded')
       throw Error('Exclusion was not durably confirmed');
     return {state:'excluded',uid:review.selected.uid,headId:s.head.fileId};
   });
 }
 return {inspect,exclude};
}
const api={makeExcluder};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeConfirmGoogleDeletion=api;
})(typeof window!=='undefined'?window:globalThis);
