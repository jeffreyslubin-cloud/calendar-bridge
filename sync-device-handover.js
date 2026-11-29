// Explicit single-writer handover after an extension reinstall.
// NEVER reinitializes history, reconstructs mappings, or writes Calendar events.
// Google account access alone is not enough: inspect requires a verified full
// destination snapshot, immutable Drive chain, no pending writes and matching
// Calendar Bridge ownership markers on present mapped Google events.
(function(root){
'use strict';
const planner=typeof module!=='undefined'&&module.exports?
 require('./sync-planner.js'):root.CalendarBridgeSync;
function makeRecovery({accountId,calendarId,deviceId,store,journal,
  captureGoogle,backupTool,runExclusive}={}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !store||typeof store.read!=='function'||typeof store.append!=='function'||
    !journal||typeof journal.validHistory!=='function'||
    !captureGoogle||typeof captureGoogle!=='function'||
    !backupTool||typeof backupTool.verify!=='function'||
    typeof runExclusive!=='function')
    throw Error('Missing device handover safeguards');
 function validate(s){
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Existing Drive history unavailable');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||s.history.calendarId!==calendarId)
     throw Error('Google account/calendar does not match Drive history');
   if(typeof s.history.writerDeviceId!=='string'||
      !/^device-[0-9a-f]{32}$/.test(s.history.writerDeviceId))
     throw Error('Existing history writer identity is invalid');
   if(Object.values(s.history.entries).some(e=>
      e.state==='pending'||e.state==='update-pending'))
     throw Error('Pending operations require separate recovery before handover');
   return s;
 }
 async function verifyGoogle(s){
   const g=await captureGoogle(calendarId);
   if(g?.calendar?.id!==calendarId||
      !['owner','writer'].includes(g.calendar.accessRole)||
      g.backup?.calendar?.id!==calendarId||
      !Array.isArray(g.backup.events)||
      g.backup.events.length!==g.eventCount||
      !/^[a-f0-9]{64}$/.test(g.sha256||'')||
      g.backup.checksum?.value!==g.sha256)
     throw Error('Incomplete or unverified destination backup');
   await backupTool.verify(g.backup);
   const items=new Map(g.backup.events.filter(x=>x?.status!=='cancelled')
     .map(e=>[e.id,e]));
   let mapped=0,matched=0;
   for(const [uid,entry] of Object.entries(s.history.entries)){
     if(entry.state!=='active')continue;
     mapped++;
     const e=items.get(entry.googleId);
     if(!e)continue; // A previously deleted event must remain deleted.
     const marker=e.extendedProperties?.private;
     if(marker?.calendarBridge!=='v1'||
        marker.calendarBridgeUid!==uid)
       throw Error('Mapped Google event ownership marker mismatch');
     matched++;
   }
   if(mapped===0||matched===0)
     throw Error('Cannot establish continuity with existing mapped events');
   return {checksum:g.sha256,mapped,matched,calendarName:g.calendar.summary,
     googleCount:g.eventCount};
 }
 async function inspect(){
   const s=validate(await store.read(accountId,calendarId));
   const proof=await verifyGoogle(s);
   return {state:'handover-review',accountId,calendarId,
     headId:s.head.fileId,previousDeviceId:s.history.writerDeviceId,
     newDeviceId:deviceId,alreadyOwner:s.history.writerDeviceId===deviceId,
     ...proof};
 }
 async function recover({review,approved,confirmation}={}){
   if(approved!==true||confirmation!=='TRANSFER DEVICE OWNERSHIP'||
      review?.state!=='handover-review'||review.accountId!==accountId||
      review.calendarId!==calendarId||review.newDeviceId!==deviceId||
      !review.headId||!review.checksum)
     throw Error('Explicit device ownership transfer approval required');
   return runExclusive(accountId,calendarId,async()=>{
     const s=validate(await store.read(accountId,calendarId));
     if(s.head.fileId!==review.headId||
       s.history.writerDeviceId!==review.previousDeviceId)
       throw Error('Drive history changed after recovery review');
     const proof=await verifyGoogle(s);
     if(proof.checksum!==review.checksum||proof.mapped!==review.mapped||
        proof.matched!==review.matched||proof.googleCount!==review.googleCount)
       throw Error('Google destination changed after recovery review');
     if(s.history.writerDeviceId===deviceId)
       return {state:'already-owner',headId:s.head.fileId,
         mapped:proof.mapped,verified:proof.matched};
     const next={...s.history,writerDeviceId:deviceId,
       entries:JSON.parse(JSON.stringify(s.history.entries))};
     journal.validHistory(next);
     const receipt=await store.append(s.head.fileId,next,accountId,calendarId);
     const verified=receipt?.verifiedState||await store.read(accountId,calendarId);
     if(!receipt?.fileId||verified?.state!=='loaded'||
        verified.head?.fileId!==receipt.fileId||!verified.history||
        verified.history.accountId!==accountId||
        verified.history.calendarId!==calendarId||
        verified.history.writerDeviceId!==deviceId||
        JSON.stringify(verified.history.entries)!==
          JSON.stringify(s.history.entries))
       throw Error('Device handover snapshot unverified; stop and re-inspect');
     return {state:'ownership-transferred',headId:receipt.fileId,
       mapped:proof.mapped,verified:proof.matched};
   });
 }
 return {inspect,recover};
}
const api={makeRecovery};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeDeviceHandover=api;
})(typeof window!=='undefined'?window:globalThis);
