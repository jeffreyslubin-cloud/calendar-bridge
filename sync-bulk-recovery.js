// Slice 7: explicit GET-only reconciliation of interrupted bulk creations.
// A missing Google event never authorizes a second POST. Verified mappings
// may be committed in one Drive snapshot; all others remain pending.
(function(root){
'use strict';
const safe=typeof module!=='undefined'&&module.exports?
 require('./sync-create-safety.js'):root.CalendarBridgeCreateSafety;
const check=typeof module!=='undefined'&&module.exports?
 require('./sync-create-recovery.js'):root.CalendarBridgeCreateRecovery;
const planner=typeof module!=='undefined'&&module.exports?
 require('./sync-planner.js'):root.CalendarBridgeSync;
function makeRecovery({accountId,calendarId,deviceId,store,journal,reader,
  committer,readGoogle,subtle,runExclusive}={}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !store||typeof store.read!=='function'||
    !journal||typeof journal.validHistory!=='function'||
    !reader||typeof reader.getById!=='function'||
    !committer||typeof committer.commit!=='function'||
    typeof readGoogle!=='function'||!subtle||
    typeof subtle.digest!=='function'||typeof runExclusive!=='function')
   throw Error('Incomplete bulk recovery dependencies');
 async function state(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Initialized history unavailable');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||
      s.history.calendarId!==calendarId||
      s.history.writerDeviceId!==deviceId)
     throw Error('History owned by another account or device');
   return s;
 }
 async function accessible(){
   const g=await readGoogle();
   if(g?.complete!==true||g.calendarId!==calendarId||
     !['owner','writer'].includes(g.accessRole)||
     !Array.isArray(g.events))
     throw Error('Google calendar unavailable for safe recovery');
 }
 function pending(history){
   return Object.entries(history.entries)
     .filter(([,e])=>e.state==='pending')
     .map(([uid,e])=>({uid,googleId:e.googleId}));
 }
 async function inspect(){
   await accessible();
   const s=await state();
   const items=pending(s.history);
   return {headId:s.head.fileId,calendarId,items,
     count:items.length,
     updatePending:Object.values(s.history.entries)
       .filter(e=>e.state==='update-pending').length};
 }
 async function recover({review,approved}={}){
   if(approved!==true||review?.calendarId!==calendarId||
      !review?.headId||!Array.isArray(review.items)||
      review.items.length<1||review.items.length>10||
      review.updatePending!==0)
     throw Error('Explicit, current bounded recovery review required');
   return runExclusive(async()=>{
     await accessible();
     const s=await state();
     if(s.head.fileId!==review.headId||
       JSON.stringify(pending(s.history))!==JSON.stringify(review.items)||
       Object.values(s.history.entries).some(e=>e.state==='update-pending'))
       throw Error('Pending history changed since recovery review');
     const verified=[],unresolved=[];
     for(const item of review.items){
       const entry=s.history.entries[item.uid];
       const id=await safe.eventId(accountId,calendarId,item.uid,subtle);
       if(entry?.state!=='pending'||id!==item.googleId)
         throw Error('Pending deterministic ID mismatch');
       try{
         const found=await reader.getById(id);
         if(found?.state!=='found'){
           unresolved.push({uid:item.uid,reason:'not-confirmed'});
           continue;
         }
         const checked=check.inspectRecoveredEvent(id,{
           uid:item.uid,...entry.requested},found.event);
         if(checked.state==='safe-to-record-existing')verified.push(item.uid);
         else unresolved.push({uid:item.uid,reason:'modified-or-unsafe'});
       }catch{
         unresolved.push({uid:item.uid,reason:'read-failed'});
       }
     }
     let headId=s.head.fileId;
     if(verified.length){
       const committed=await committer.commit({
         uids:verified,expectedHeadId:headId});
       if(committed?.state!=='mapped-durable'||
          committed.mapped?.length!==verified.length)
         throw Error('Recovery history commit not verified');
       headId=committed.headId;
     }
     return {state:unresolved.length?'pending-review':'recovered',
       verified:verified.length,unresolved,headId};
   });
 }
 return {inspect,recover};
}
const api={makeRecovery};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkRecovery=api;
})(typeof window!=='undefined'?window:globalThis);
