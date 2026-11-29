// Read-only Google event reconciliation of interrupted create/update writes.
// May finalize a verified match in Drive history, but NEVER issues a Calendar
// POST/PATCH/DELETE. The underlying transactions implement GET-only resume.
(function(root){
'use strict';
function makeRecovery({accountId,calendarId,deviceId,store,journal,planner,
 captureGoogle,createTransaction,updateTransaction}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !store||!journal||!planner||typeof captureGoogle!=='function'||
    typeof createTransaction!=='function'||typeof updateTransaction!=='function')
    throw Error('Missing safe recovery prerequisites');
 async function state(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Missing initialized history');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||
      s.history.calendarId!==calendarId||
      s.history.writerDeviceId!==deviceId)
     throw Error('Wrong account/calendar/history owner');
   return s;
 }
 async function accessible(){
   const g=await captureGoogle(calendarId);
   if(g?.calendar?.id!==calendarId||
      !['owner','writer'].includes(g.calendar.accessRole)||
      !Array.isArray(g.backup?.events)||
      g.backup.events.length!==g.eventCount)
      throw Error('Google destination unavailable for recovery');
   return g;
 }
 function pending(s) {
   return Object.entries(s.history.entries).filter(([uid,e])=>
      e.state==='pending'||e.state==='update-pending');
 }
 async function inspect(){
   await accessible();
   const s=await state(),list=pending(s);
   return {headId:s.head.fileId,count:list.length,
     selected:list.length===1?{
       uid:list[0][0],state:list[0][1].state,
       summary:list[0][1].requested?.summary||''
     }:null};
 }
 async function recover({review,approved}){
   if(approved!==true||!review?.selected?.uid||!review?.headId)
     throw Error('Explicit pending recovery approval required');
   await accessible();
   const s=await state();
   if(s.head.fileId!==review.headId)
     throw Error('History changed since recovery review');
   const list=pending(s);
   if(list.length!==1||list[0][0]!==review.selected.uid||
      list[0][1].state!==review.selected.state)
      throw Error('Pending write identity changed');
   const uid=review.selected.uid;
   const tx=list[0][1].state==='pending'?
      createTransaction():updateTransaction();
   const result=await tx.resumePending(uid);
   return result;
 }
 return {inspect,recover};
}
const api={makeRecovery};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgePendingRecovery=api;
})(typeof window!=='undefined'?window:globalThis);
