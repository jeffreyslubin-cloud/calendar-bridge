// A run-wide Web Lock scope for bulk imports and GET-only recovery.
// Use the SAME Calendar Bridge browser lock as ordinary synchronization.
// Pass scope.within to grouped stager/committer to avoid reacquiring a
// non-reentrant Web Lock inside the run. No fallback if locks unavailable.
(function(root){
'use strict';
function makeScope({accountId,calendarId,runExclusive}={}){
 if(!accountId||!calendarId||calendarId==='primary'||
    typeof runExclusive!=='function')
   throw Error('A real calendar sync exclusive lock is required');
 let active=false;
 async function run(fn){
   if(typeof fn!=='function')throw Error('Locked operation required');
   if(active)throw Error('Overlapping bulk operation is blocked');
   // The underlying lock must be the existing calendar-bridge-sync key.
   return runExclusive(accountId,calendarId,async()=>{
     if(active)throw Error('Overlapping bulk operation is blocked');
     active=true;
     try{return await fn();}finally{active=false;}
   });
 }
 async function within(account,calendar,fn){
   if(account!==accountId||calendar!==calendarId||
      !active||typeof fn!=='function')
     throw Error('Grouped history mutation requires active run-wide lock');
   return fn();
 }
 return {run,within};
}
const api={makeScope};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkLock=api;
})(typeof window!=='undefined'?window:globalThis);
