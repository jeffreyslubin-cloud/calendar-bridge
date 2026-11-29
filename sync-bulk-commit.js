// Slice 4: finalize a bounded group of ALREADY persisted pending creations.
// Only GET-by-ID checks Google. No calendar create/update/delete operations.
// If any requested event cannot be verified, commit NOTHING; pending entries
// remain available for explicit recovery. No automatic re-POST is allowed.
(function(root){
'use strict';
const intent=typeof module!=='undefined'&&module.exports?
 require('./sync-create-intent.js'):root.CalendarBridgeCreateIntent;
const safety=typeof module!=='undefined'&&module.exports?
 require('./sync-create-safety.js'):root.CalendarBridgeCreateSafety;
const recovery=typeof module!=='undefined'&&module.exports?
 require('./sync-create-recovery.js'):root.CalendarBridgeCreateRecovery;
const reads=typeof module!=='undefined'&&module.exports?
 require('./sync-bulk-read-pool.js'):root.CalendarBridgeBulkReadPool;
function makeCommitter({accountId,calendarId,deviceId,store,journal,planner,
                       reader,subtle,runExclusive}={}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !store||typeof store.read!=='function'||typeof store.append!=='function'||
    !journal||typeof journal.validHistory!=='function'||
    !planner||typeof planner.validateHistory!=='function'||
    !reader||typeof reader.getById!=='function'||
    !subtle||typeof subtle.digest!=='function'||
    typeof runExclusive!=='function')
   throw Error('Incomplete grouped-commit dependencies');
 async function load(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Initialized history unavailable');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||s.history.calendarId!==calendarId||
      s.history.writerDeviceId!==deviceId)
     throw Error('Wrong history account, calendar or device');
   return s;
 }
 async function commit({uids,expectedHeadId}={}){
   if(!Array.isArray(uids)||!uids.length||uids.length>10||
      !uids.every(uid=>typeof uid==='string'&&uid.trim())||
      new Set(uids).size!==uids.length||!expectedHeadId)
     throw Error('Unique pending UIDs, bounded group and history head required');
   return runExclusive(accountId,calendarId,async()=>{
     const loaded=await load();
     if(loaded.head.fileId!==expectedHeadId)
       throw Error('History changed; recheck pending items');
     const selected=[];
     const ids=new Set();
     for(const uid of uids){
       const entry=loaded.history.entries[uid];
       if(entry?.state!=='pending'||!entry.googleId||!entry.requested)
         throw Error('Only persisted pending creations may be finalized');
       const expectedId=await safety.eventId(accountId,calendarId,uid,subtle);
       if(expectedId!==entry.googleId||ids.has(expectedId))
         throw Error('Pending deterministic event ID mismatch');
       ids.add(expectedId);
       selected.push({uid,id:expectedId,source:{uid,...entry.requested}});
     }
     // Each result is an authoritative GET-by-ID. The Google event must have
     // matching ownership markers and unchanged requested fields.
     const verified=await reads.map(selected,async item=>{
       const result=await reader.getById(item.id);
       if(result?.state!=='found')
         throw Error('Google event not independently confirmed; leave pending');
       const checked=recovery.inspectRecoveredEvent(item.id,item.source,result.event);
       if(checked.state!=='safe-to-record-existing')
         throw Error(checked.reason||'Google event mismatch; leave pending');
       return checked;
     });
     let next=loaded.history;
     for(let i=0;i<selected.length;i++){
       const item=selected[i];
       next=intent.complete(next,item.uid,item.id,verified[i],journal.validHistory);
     }
     journal.validHistory(next);
     // ONE durable append for the whole verified group.
     const receipt=await store.append(expectedHeadId,next,accountId,calendarId);
     const confirmed=receipt?.verifiedState||await load();
     if(!receipt?.fileId||confirmed?.state!=='loaded'||
        confirmed.head?.fileId!==receipt.fileId||!confirmed.history)
       throw Error('Grouped history commit not durably verified');
     journal.validHistory(confirmed.history);
     planner.validateHistory(confirmed.history,calendarId);
     if(confirmed.history.accountId!==accountId||
        confirmed.history.calendarId!==calendarId||
        confirmed.history.writerDeviceId!==deviceId||
        JSON.stringify(confirmed.history.entries)!==JSON.stringify(next.entries))
       throw Error('Committed history differs from verified group');
     return {state:'mapped-durable',headId:receipt.fileId,
       mapped:selected.map(({uid,id})=>({uid,googleId:id}))};
   });
 }
 return {commit};
}
const api={makeCommitter};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkCommit=api;
})(typeof window!=='undefined'?window:globalThis);
