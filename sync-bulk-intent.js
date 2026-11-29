// Slice 3: durable grouped create intentions, with NO Google Calendar writes.
// Staging is never approval to POST. A future engine must independently verify
// its destination scan and each deterministic event ID before any insertion.
(function(root){
'use strict';
const intent=typeof module!=='undefined'&&module.exports?
 require('./sync-create-intent.js'):root.CalendarBridgeCreateIntent;
const safety=typeof module!=='undefined'&&module.exports?
 require('./sync-create-safety.js'):root.CalendarBridgeCreateSafety;
function makeStager({accountId,calendarId,deviceId,store,journal,planner,
                     subtle,runExclusive}={}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !store||typeof store.read!=='function'||typeof store.append!=='function'||
    !journal||typeof journal.validHistory!=='function'||
    !planner||typeof planner.validateHistory!=='function'||
    !subtle||typeof subtle.digest!=='function'||
    typeof runExclusive!=='function')
   throw Error('Incomplete grouped-intent dependencies');
 async function load(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Initialized history unavailable');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||s.history.calendarId!==calendarId||
      s.history.writerDeviceId!==deviceId)
     throw Error('Wrong history account, destination or device');
   return s;
 }
 async function stage({plan,expectedHeadId,maxItems=10}={}){
   if(!plan||plan.calendarId!==calendarId||plan.ready!==true||
      !Array.isArray(plan.newEvents)||!expectedHeadId||
      !Number.isSafeInteger(maxItems)||maxItems<1||maxItems>10)
     throw Error('Verified ready plan, history head and bounded group required');
   // Copy exactly the selected fields. Neither plan nor source is mutated.
   const selected=plan.newEvents.slice(0,maxItems);
   if(!selected.length)throw Error('No new events to stage');
   return runExclusive(accountId,calendarId,async()=>{
     const loaded=await load();
     if(loaded.head.fileId!==expectedHeadId)
       throw Error('History changed since review; replan before staging');
     if(Object.values(loaded.history.entries).some(e=>
         e.state==='pending'||e.state==='update-pending'))
       throw Error('Existing pending operation requires recovery');
     const seenUids=new Set(),ids=new Set();
     let next=loaded.history;
     const pending=[];
     // Construct and validate the ENTIRE group before committing anything.
     for(const source of selected){
       if(!source||seenUids.has(source.uid))
         throw Error('Duplicate or missing group identity');
       seenUids.add(source.uid);
       const googleId=await safety.eventId(accountId,calendarId,source.uid,subtle);
       if(ids.has(googleId))throw Error('Deterministic ID collision');
       ids.add(googleId);
       next=intent.begin(next,source.uid,googleId,source,journal.validHistory);
       pending.push({uid:source.uid,googleId});
     }
     journal.validHistory(next);
     // A single immutable Drive snapshot persists every pending intent.
     const receipt=await store.append(expectedHeadId,next,accountId,calendarId);
     // Verify through the authoritative returned Drive state, or fresh read.
     const confirmed=receipt?.verifiedState||await load();
     if(!receipt?.fileId||confirmed?.state!=='loaded'||
        confirmed.head?.fileId!==receipt.fileId||!confirmed.history)
       throw Error('Grouped pending intents not durably verified');
     journal.validHistory(confirmed.history);
     planner.validateHistory(confirmed.history,calendarId);
     if(confirmed.history.accountId!==accountId||
        confirmed.history.calendarId!==calendarId||
        confirmed.history.writerDeviceId!==deviceId)
       throw Error('Verified history identity changed');
     for(const item of pending){
       const entry=confirmed.history.entries[item.uid];
       if(entry?.state!=='pending'||entry.googleId!==item.googleId)
         throw Error('Staged pending identity not verified');
       const expected=next.entries[item.uid].requested;
       if(['summary','location','start','end'].some(k=>entry.requested?.[k]!==expected[k]))
         throw Error('Staged pending fields not verified');
     }
     return {state:'pending-durable',headId:receipt.fileId,pending};
   });
 }
 return {stage};
}
const api={makeStager};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkIntent=api;
})(typeof window!=='undefined'?window:globalThis);
