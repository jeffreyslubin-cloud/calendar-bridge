// Slice 6: orchestrate the isolated bulk components for mock-driven testing.
// NOT loaded by popup/manifest. No automatic fallback or retry of Calendar POST.
// The caller must supply complete, authoritative Outlook and Google scans.
// Live UI authorization and account checks remain for Slices 8–9.
// The injected lock scope must use the same Web Lock as ordinary sync.
(function(root){
'use strict';
const bulk=typeof module!=='undefined'&&module.exports?
 require('./sync-bulk-planner.js'):root.CalendarBridgeBulkPlanner;
const safety=typeof module!=='undefined'&&module.exports?
 require('./sync-create-safety.js'):root.CalendarBridgeCreateSafety;
const planner=typeof module!=='undefined'&&module.exports?
 require('./sync-planner.js'):root.CalendarBridgeSync;
const recovery=typeof module!=='undefined'&&module.exports?
 require('./sync-create-recovery.js'):root.CalendarBridgeCreateRecovery;
const reads=typeof module!=='undefined'&&module.exports?
 require('./sync-bulk-read-pool.js'):root.CalendarBridgeBulkReadPool;
function sourceKey(events){
 if(!Array.isArray(events))throw Error('Outlook scan missing');
 return JSON.stringify(events.map(e=>[e.uid,e.summary,e.location||'',e.start,e.end])
   .sort((a,b)=>a[0].localeCompare(b[0])));
}
function googleKey(events){
 if(!Array.isArray(events))throw Error('Google scan missing');
 // Include contents, not just IDs: changing an existing Google appointment
 // must invalidate a stale approval before any pending history is written.
 return JSON.stringify(events.map(e=>({
   id:e.id,summary:e.summary||'',location:e.location||'',
   start:e.start,end:e.end,status:e.status||'confirmed',
   iCalUID:e.iCalUID||'',recurringEventId:e.recurringEventId||'',
   extendedProperties:e.extendedProperties||null
 })).sort((a,b)=>String(a.id).localeCompare(String(b.id))));
}
function makeEngine({accountId,calendarId,deviceId,store,journal,
 readOutlook,readGoogle,reader,stager,committer,writer,subtle,runExclusive,
 authorizeGroup=async()=>{}}={}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
   !store||typeof store.read!=='function'||!journal||
   typeof journal.validHistory!=='function'||
   typeof readOutlook!=='function'||typeof readGoogle!=='function'||
   !reader||typeof reader.getById!=='function'||
   !stager||typeof stager.stage!=='function'||
   !committer||typeof committer.commit!=='function'||
   !writer||typeof writer.insertGroup!=='function'||
   !subtle||typeof subtle.digest!=='function'||
   typeof runExclusive!=='function'||typeof authorizeGroup!=='function')
   throw Error('Incomplete isolated bulk engine dependencies');
 let running=false;
 async function history(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
     throw Error('Initialized history required');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||
     s.history.calendarId!==calendarId||
     s.history.writerDeviceId!==deviceId)
     throw Error('Wrong account, calendar or device');
   return s;
 }
 async function outlook(){
   const r=await readOutlook();
   if(!r||r.complete!==true||!Array.isArray(r.events))
     throw Error('Incomplete Outlook scan');
   return r.events;
 }
 async function google(){
   const r=await readGoogle();
   if(!r||r.complete!==true||r.calendarId!==calendarId||
     !['owner','writer'].includes(r.accessRole)||
     !Array.isArray(r.events))
     throw Error('Incomplete or wrong Google destination scan');
   return r.events;
 }
 function prepare(events,googleEvents,h){
   return bulk.prepare({outlook:events,googleEvents,
     history:h,calendarId,completeOutlook:true,completeGoogle:true});
 }
 async function inspect(){
   const events=await outlook();
   const [g,s]=await Promise.all([google(),history()]);
   const plan=prepare(events,g,s.history);
   return {calendarId,headId:s.head.fileId,
     sourceDigest:sourceKey(events),googleDigest:googleKey(g),
     ready:plan.ready,blockers:plan.blockers,
     newCount:plan.newEvents.length,counts:plan.counts,
     // Bounded confirmation list for explicit approval; not a write permit.
     preview:plan.newEvents.slice(0,3).map(e=>({uid:e.uid,
       summary:e.summary,start:e.start,end:e.end})),
     // Full explicit review list. The 200-item bound matches the existing
     // engine maximum (20 groups × 10 events). Never truncate approval.
     proposed:plan.newEvents.length<=200?plan.newEvents.map(e=>({
       uid:e.uid,summary:e.summary,start:e.start,end:e.end})):null};
 }
 async function run({review,approved,maxGroups=20,groupSize=10,onProgress}={}){
   if(approved!==true||review?.calendarId!==calendarId||
     !review?.ready||!review.headId||!review.sourceDigest||
     !review.googleDigest||!Number.isSafeInteger(maxGroups)||
     maxGroups<1||maxGroups>20||
     !Number.isSafeInteger(groupSize)||groupSize<1||groupSize>10)
     throw Error('Explicit matching bulk review and bounded approval required');
   if(!Array.isArray(review.proposed)||
     review.proposed.length!==review.newCount||
     review.proposed.length>200||
     new Set(review.proposed.map(e=>e.uid)).size!==review.proposed.length||
     review.proposed.some(e=>!e.uid||!e.summary||!e.start||!e.end))
     throw Error('Complete exact-appointment approval list required');
   const approvedEvents=new Map(review.proposed.map(e=>[e.uid,e]));
   const matchesApproved=e=>{
     const a=approvedEvents.get(e.uid);
     return a&&['summary','start','end'].every(k=>a[k]===e[k]);
   };
   if(running)throw Error('Bulk import already running');
   running=true;
   let created=0,groups=0;
   const stopped=(reason,extra={})=>({
     state:'halted',created,groups,reason,...extra});
   try{return await runExclusive(async()=>{
     const events=await outlook();
     if(sourceKey(events)!==review.sourceDigest)
       throw Error('Outlook changed since review');
     for(let group=0;group<maxGroups;group++){
       const [g,s]=await Promise.all([google(),history()]);
       if(group===0&&(s.head.fileId!==review.headId||
         googleKey(g)!==review.googleDigest))
         throw Error('History or Google calendar changed since review');
       const plan=prepare(events,g,s.history);
       if(!plan.ready)
         return stopped('Bulk plan blocked: '+plan.blockers.join(', '));
       // A previously reviewed full-list approval can never grow to include
       // newly discovered or altered appointment identities between groups.
       if(plan.newEvents.some(e=>!matchesApproved(e)))
         return stopped('Proposed appointments differ from approved review; re-review required');
       if(!plan.newEvents.length){
         return {state:'complete',created,groups,remaining:0};
       }
       const selected=plan.newEvents.slice(0,groupSize);
       // A live caller may insist on a fresh, checksum-verified backup and
       // full write-gate approval before any pending intent is persisted.
       await authorizeGroup({events,googleEvents:g,history:s.history,
         selected,headId:s.head.fileId});
       // Only the pure existing planner may choose additions. The event
       // construction and deterministic ID logic are shared with legacy sync.
       const existingPlan=planner.plan(events,g,s.history,{
         calendarId,completeOutlook:true,completeGoogle:true});
       const payloads=[];
       for(const e of selected){
         const candidate=await safety.prepareAdd(e,s.history,{
           accountId,calendarId,completeOutlook:true,completeGoogle:true,
           expectedHistoryFileId:s.head.fileId,plan:existingPlan,
           googleEvents:g,subtle});
         if(candidate.state!=='candidate-only')
           return stopped('Existing event ID requires reconciliation');
         payloads.push(candidate);
       }
       // Drive pending intent is durably verified BEFORE any Calendar POST.
       let staged;
       try{
         staged=await stager.stage({plan,expectedHeadId:s.head.fileId,
           maxItems:groupSize});
       }catch(e){
         return stopped('Pending intent staging stopped: '+(e.message||e));
       }
       const pending=staged.pending;
       if(pending.length!==selected.length||
         pending.some((p,i)=>p.uid!==selected[i].uid||
           p.googleId!==payloads[i].id))
         return stopped('Persisted pending identities disagree with planned IDs');
       // Verify the returned Drive head and all pending identities before
       // touching Calendar. A prior pending intent is not a POST permit.
       const durable=await history();
       if(durable.head.fileId!==staged.headId||
         pending.some(p=>durable.history.entries[p.uid]?.state!=='pending'||
           durable.history.entries[p.uid]?.googleId!==p.googleId))
         return stopped('Pending snapshot changed; recovery required');
       // GET-before-POST prevents known collisions. Unknown outcomes stop,
       // leaving all staged intents for future read-only reconciliation.
       try{
         const checks=await reads.map(pending,p=>reader.getById(p.googleId));
         if(checks.some(c=>c?.state!=='not-found-unconfirmed'))
           return stopped('Event ID exists or pre-write GET uncertain; recovery required');
       }catch(e){
         return stopped('Pre-write Google check failed: '+(e.message||e));
       }
       let written;
       try{
         written=await writer.insertGroup({pending,
           events:payloads.map(p=>p.event),verifiedHeadId:staged.headId});
       }catch(e){
         return stopped('Batch submission uncertain: '+(e.message||e));
       }
       // Even successful POST responses are NOT proof of creation.
       // Independently GET all IDs, including failed/unknown subrequests:
       // a failed response does not prove the server did not write.
       const confirmations=await reads.map(pending,async p=>{
         try{
           const read=await reader.getById(p.googleId);
           if(read?.state!=='found')return false;
           const source=selected.find(e=>e.uid===p.uid);
           const checked=recovery.inspectRecoveredEvent(p.googleId,source,read.event);
           return checked.state==='safe-to-record-existing';
         }catch{return false;}
       });
       const confirmed=pending.filter((p,i)=>confirmations[i]).map(p=>p.uid);
       const unresolved=pending.length-confirmed.length;
       // Commit only the independently verified subset; unresolved entries
       // stay pending. Any uncertain batch halts after this reconciliation.
       if(confirmed.length){
         try{
           const receipt=await committer.commit({uids:confirmed,
             expectedHeadId:staged.headId});
           if(receipt.state!=='mapped-durable'||
             receipt.mapped.length!==confirmed.length)
             throw Error('Incorrect verified mapping receipt');
           created+=confirmed.length;
         }catch(e){
           return stopped('Grouped mapping commit uncertain: '+(e.message||e));
         }
       }
       groups++;
       if(typeof onProgress==='function')
         onProgress({created,groups,groupSize:pending.length});
       if(unresolved)
         return stopped('Unresolved Google results require GET-only recovery',
           {pending:unresolved});
       // A success is accounted for only after Drive verification; continue
       // with fresh Google and history scans before the next group.
     }
     const [g,s]=await Promise.all([google(),history()]);
     const plan=prepare(events,g,s.history);
     if(!plan.ready)return stopped('Final plan blocked: '+plan.blockers.join(', '));
     return plan.newEvents.length?
       {state:'limit-reached',created,groups,remaining:plan.newEvents.length}:
       {state:'complete',created,groups,remaining:0};
   });}finally{running=false;}
 }
 return {inspect,run};
}
const api={makeEngine,sourceKey,googleKey};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkEngine=api;
})(typeof window!=='undefined'?window:globalThis);
