// One reviewed synchronization workflow: add new Outlook events, conditionally
// update unedited Google mappings, leave manual Google edits/deletions intact.
// No Google DELETE operation exists. Source-window absence is NOT deletion.
// User must approve every run; maximum 25 writes per approval.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
 require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
const shape=typeof module!=='undefined'&&module.exports?
 require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
function sourceFields(e){
 return [e.uid,e.summary,e.location||'',e.start,e.end];
}
function canonical(events){
 if(!Array.isArray(events)||!events.length)
   throw Error('Empty Outlook source scan');
 return JSON.stringify(events.map(e=>{
   shape.kind(e);return sourceFields(e);
 }).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b))));
}
// Quarantine every occurrence of an ambiguous UID. An identity shared by
// different appointments is NOT safe to add, update, or match to history.
// Exact repeats of one Outlook DOM record are safe to collapse.
function partitionSource(events){
 if(!Array.isArray(events)||!events.length)
   throw Error('Empty Outlook source scan');
 const groups=new Map();
 for(const e of events){
   shape.kind(e);
   if(!groups.has(e.uid))groups.set(e.uid,[]);
   groups.get(e.uid).push(e);
 }
 const safe=[],collisions=[];
 let exactDuplicates=0;
 for(const items of groups.values()){
   const unique=new Map(items.map(e=>[JSON.stringify(sourceFields(e)),e]));
   exactDuplicates+=items.length-unique.size;
   if(unique.size===1){safe.push(unique.values().next().value);continue;}
   const descriptions=[...unique.values()].map(e=>({
     summary:e.summary,start:e.start,end:e.end
   }));
   collisions.push({uid:items[0].uid,appointments:descriptions});
 }
 return {events:safe,collisions,exactDuplicates,
   sourceDigest:canonical(events)};
}
const REVIEW_TTL_MS=5*60*1000;
function normalizeSource(events){
 const parsed=partitionSource(events);
 if(parsed.collisions.length){
   const d=parsed.collisions[0].appointments;
   throw Error('Outlook assigned the same event ID to two DIFFERENT '+
     'appointments: '+d.map(e=>e.summary+' ['+e.start+
     ' — '+e.end+']').join(' and ')+
     '. Sync stopped to protect existing Google mappings');
 }
 return parsed.events;
}
function makeSync({accountId,calendarId,deviceId,outlookPreview,parseICS,
 captureGoogle,store,journal,planner,backupTool,writeGate,
 createTransaction,updateTransaction,groupCreate=null}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !outlookPreview||!parseICS||!captureGoogle||!store||!journal||
    !planner||!backupTool||!writeGate||!createTransaction||!updateTransaction)
    throw Error('Missing routine synchronization dependencies');
 let running=false;
 async function source(){
   const r=await outlookPreview();
   if(r?.success!==true||r.delivery!=='preview'||r.skippedCount!==0||
      !Number.isSafeInteger(r.eventCount)||r.eventCount<1||
      typeof r.ics!=='string')
      throw Error('Incomplete Outlook export');
   const e=parseICS(r.ics);
   if(!Array.isArray(e)||e.length!==r.eventCount)
      throw Error('Outlook count mismatch');
   return {...partitionSource(e),rawEvents:e};
 }
 async function destination(){
   const g=await captureGoogle(calendarId);
   if(g?.calendar?.id!==calendarId||
      !['owner','writer'].includes(g.calendar.accessRole)||
      g.backup?.calendar?.id!==calendarId||
      !Array.isArray(g.backup.events)||
      g.eventCount!==g.backup.events.length||
      !/^[a-f0-9]{64}$/.test(g.sha256||'')||
      g.backup.checksum?.value!==g.sha256)
      throw Error('Incomplete Google calendar backup');
   await backupTool.verify(g.backup);
   const active=eventView.active(g.backup.events);
   const recurring=active.filter(e=>e.recurrence||e.recurringEventId);
   const standalone=active.filter(e=>!e.recurrence&&!e.recurringEventId);
   return {...g,eventCount:standalone.length,recurring,allActive:active,
      backup:{...g.backup,events:standalone}};
 }
 async function history(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
      throw Error('Initialized history unavailable');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||
      s.history.calendarId!==calendarId||
      s.history.writerDeviceId!==deviceId)
      throw Error('History account or device mismatch');
   return s;
 }
 function classify(events,g,s){
   // Quarantine planner identities that require human reconciliation, without
   // granting an adoption or changing any existing UID / history entry.
   // Repeat because removing an ambiguous source may expose another candidate
   // match. Never permit uncertain identities into either write transaction.
   const recurring=g.recurring||[];
   const recurringIds=new Set(recurring.map(x=>x.id));
   const relatedTitles=new Set(recurring.map(x=>
     String(x.summary||'').trim().replace(/\s+/g,' ').toLowerCase())
     .filter(Boolean));
   const relatedUids=new Set(recurring.map(x=>x.iCalUID).filter(Boolean));
   const blocked=[];
   const eligible=events.filter(e=>{
     const mappedId=s.history.entries[e.uid]?.googleId;
     const match=recurringIds.has(mappedId)||
       relatedUids.has(e.uid)||
       relatedTitles.has(String(e.summary||'').trim()
         .replace(/\s+/g,' ').toLowerCase());
     if(match)blocked.push({uid:e.uid,summary:e.summary,
       start:e.start,end:e.end,type:'recurrence',
       reason:'Related to an existing Google recurring appointment'});
     return !match;
   });
   let candidates=eligible;
   let plan;
   for(let pass=0;pass<=events.length;pass++){
     plan=planner.plan(candidates,g.backup.events,s.history,{
       calendarId,completeOutlook:true,completeGoogle:true});
     const suspects=[...plan.actions.ambiguous.map(x=>({...x,type:'ambiguous'})),
       ...plan.actions.adopt.map(x=>({...x,type:'adoption-required'}))];
     if(!suspects.length)break;
     const ids=new Set(suspects.map(x=>x.uid));
     blocked.push(...suspects.map(x=>{
       const e=candidates.find(a=>a.uid===x.uid);
       return {uid:x.uid,summary:e?.summary||'(untitled)',
         start:e?.start||'',end:e?.end||'',
         reason:x.reason||x.match||x.type,type:x.type};
     }));
     candidates=candidates.filter(e=>!ids.has(e.uid));
     if(!candidates.length){
       plan=planner.plan([],g.backup.events,s.history,{
         calendarId,completeOutlook:true,completeGoogle:true});
       break;
     }
     if(pass===events.length)
       throw Error('Could not safely isolate Outlook identities');
   }
   // An unfinished write has to be reconciled before issuing ANY new write.
   if(Object.values(s.history.entries).some(e=>
      e.state==='pending'||e.state==='update-pending'))
      throw Error('Pending creation/update requires GET-only recovery');
   const mapped=new Set(Object.values(s.history.entries)
      .map(e=>e.googleId).filter(Boolean));
   const unknownBridge=g.allActive.filter(e=>!mapped.has(e.id)&&
      (e.extendedProperties?.private?.calendarBridge==='v1'));
   if(unknownBridge.length)
     throw Error('Unmapped Calendar Bridge event detected');
   return {plan,eligible:candidates,blocked};
 }
 function auth(events,g){
   const permit={
     schema:1,userApproved:true,accountId,calendarId,
     calendarName:g.calendar.summary,
     destination:{id:calendarId,summary:g.calendar.summary,
       accessRole:g.calendar.accessRole},
     backup:{verified:true,accountId,calendarId,
       backupId:'sync-sha256:'+g.sha256,checksum:g.sha256,
       eventCount:g.eventCount},
     scan:{completeOutlook:true,completeGoogle:true,
       outlookCount:events.length,googleCount:g.eventCount}
   };
   writeGate.assertAuthorized(permit,accountId,calendarId);
   return permit;
 }
 async function inspect(){
   const scan=await source(),events=scan.events;
   const g=await destination(),s=await history();
   const {plan,eligible,blocked}=classify(events,g,s);
   const current=new Set(events.map(e=>e.uid));
   return {calendarName:g.calendar.summary,
     headId:s.head.fileId,sourceDigest:scan.sourceDigest,
     // Ephemeral only: the popup retains the full reviewed Outlook scan,
     // eliminating a second 20–30s Outlook calendar traversal on approval.
     sourceSnapshot:scan.rawEvents.map(e=>({...e})),
     reviewedAt:Date.now(),
     collisionCount:scan.collisions.reduce((n,c)=>n+c.appointments.length,0),
     collisionGroups:scan.collisions,exactDuplicates:scan.exactDuplicates,
     blockedIdentities:blocked,blockedCount:blocked.length,
     scannedOutlook:events.length,scannedGoogle:g.eventCount,
     newCount:plan.counts.add,updateCount:plan.counts.updateCandidate,
     newProposed:plan.actions.add.map(a=>{
       const e=eligible.find(x=>x.uid===a.uid);
       return {uid:e.uid,summary:e.summary,start:e.start,end:e.end};
     }),
     unchanged:plan.counts.unchanged,
     googleEditsPreserved:plan.counts.conflict,
     deletedInGooglePreserved:plan.actions.verifyMissing
       .filter(x=>s.history.entries[x.uid]?.state==='active').length,
     alreadyExcluded:plan.counts.excluded,
     historyOutsideWindow:Object.keys(s.history.entries)
       .filter(uid=>!current.has(uid)).length};
 }
 async function run({review,approved,maxWrites=25,onProgress}){
   if(approved!==true||!review?.headId||!review?.sourceDigest||
      !Number.isSafeInteger(maxWrites)||maxWrites<1||maxWrites>25)
      throw Error('Explicit reviewed sync approval required');
   if(running)throw Error('Synchronization already running');
   running=true;
   let added=0,updated=0;
   try{
     if(!Number.isFinite(review.reviewedAt)||
        review.reviewedAt>Date.now()||
        Date.now()-review.reviewedAt>REVIEW_TTL_MS)
       throw Error('Outlook review expired; run Review changes again');
     if(!Array.isArray(review.sourceSnapshot))
       throw Error('Reviewed Outlook snapshot missing; review again');
     // Revalidate every record and its complete canonical digest. The actual
     // scanned Outlook rows never leave this popup's memory.
     const scan=partitionSource(review.sourceSnapshot);
     const events=scan.events;
     if(scan.sourceDigest!==review.sourceDigest)
       throw Error('Reviewed Outlook snapshot changed; review again');
     const initial=await history();
     if(initial.head.fileId!==review.headId)
       throw Error('History changed since review');
     // Group safe NEW appointments only. Reviewed exact identities must be
     // unchanged, and the bulk engine independently verifies the fresh
     // Google snapshot/history before its first durable pending intent.
     // If too many items are approved, retain the existing 25-write path.
     if(typeof groupCreate==='function'&&review.newCount>0&&
        review.newCount<=maxWrites&&review.newCount<=20){
       let g,s,classified;
       try{
         g=await destination();s=await history();
         classified=classify(events,g,s);
         const expected=review.newProposed;
         const now=classified.plan.actions.add.map(x=>{
           const e=classified.eligible.find(y=>y.uid===x.uid);
           return {uid:e.uid,summary:e.summary,start:e.start,end:e.end};
         });
         const exact=list=>JSON.stringify(list.slice()
           .sort((a,b)=>a.uid.localeCompare(b.uid)));
         if(!Array.isArray(expected)||exact(expected)!==exact(now))
           throw Error('New appointment list changed since review');
         if(now.length){
           const result=await groupCreate({
             events:classified.eligible,approvedNew:now,
             onProgress:p=>{
               added=p.created;
               if(onProgress)onProgress({added,updated,last:'group verified',
                 kind:'add'});
             }
           });
           if(result?.state!=='complete'||
              result.created!==now.length)
             return {state:'halted',added:result?.created||added,updated,
               reason:result?.reason||result?.state||
                 'Grouped creation not fully verified; inspect pending history'};
           added=result.created;
         }
       }catch(e){
         return {state:'halted',added,updated,
           reason:'Grouped creation stopped: '+(e.message||String(e))};
       }
     }
     for(let i=added;i<maxWrites;i++){
       let g,s,plan;
       try{
         g=await destination();s=await history();
         const classified=classify(events,g,s);
         plan=classified.plan;
       }catch(e){
         return {state:'halted',added,updated,reason:e.message||String(e)};
       }
       const action=plan.actions.add.length?
         {kind:'add',uid:plan.actions.add[0].uid}:
         plan.actions.updateCandidate.length?
         {kind:'update',uid:plan.actions.updateCandidate[0].uid}:null;
       if(!action)
         return {state:'complete',added,updated,
           skippedGoogleEdits:plan.counts.conflict,
           preservedGoogleDeletions:plan.counts.verifyMissing};
       const classified=classify(events,g,s);
       const eligible=classified.eligible;
       const event=eligible.find(e=>e.uid===action.uid);
       if(!event)return {state:'halted',added,updated,reason:'Source UID missing'};
       let result;
       try{
         const permit=auth(eligible,g);
         result=action.kind==='add'?
           await createTransaction(permit).create(event,eligible,g.backup.events,
             {completeOutlook:true,completeGoogle:true}):
           await updateTransaction(permit).update(event,eligible,g.backup.events,
             {completeOutlook:true,completeGoogle:true});
       }catch(e){
         return {state:'halted',added,updated,
           reason:'Transaction stopped: '+(e.message||String(e))};
       }
       const success=action.kind==='add'?'created-and-mapped':'updated-and-mapped';
       if(result?.state!==success||!result.headId)
         return {state:'halted',added,updated,
           reason:result?.reason||result?.state||'Unconfirmed write'};
       if(action.kind==='add')added++;else updated++;
       if(onProgress)onProgress({added,updated,last:event.summary,
         kind:action.kind});
     }
     try{
       const g=await destination(),s=await history();
       const {plan:p}=classify(events,g,s);
       const remaining=p.actions.add.length+p.actions.updateCandidate.length;
       return remaining?{state:'limit-reached',added,updated,remaining}:
         {state:'complete',added,updated,
          skippedGoogleEdits:p.counts.conflict,
          preservedGoogleDeletions:p.counts.verifyMissing};
     }catch(e){
       return {state:'halted',added,updated,
         reason:'Final reconciliation: '+(e.message||String(e))};
     }
   }finally{running=false;}
 }
 return {inspect,run};
}
const api={makeSync,canonical,normalizeSource,partitionSource};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeRoutineSync=api;
})(typeof window!=='undefined'?window:globalThis);
