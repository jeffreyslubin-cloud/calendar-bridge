const assert=require('assert');
const Sync=require('../sync-routine-sync.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const base=[
 {uid:'same',summary:'Shift',location:'',start:'2026-12-01T12:00:00.000Z',
   end:'2026-12-01T20:00:00.000Z'},
 {uid:'update',summary:'Shift',location:'ER',
   start:'2026-12-02T12:00:00.000Z',end:'2026-12-02T20:00:00.000Z'},
 {uid:'manual',summary:'Teaching',location:'',
   start:'2026-12-03T12:00:00.000Z',end:'2026-12-03T20:00:00.000Z'},
 {uid:'deleted',summary:'Call',location:'',
   start:'2026-12-04T12:00:00.000Z',end:'2026-12-04T20:00:00.000Z'},
 {uid:'new',summary:'New conference',location:'',
   start:'2026-12-05',end:'2026-12-07'}
];
let source=base.map(e=>({...e}));
source[1]={...source[1],summary:'Shift revised',
 start:'2026-12-02T13:00:00.000Z',end:'2026-12-02T21:00:00.000Z'};
const baseline=e=>({summary:e.summary,location:e.location||'',
 start:e.start,end:e.end});
const googleEvent=(e,id)=>({id,summary:e.summary,location:e.location||'',
 start:e.start.includes('T')?{dateTime:e.start}:{date:e.start},
 end:e.end.includes('T')?{dateTime:e.end}:{date:e.end}});
const copy=x=>JSON.parse(JSON.stringify(x));
function rig(){
 let version=1,adds=0,updates=0,history={
  version:1,accountId:'acct',calendarId:'work',writerDeviceId:'device-X',
  entries:Object.fromEntries(base.slice(0,4).map(e=>[e.uid,{
    state:'active',googleId:'id-'+e.uid,lastSynced:baseline(e)}]))
 };
 let google=[googleEvent(base[0],'id-same'),
   googleEvent(base[1],'id-update'),
   {...googleEvent(base[2],'id-manual'),summary:'Google corrected title'}];
 const store={read:async()=>({state:'loaded',head:{fileId:'h-'+version},
    history:copy(history)})};
 const factory=auth=>({async create(e){
   Gate.assertAuthorized(auth,'acct','work');
   adds++;
   google.push(googleEvent(e,'id-'+e.uid));
   history.entries[e.uid]={state:'active',googleId:'id-'+e.uid,
     lastSynced:baseline(e)};version++;
   return {state:'created-and-mapped',headId:'h-'+version};
 }});
 const updateFactory=auth=>({async update(e){
   Gate.assertAuthorized(auth,'acct','work');
   updates++;
   google=google.map(g=>g.id==='id-'+e.uid?
      googleEvent(e,g.id):g);
   history.entries[e.uid]={state:'active',googleId:'id-'+e.uid,
     lastSynced:baseline(e)};version++;
   return {state:'updated-and-mapped',headId:'h-'+version};
 }});
 const make=extra=>Sync.makeSync({
   accountId:'acct',calendarId:'work',deviceId:'device-X',
   outlookPreview:async()=>({success:true,delivery:'preview',
     skippedCount:0,eventCount:source.length,ics:'fixture'}),
   parseICS:()=>copy(source),
   captureGoogle:async()=>({calendar:{id:'work',summary:'Work',
      accessRole:'owner'},eventCount:google.length,sha256:'f'.repeat(64),
      backup:{calendar:{id:'work'},events:copy(google),
        checksum:{value:'f'.repeat(64)}}}),
   store,journal:Journal,planner:Planner,backupTool:{verify:async()=>true},
   writeGate:Gate,createTransaction:factory,updateTransaction:updateFactory,
   ...extra
 });
 return {make,get adds(){return adds},get updates(){return updates},
   get history(){return history},get google(){return google},
   commitGroup(e){adds++;google.push(googleEvent(e,'id-'+e.uid));
     history.entries[e.uid]={state:'active',googleId:'id-'+e.uid,
       lastSynced:baseline(e)};version++;},
   changeHistory(){version++;},markPending(){
      history.entries.deleted.state='pending';
      history.entries.deleted.requested=baseline(base[3]);
   }};
}
// Duplicate Outlook DOM records must not block a valid sync.
{
 const duplicate=[base[0],{...base[0]},base[1]];
 const normalized=Sync.normalizeSource(duplicate);
 assert.strictEqual(normalized.length,2);
 assert.strictEqual(normalized[0].uid,'same');
 assert.notStrictEqual(Sync.canonical(duplicate),Sync.canonical(normalized),
   'review fingerprint must also include duplicate raw records');
 const collision=[base[0],{...base[0],start:'2026-12-08T12:00:00.000Z',
   end:'2026-12-08T20:00:00.000Z'}];
 assert.throws(()=>Sync.normalizeSource(collision),e=>
   /same event ID to two DIFFERENT/.test(e.message)&&
   e.message.includes('2026-12-01')&&e.message.includes('2026-12-08'));
 const quarantined=Sync.partitionSource([...collision,base[1]]);
 assert.equal(quarantined.events.length,1);
 assert.equal(quarantined.events[0].uid,'update');
 assert.equal(quarantined.collisions.length,1);
 assert.equal(quarantined.collisions[0].appointments.length,2);
 assert.equal(Sync.partitionSource([base[0],{...base[0]}]).exactDuplicates,1);
 console.log('✓ exact repeats collapsed; distinct duplicate UIDs quarantined without losing unrelated events');
}
(async()=>{
 const h=rig(),sync=h.make(),review=await sync.inspect();
 assert.strictEqual(review.newCount,1);
 assert.strictEqual(review.updateCount,1);
 assert.strictEqual(review.googleEditsPreserved,1);
 assert.strictEqual(review.deletedInGooglePreserved,1);
 const progress=[];
 const done=await sync.run({review,approved:true,onProgress:p=>progress.push(p)});
 assert.strictEqual(done.state,'complete');
 assert.strictEqual(done.added,1);
 assert.strictEqual(done.updated,1);
 assert.strictEqual(done.skippedGoogleEdits,1);
 assert.strictEqual(done.preservedGoogleDeletions,1);
 assert.strictEqual(h.adds,1);
 assert.strictEqual(h.updates,1);
 assert.strictEqual(h.history.entries.manual.lastSynced.summary,'Teaching');
 assert.strictEqual(h.history.entries.deleted.state,'active');
 assert.strictEqual(h.google.find(g=>g.id==='id-manual').summary,
    'Google corrected title');
 assert.strictEqual(progress.length,2);
 const re=await sync.inspect();
 assert.strictEqual(re.newCount,0);
 assert.strictEqual(re.updateCount,0);
 const redo=await sync.run({review:re,approved:true});
 assert.strictEqual(redo.state,'complete');
 assert.strictEqual(redo.added,0);
 assert.strictEqual(redo.updated,0);
 console.log('✓ single run adds and updates while preserving Google edits and missing events');
 console.log('✓ repeat review and sync never recreate or rewrite unchanged entries');
 // An Outlook series UID collision must not block safe changes elsewhere.
 // Neither colliding occurrence may be updated, created or remapped.
 const collisionRig=rig();
 const duplicateOccurrence={...base[0],
   summary:'Another recurring occurrence',
   start:'2026-12-09T12:00:00.000Z',
   end:'2026-12-09T20:00:00.000Z'};
 const parseCollisions=()=>copy([...source,duplicateOccurrence]);
 const safeSync=collisionRig.make({parseICS:parseCollisions,
   outlookPreview:async()=>({success:true,delivery:'preview',
     skippedCount:0,eventCount:source.length+1,ics:'fixture'})});
 const safeReview=await safeSync.inspect();
 assert.equal(safeReview.collisionCount,2);
 assert.equal(safeReview.collisionGroups.length,1);
 assert.equal(safeReview.newCount,1);
 assert.equal(safeReview.updateCount,1);
 const safeResult=await safeSync.run({review:safeReview,approved:true});
 assert.equal(safeResult.state,'complete');
 assert.equal(safeResult.added,1);
 assert.equal(safeResult.updated,1);
 assert.equal(collisionRig.history.entries.same.lastSynced.summary,'Shift');
 assert.equal(collisionRig.adds,1);
 assert.equal(collisionRig.updates,1);
 console.log('✓ colliding Outlook IDs quarantined while unrelated new/rescheduled events sync');
 // A uniquely matching but unmapped Google item requires adoption, not
 // insertion. It must not prevent an unrelated reviewed Outlook update.
 const adoptionRig=rig();
 const adoptionSync=adoptionRig.make({captureGoogle:async()=>{
   const current=[...adoptionRig.google,googleEvent(base[4],'manually-imported-new')];
   return {calendar:{id:'work',summary:'Work',accessRole:'owner'},
     eventCount:current.length,sha256:'f'.repeat(64),
     backup:{calendar:{id:'work'},events:copy(current),
       checksum:{value:'f'.repeat(64)}}};
 }});
 const adoptionReview=await adoptionSync.inspect();
 assert.equal(adoptionReview.blockedCount,1);
 assert.equal(adoptionReview.blockedIdentities[0].uid,'new');
 assert.equal(adoptionReview.blockedIdentities[0].type,'adoption-required');
 assert.equal(adoptionReview.newCount,0);
 assert.equal(adoptionReview.updateCount,1);
 // Use the same read-only Google fixture but allow the mock transaction to
 // update the existing mapped event (the fixture represents an external item).
 const adoptionDone=await adoptionSync.run({review:adoptionReview,approved:true});
 assert.equal(adoptionDone.state,'complete');
 assert.equal(adoptionDone.added,0);
 assert.equal(adoptionDone.updated,1);
 assert.equal(adoptionRig.adds,0);
 assert.equal(adoptionRig.history.entries.new,undefined);
 console.log('✓ unapproved Google adoption quarantined; unrelated verified reschedule updates');

 const ambiguousRig=rig();
 const twoMatches=[...ambiguousRig.google,
   googleEvent(base[4],'candidate-a'),googleEvent(base[4],'candidate-b')];
 const ambiguousSync=ambiguousRig.make({captureGoogle:async()=>({
   calendar:{id:'work',summary:'Work',accessRole:'owner'},
   eventCount:twoMatches.length,sha256:'f'.repeat(64),
   backup:{calendar:{id:'work'},events:copy(twoMatches),
     checksum:{value:'f'.repeat(64)}}})});
 const ambiguousReview=await ambiguousSync.inspect();
 assert.equal(ambiguousReview.blockedCount,1);
 assert.equal(ambiguousReview.blockedIdentities[0].type,'ambiguous');
 assert.equal(ambiguousReview.newCount,0);
 assert.equal(ambiguousReview.updateCount,1);
 assert.equal(ambiguousRig.adds,0);
 console.log('✓ multiple Google matches identified without creating duplicate events');
 // Routine sync groups reviewed additions and still updates existing events
 // through their original independent PATCH transaction.
 const groupedRig=rig();let groupCalls=0;
 const groupedSync=groupedRig.make({groupCreate:async({events,approvedNew,onProgress})=>{
   groupCalls++;
   assert.equal(approvedNew.length,1);
   assert.equal(approvedNew[0].uid,'new');
   assert.equal(events.filter(e=>e.uid==='new').length,1);
   // The production adapter does staged/verified grouped Google commits;
   // this test double simulates its confirmed history and Google state.
   const candidate=events.find(e=>e.uid==='new');
   groupedRig.commitGroup(candidate);
   onProgress?.({created:1});
   return {state:'complete',created:1};
 }});
 const groupedReview=await groupedSync.inspect();
 assert.equal(groupedReview.newProposed.length,1);
 const groupedResult=await groupedSync.run({review:groupedReview,approved:true});
 assert.equal(groupedResult.state,'complete');
 assert.equal(groupedResult.added,1);
 assert.equal(groupedResult.updated,1);
 assert.equal(groupCalls,1);
 assert.equal(groupedRig.adds,1);
 assert.equal(groupedRig.updates,1);
 const groupedRecheck=await groupedSync.inspect();
 assert.equal(groupedRecheck.newCount,0);
 assert.equal(groupedRecheck.updateCount,0);
 console.log('✓ routine sync routes reviewed new events to grouped commit, updates remain isolated');
 const failedGroup=rig(),failSync=failedGroup.make({
   groupCreate:async()=>({state:'halted',created:0,reason:'uncertain batch'})
 });
 const failReview=await failSync.inspect();
 const failResult=await failSync.run({review:failReview,approved:true});
 assert.equal(failResult.state,'halted');
 assert.match(failResult.reason,/uncertain batch/);
 assert.equal(failedGroup.adds,0);
 assert.equal(failedGroup.updates,0);
 console.log('✓ incomplete grouped verification stops before unrelated updates');
 // An unrelated Google recurrence must never block ordinary sync.
 const recurringRig=rig();
 const recurrence={id:'google-series',iCalUID:'series-uid',
   summary:'Weekly department meeting',
   start:{dateTime:'2026-12-10T13:00:00.000Z'},
   end:{dateTime:'2026-12-10T14:00:00.000Z'},
   recurrence:['RRULE:FREQ=WEEKLY'],status:'confirmed'};
 const recurringSync=recurringRig.make({captureGoogle:async()=>{
   const events=[...recurringRig.google,recurrence];
   return {calendar:{id:'work',summary:'Work',accessRole:'owner'},
     eventCount:events.length,sha256:'f'.repeat(64),
     backup:{calendar:{id:'work'},events:copy(events),
       checksum:{value:'f'.repeat(64)}}};
 }});
 const recurringReview=await recurringSync.inspect();
 assert.equal(recurringReview.newCount,1);
 assert.equal(recurringReview.updateCount,1);
 assert.equal(recurringReview.blockedCount,0);
 const recurringDone=await recurringSync.run({review:recurringReview,approved:true});
 assert.equal(recurringDone.state,'complete');
 assert.equal(recurringDone.added,1);
 assert.equal(recurringDone.updated,1);
 assert.equal(recurringRig.google.filter(e=>e.id==='google-series').length,0,
   'mock source recurrence fixture must remain external and untouched');
 console.log('✓ unrelated recurring Google series does not block safe add/update');

 const recurrenceMatched=rig();
 const recurrentSource={...base[4],uid:'series-uid',summary:'Weekly department meeting',
   start:'2026-12-10T13:00:00.000Z',end:'2026-12-10T14:00:00.000Z'};
 const sourceWithRecurrence=()=>copy([...source,recurrentSource]);
 const relatedSync=recurrenceMatched.make({
   outlookPreview:async()=>({success:true,delivery:'preview',
     skippedCount:0,eventCount:source.length+1,ics:'fixture'}),
   parseICS:sourceWithRecurrence,
   captureGoogle:async()=>{
     const events=[...recurrenceMatched.google,recurrence];
     return {calendar:{id:'work',summary:'Work',accessRole:'owner'},
       eventCount:events.length,sha256:'f'.repeat(64),
       backup:{calendar:{id:'work'},events:copy(events),
         checksum:{value:'f'.repeat(64)}}};
   }
 });
 const relatedReview=await relatedSync.inspect();
 assert.equal(relatedReview.blockedCount,1);
 assert.equal(relatedReview.blockedIdentities[0].type,'recurrence');
 assert.equal(relatedReview.blockedIdentities[0].uid,'series-uid');
 assert.equal(relatedReview.newCount,1);
 assert.equal(relatedReview.updateCount,1);
 const relatedDone=await relatedSync.run({review:relatedReview,approved:true});
 assert.equal(relatedDone.state,'complete');
 assert.equal(relatedDone.added,1);
 assert.equal(relatedDone.updated,1);
 assert.equal(recurrenceMatched.history.entries['series-uid'],undefined);
 console.log('✓ recurrence-related source excluded without mapping or creating it');

 // A completed review is the sole Outlook traversal. Approval must not
 // invoke the Outlook exporter a second time, even when identities collide.
 const singleScanRig=rig();let outlookCalls=0;
 const singleScan=singleScanRig.make({
   outlookPreview:async()=>{
     outlookCalls++;
     if(outlookCalls>1)throw Error('Unexpected second Outlook scan');
     return {success:true,delivery:'preview',skippedCount:0,
       eventCount:source.length+1,ics:'fixture'};
   },
   parseICS:()=>copy([...source,duplicateOccurrence])
 });
 const onceReview=await singleScan.inspect();
 assert.equal(outlookCalls,1);
 assert.equal(onceReview.collisionCount,2);
 assert.equal(onceReview.newCount,1);
 const onceDone=await singleScan.run({review:onceReview,approved:true});
 assert.equal(onceDone.state,'complete');
 assert.equal(onceDone.added,1);
 assert.equal(onceDone.updated,1);
 assert.equal(outlookCalls,1);
 console.log('✓ approval reuses complete reviewed Outlook snapshot; no second export');
 const expired=rig(),expiredReview=await expired.make().inspect();
 expiredReview.reviewedAt=Date.now()-6*60*1000;
 await assert.rejects(expired.make().run({review:expiredReview,approved:true}),
   /review expired/);
 const tampered=rig(),tamperedReview=await tampered.make().inspect();
 tamperedReview.sourceSnapshot[0].summary='Unreviewed change';
 await assert.rejects(tampered.make().run({review:tamperedReview,approved:true}),
   /snapshot changed/);
 const noSnapshot=rig(),missingReview=await noSnapshot.make().inspect();
 delete missingReview.sourceSnapshot;
 await assert.rejects(noSnapshot.make().run({review:missingReview,approved:true}),
   /snapshot missing/);
 console.log('✓ expired, absent and tampered snapshots cannot authorize a write');

 const stale=rig(),sr=await stale.make().inspect();
 stale.changeHistory();
 await assert.rejects(stale.make().run({review:sr,approved:true}),/History changed/);
 const pending=rig();pending.markPending();
 await assert.rejects(pending.make().inspect(),/Pending/);
 const unauth=rig(),ur=await unauth.make().inspect();
 await assert.rejects(unauth.make().run({review:ur,approved:false}),/approval/);
 console.log('✓ stale history, unfinished operations, and missing approval stop');
 console.log('All unified routine sync tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
