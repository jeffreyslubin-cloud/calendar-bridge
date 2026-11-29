const assert=require('assert');
const {webcrypto}=require('crypto');
const Batch=require('../sync-initial-batch.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const Tx=require('../sync-transaction-sandbox.js');
const Safety=require('../sync-create-safety.js');
const Intent=require('../sync-create-intent.js');
const Recovery=require('../sync-create-recovery.js');
const events=[
 {uid:'already',summary:'6am administrative call',location:'',
  start:'2026-11-21T11:00:00.000Z',end:'2026-11-22T11:00:00.000Z'},
 {uid:'day',summary:'Conference',location:'',
  start:'2026-12-08',end:'2026-12-10'},
 {uid:'later',summary:'Emergency shift',location:'Hospital',
  start:'2026-12-12T21:00:00.000Z',end:'2026-12-13T05:00:00.000Z'},
 {uid:'last',summary:'Teaching',location:'',
  start:'2026-12-14T12:00:00.000Z',end:'2026-12-14T20:00:00.000Z'}];
const copy=x=>JSON.parse(JSON.stringify(x));
const baseline=e=>({summary:e.summary,location:e.location,start:e.start,end:e.end});
function asGoogle(e,id) {
 const field=x=>x.includes('T')?{dateTime:x}:{date:x};
 return {id,summary:e.summary,location:e.location,
    start:field(e.start),end:field(e.end),
    extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:e.uid}}};
}
function rig(mode='normal'){
 let serial=2,posts=0,reads=0;
 const initial=asGoogle(events[0],'existing-id');
 let google=[initial];
 let history={version:1,accountId:'account',calendarId:'work',
   writerDeviceId:'device-X',entries:{
     already:{state:'active',googleId:'existing-id',lastSynced:baseline(events[0])}
   }};
 let head='head-2';
 let changes=0;
 const store={
   async read(){reads++;return {state:'loaded',head:{fileId:head},history:copy(history)};},
   async append(expected,next){
     assert.strictEqual(expected,head);
     history=copy(next);
     head='head-'+(++serial);
     return mode==='verified'?{fileId:head,verifiedState:{
       state:'loaded',head:{fileId:head},history:copy(history)
     }}:{fileId:head};
   }
 };
 const saved={calendar:{id:'work',summary:'Work',accessRole:'owner'},events:[]};
 const backupVerifier={verifySelection:async b=>({
    eventCount:b.events.length,activeEventCount:b.events.length,calendarName:b.calendar.summary,checksum:'a'.repeat(64)})};
 const captureGoogle=async()=>({
    calendar:{id:'work',summary:'Work',accessRole:'owner'},
    backup:{events:copy(google)},eventCount:google.length});
 const outlookPreview=async()=>({success:true,delivery:'preview',
    ics:'fixture',eventCount:events.length,skippedCount:0});
 const reader={async getById(id){const match=google.find(g=>g.id===id);
   return match?{state:'found',event:copy(match)}:
      {state:'not-found-unconfirmed',status:404};}};
 const writer={async insertOnce(payload){
   posts++;
   if(mode==='uncertain'&&posts===2)
      return {state:'unknown-outcome',reason:'network-error'};
   google.push(copy(payload));
   return {state:'insert-reported-success',id:payload.id};
 }};
 const factory=authorization=>Tx.makeTransaction({
   store,planner:Planner,journal:Journal,safety:Safety,recovery:Recovery,
   intent:Intent,reader,writer,accountId:'account',calendarId:'work',
   subtle:webcrypto.subtle,writeGate:Gate,authorization,deviceId:'device-X',
   runExclusive:async(a,c,fn)=>fn()
 });
 const batch=Batch.makeBatch({accountId:'account',calendarId:'work',
   deviceId:'device-X',planner:Planner,journal:Journal,store,
   backupVerifier,backupTool:{},writeGate:Gate,outlookPreview,
   parseICS:()=>copy(events),captureGoogle,transactionFactory:factory});
 return {batch,saved,get posts(){return posts},get reads(){return reads},
   get google(){return google},
   get history(){return history},modifyGoogle(fn){google=fn(google)},
   modifyHistory(fn){history=fn(history);head='outside-change'},
   counts:()=>({head,serial})};
}
(async()=>{
 const h=rig();
 const review=await h.batch.inspect(h.saved);
 assert.strictEqual(review.imported,1);
 assert.strictEqual(review.remaining,3);
 assert.strictEqual(review.allDay,1);
 const progress=[];
 const done=await h.batch.run({savedBackup:h.saved,approved:true,
   review,onProgress:p=>progress.push(p),maxCreates:10});
 assert.strictEqual(done.state,'complete');
 assert.strictEqual(done.created,3);
 assert.strictEqual(h.posts,3);
 assert.strictEqual(h.google.length,4);
 assert.strictEqual(progress.length,3);
 assert.strictEqual(h.history.entries.already.googleId,'existing-id');
 assert.strictEqual(h.history.entries.day.lastSynced.end,'2026-12-10');
 const firstRunReads=h.reads;
 const again=await h.batch.inspect(h.saved);
 assert.strictEqual(again.remaining,0);
 assert.strictEqual((await h.batch.run({savedBackup:h.saved,approved:true,
    review:again})).state,'complete');
 assert.strictEqual(h.posts,3);
 console.log('✓ one existing event preserved, 3 new imported including multi-day; no repeat imports');
 const verified=rig('verified');
 const verifiedReview=await verified.batch.inspect(verified.saved);
 const verifiedResult=await verified.batch.run({savedBackup:verified.saved,
   approved:true,review:verifiedReview,maxCreates:10});
 assert.strictEqual(verifiedResult.state,'complete');
 assert.strictEqual(verified.posts,3);
 assert.strictEqual(firstRunReads-verified.reads,6,
   'two redundant post-append reads must be skipped per created event');
 assert.deepStrictEqual(verified.history,h.history);
 console.log('✓ verified Drive receipt saves two redundant history reads per import');

 const partial=rig();
 const first=await partial.batch.inspect(partial.saved);
 const limit=await partial.batch.run({savedBackup:partial.saved,approved:true,
   review:first,maxCreates:1});
 assert.strictEqual(limit.state,'limit-reached');
 const next=await partial.batch.inspect(partial.saved);
 assert.strictEqual(next.imported,2);
 assert.strictEqual(next.remaining,2);
 assert.strictEqual((await partial.batch.run({savedBackup:partial.saved,
   approved:true,review:next,maxCreates:5})).state,'complete');
 assert.strictEqual(partial.posts,3);
 console.log('✓ resume from fresh history after bounded partial batch');
 const uncertain=rig('uncertain'),ur=await uncertain.batch.inspect(uncertain.saved);
 const stopped=await uncertain.batch.run({savedBackup:uncertain.saved,
   approved:true,review:ur,maxCreates:5});
 assert.strictEqual(stopped.state,'halted');
 assert.strictEqual(stopped.created,1);
 assert.strictEqual(uncertain.posts,2);
 assert.strictEqual(uncertain.history.entries.later.state,'pending');
 await assert.rejects(uncertain.batch.inspect(uncertain.saved),/verifyMissing/);
 console.log('✓ ambiguous POST stops all following events and remains pending');
 const outsider=rig(),or=await outsider.batch.inspect(outsider.saved);
 outsider.modifyGoogle(gs=>[...gs,asGoogle(events[1],'unexpected')]);
 const blocked=await outsider.batch.run({savedBackup:outsider.saved,approved:true,
   review:or,maxCreates:3});
 assert.strictEqual(blocked.state,'halted');
 assert.strictEqual(outsider.posts,0);
 const changed=rig(),cr=await changed.batch.inspect(changed.saved);
 changed.modifyHistory(h=>({...h,entries:{...h.entries,
    already:{...h.entries.already,lastSynced:{...h.entries.already.lastSynced,
      summary:'edited'}}}}));
 await assert.rejects(changed.batch.run({savedBackup:changed.saved,approved:true,
   review:cr,maxCreates:3}),/History changed/);
 assert.strictEqual(changed.posts,0);
 const rejected=rig();
 await assert.rejects(rejected.batch.run({savedBackup:rejected.saved,
   approved:false,review:await rejected.batch.inspect(rejected.saved)}),/approval/);
 assert.strictEqual(rejected.posts,0);
 console.log('✓ unexpected Google event, changed history or missing approval aborts before POST');
 console.log('All batch import integration tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
