// Simulated full-size import using the real batch planner and transaction code.
// All Outlook, Calendar and Drive responses are in memory. NO network/account access.
// Run with: node test/sync-batch-169-benchmark.test.js
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const Batch=require('../sync-initial-batch.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const Tx=require('../sync-transaction-sandbox.js');
const Safety=require('../sync-create-safety.js');
const Intent=require('../sync-create-intent.js');
const Recovery=require('../sync-create-recovery.js');

const clone=x=>JSON.parse(JSON.stringify(x));
const events=Array.from({length:169},(_,i)=>{
  const start=new Date(Date.UTC(2026,11,1+i,12)).toISOString();
  const end=new Date(Date.UTC(2026,11,1+i,13)).toISOString();
  return {uid:'benchmark-'+String(i).padStart(3,'0'),
    summary:'Synthetic appointment '+i,location:'',start,end};
});
const counts={driveReads:0,driveAppends:0,googleScans:0,
  backupVerifications:0,googleInserts:0,googleGetById:0,sourceExports:0};
let google=[];
let history={version:1,accountId:'bench-account',calendarId:'bench-work',
  writerDeviceId:'bench-device',entries:{}};
let sequence=0,head='head-0';
const store={
  async read(){
    counts.driveReads++;
    return {state:'loaded',head:{fileId:head},history:clone(history)};
  },
  async append(expected,next){
    assert.equal(expected,head,'history head must match');
    counts.driveAppends++;
    history=clone(next);
    head='head-'+(++sequence);
    // Same verified-result reuse as current Drive adapter.
    return {fileId:head,verifiedState:{
      state:'loaded',head:{fileId:head},history:clone(history)}};
  }
};
const saved={calendar:{id:'bench-work',summary:'Work',accessRole:'owner'},events:[]};
const backupVerifier={
  async verifySelection(b){
    counts.backupVerifications++;
    return {eventCount:b.events.length,activeEventCount:b.events.length,calendarName:b.calendar.summary,
      checksum:'a'.repeat(64)};
  }
};
const captureGoogle=async()=>{
  counts.googleScans++;
  return {calendar:{id:'bench-work',summary:'Work',accessRole:'owner'},
    backup:{events:clone(google)},eventCount:google.length};
};
const reader={
  async getById(id){
    counts.googleGetById++;
    const found=google.find(e=>e.id===id);
    return found?{state:'found',event:clone(found)}:
      {state:'not-found-unconfirmed',status:404};
  }
};
const writer={
  async insertOnce(event){
    counts.googleInserts++;
    assert.ok(!google.some(g=>g.id===event.id),'duplicate insert');
    google.push(clone(event));
    return {state:'insert-reported-success',id:event.id};
  }
};
const factory=authorization=>Tx.makeTransaction({
  store,planner:Planner,journal:Journal,safety:Safety,
  recovery:Recovery,intent:Intent,reader,writer,
  accountId:'bench-account',calendarId:'bench-work',subtle:webcrypto.subtle,
  writeGate:Gate,authorization,deviceId:'bench-device',
  runExclusive:async(a,c,fn)=>fn()
});
const batch=Batch.makeBatch({
  accountId:'bench-account',calendarId:'bench-work',deviceId:'bench-device',
  planner:Planner,journal:Journal,store,backupVerifier,
  backupTool:{},writeGate:Gate,
  outlookPreview:async()=>{
    counts.sourceExports++;
    return {success:true,delivery:'preview',ics:'synthetic',
      eventCount:events.length,skippedCount:0};
  },
  parseICS:()=>clone(events),captureGoogle,transactionFactory:factory
});
(async()=>{
  const start=performance.now();
  const review=await batch.inspect(saved);
  assert.equal(review.remaining,169);
  const result=await batch.run({savedBackup:saved,approved:true,
    review,maxCreates:170});
  const elapsed=performance.now()-start;
  assert.equal(result.state,'complete');
  assert.equal(result.created,169);
  assert.equal(google.length,169);
  assert.equal(Object.values(history.entries).filter(e=>e.state==='active').length,169);
  assert.equal(new Set(google.map(g=>g.id)).size,169);
  assert.equal(counts.googleInserts,169);
  assert.equal(counts.driveAppends,338);
  assert.equal(counts.googleGetById,338);
  // Per-event scans and journal reads are intentional independent barriers.
  assert.equal(counts.googleScans,171);
  assert.equal(counts.backupVerifications,171);
  assert.equal(counts.driveReads,341);
  assert.equal(counts.sourceExports,2);
  console.log('169-appointment simulated import passed (no external API calls).');
  console.log(JSON.stringify({mockExecutionMs:Math.round(elapsed),...counts},null,2));
  console.log('NOTE: mockExecutionMs excludes network latency; do not use as real import duration.');
})().catch(error=>{console.error(error);process.exitCode=1;});
