'use strict';
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const fs=require('node:fs');
const Lock=require('../sync-bulk-lock.js');
const Recovery=require('../sync-bulk-recovery.js');
const Stage=require('../sync-bulk-intent.js');
const Commit=require('../sync-bulk-commit.js');
const BulkPlan=require('../sync-bulk-planner.js');
const Safety=require('../sync-create-safety.js');
const Journal=require('../history-journal.js');
const Planner=require('../sync-planner.js');
const accountId='user@example.com',calendarId=accountId,deviceId='device1';
const copy=x=>JSON.parse(JSON.stringify(x));
const event=i=>({uid:'shift-'+i,summary:'ER '+i,location:'Hershey',
 start:'2027-03-01T12:00:00.000Z',end:'2027-03-01T20:00:00.000Z'});
async function fixture(){
 let history={version:1,accountId,calendarId,writerDeviceId:deviceId,entries:{}};
 let head='h0',appendCalls=0,getCalls=0,postCalls=0,lockCalls=0;
 const calendar=new Map();
 const lock=Lock.makeScope({accountId,calendarId,runExclusive:async(a,c,fn)=>{
  lockCalls++;assert.equal(a,accountId);assert.equal(c,calendarId);
  return fn();
 }});
 const store={
  async read(){return {state:'loaded',head:{fileId:head},history:copy(history)};},
  async append(expected,next){
   assert.equal(expected,head);appendCalls++;
   history=copy(next);head='h'+appendCalls;
   return {fileId:head,verifiedState:{
     state:'loaded',head:{fileId:head},history:copy(history)}};
  }
 };
 const reader={async getById(id){getCalls++;
  return calendar.has(id)?{state:'found',event:copy(calendar.get(id))}:
     {state:'not-found-unconfirmed',status:404};
 }};
 const stager=Stage.makeStager({accountId,calendarId,deviceId,store,
  journal:Journal,planner:Planner,subtle:webcrypto.subtle,runExclusive:lock.within});
 const committer=Commit.makeCommitter({accountId,calendarId,deviceId,store,
  journal:Journal,planner:Planner,reader,subtle:webcrypto.subtle,runExclusive:lock.within});
 const google=async()=>({complete:true,calendarId,accessRole:'owner',
  events:copy([...calendar.values()])});
 const recovery=Recovery.makeRecovery({accountId,calendarId,deviceId,store,
  journal:Journal,reader,committer,readGoogle:google,
  subtle:webcrypto.subtle,runExclusive:lock.run});
 const source=Array.from({length:3},(_,i)=>event(i));
 const plan=BulkPlan.prepare({outlook:source,googleEvents:[],history,calendarId,
  completeOutlook:true,completeGoogle:true});
 const staged=await lock.run(()=>stager.stage({plan,expectedHeadId:'h0'}));
 for(const e of source){
  const id=await Safety.eventId(accountId,calendarId,e.uid,webcrypto.subtle);
  assert.equal(id,history.entries[e.uid].googleId);
 }
 const insert=i=>{
  postCalls++;
  const e=source[i],id=history.entries[e.uid].googleId;
  calendar.set(id,{id,summary:e.summary,location:e.location,
   start:{dateTime:e.start},end:{dateTime:e.end},
   extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:e.uid}}});
 };
 return {recovery,lock,staged,source,insert,calendar,
  get history(){return history;},get head(){return head;},
  get appendCalls(){return appendCalls;},get getCalls(){return getCalls;},
  get postCalls(){return postCalls;},get lockCalls(){return lockCalls;},
  mutate(fn){history=fn(copy(history));head='outside';}};
}
(async()=>{
 const f=await fixture();
 assert.equal(f.appendCalls,1);
 const original=await f.recovery.inspect();
 assert.equal(original.count,3);
 assert.equal(original.headId,f.staged.headId);
 const none=await f.recovery.recover({review:original,approved:true});
 assert.equal(none.state,'pending-review');
 assert.equal(none.verified,0);
 assert.equal(none.unresolved.length,3);
 assert.equal(f.appendCalls,1);
 assert.equal(f.postCalls,0);
 assert.equal(f.getCalls,3);
 f.insert(0);f.insert(1);
 const partially=await f.recovery.recover({review:original,approved:true});
 assert.equal(partially.state,'pending-review');
 assert.equal(partially.verified,2);
 assert.equal(partially.unresolved.length,1);
 assert.equal(f.appendCalls,2);
 assert.equal(f.history.entries['shift-0'].state,'active');
 assert.equal(f.history.entries['shift-1'].state,'active');
 assert.equal(f.history.entries['shift-2'].state,'pending');
 assert.equal(f.postCalls,2,'recovery does not perform Calendar writes');
 const stale=original;
 await assert.rejects(f.recovery.recover({review:stale,approved:true}),/changed/);
 const fresh=await f.recovery.inspect();
 assert.equal(fresh.count,1);
 f.insert(2);
 const recovered=await f.recovery.recover({review:fresh,approved:true});
 assert.equal(recovered.state,'recovered');
 assert.equal(recovered.verified,1);
 assert.equal(f.appendCalls,3);
 assert.equal(Object.values(f.history.entries).filter(e=>e.state==='active').length,3);
 assert.equal((await f.recovery.inspect()).count,0);
 assert.equal(f.postCalls,3);
 console.log('✓ GET-only recovery safely reconciles 3 interrupted appointments across 2 Drive commits');
 {
  const x=await fixture();
  x.insert(0);const review=await x.recovery.inspect();
  x.calendar.get(x.history.entries['shift-0'].googleId).summary='Manual edit';
  const r=await x.recovery.recover({review,approved:true});
  assert.equal(r.verified,0);
  assert.equal(r.unresolved.length,3);
  assert.equal(x.appendCalls,1);
  assert.equal(x.history.entries['shift-0'].state,'pending');
 }
 {
  const x=await fixture(),review=await x.recovery.inspect();
  await assert.rejects(x.recovery.recover({review,approved:false}),/Explicit/);
  x.mutate(h=>h);
  await assert.rejects(x.recovery.recover({review,approved:true}),/changed/);
  assert.equal(x.appendCalls,1);
 }
 {
  const scope=Lock.makeScope({accountId,calendarId,
    runExclusive:async(a,c,fn)=>fn()});
  await assert.rejects(scope.within(accountId,calendarId,async()=>{}),/active run-wide/);
  let release;const gate=new Promise(resolve=>release=resolve);
  let entered;const started=new Promise(resolve=>entered=resolve);
  const ongoing=scope.run(async()=>{entered();await gate;return 'released';});
  await started;
  await assert.rejects(scope.run(async()=>{}),/Overlapping/);
  await assert.rejects(scope.within('other',calendarId,async()=>{}),/active run-wide/);
  release();assert.equal(await ongoing,'released');
  assert.equal(await scope.run(async()=>42),42);
  await assert.rejects(scope.run(async()=>{throw Error('failed');}),/failed/);
  assert.equal(await scope.run(async()=>43),43,'lock released after failure');
 }
 const engine=fs.readFileSync('sync-bulk-engine.js','utf8');
 assert.match(engine,/return await runExclusive\(async\(\)=>/);
 const source=fs.readFileSync('sync-bulk-recovery.js','utf8');
 assert.doesNotMatch(source,/insertOnce|insertGroup|method:\s*['"]POST|method:\s*['"]DELETE|\bfetch\s*\(/);
 assert.match(fs.readFileSync('popup.html','utf8'),/sync-bulk-recovery\.js/);
 assert.match(fs.readFileSync('popup.html','utf8'),/bulkRecoveryApprove/);
 console.log('✓ run-wide exclusion, stale approval, manual edits, GET-only recovery and legacy UI isolation passed');
})().catch(e=>{console.error(e);process.exitCode=1});
