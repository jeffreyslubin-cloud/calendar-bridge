// Deterministic bulk-import benchmark: mocked services, NO network.
// These are modeled API service times, not a measurement of Google/Drive.
// Run: node test/sync-bulk-benchmark.test.js
'use strict';
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const Engine=require('../sync-bulk-engine.js');
const Intent=require('../sync-bulk-intent.js');
const Commit=require('../sync-bulk-commit.js');
const Lock=require('../sync-bulk-lock.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const accountId='benchmark@example.com',calendarId=accountId,deviceId='bench-device';
const clone=x=>JSON.parse(JSON.stringify(x));
function event(i){
 const day=new Date(Date.UTC(2027,0,1+i,12));
 return {uid:'quarter-shift-'+i,summary:'ER shift '+i,location:'Hershey',
   start:day.toISOString(),end:new Date(day.getTime()+8*3600000).toISOString()};
}
const field=s=>({dateTime:s});
function scenario(n,{groupSize=10,latency={scan:150,driveRead:120,driveAppend:300,
                                      googleGet:130,batchPost:320}}={}){
 const source=Array.from({length:n},(_,i)=>event(i));
 const events=new Map();
 let history={version:1,accountId,calendarId,writerDeviceId:deviceId,entries:{}};
 let head='h0',next=0,virtualMs=0;
 const calls={outlook:0,googleScan:0,historyRead:0,historyAppend:0,
   googleGet:0,batchPost:0,calendarWrites:0,lock:0};
 const spend=(key,cost)=>{calls[key]++;virtualMs+=cost||0;};
 const lock=Lock.makeScope({accountId,calendarId,runExclusive:async(a,c,fn)=>{
   assert.equal(a,accountId);assert.equal(c,calendarId);
   spend('lock',0);return fn();
 }});
 const store={
  async read(){spend('historyRead',latency.driveRead);
   return {state:'loaded',head:{fileId:head},history:clone(history)};},
  async append(expected,updated){
   assert.equal(expected,head);
   spend('historyAppend',latency.driveAppend);
   history=clone(updated);head='h'+(++next);
   return {fileId:head,verifiedState:{
      state:'loaded',head:{fileId:head},history:clone(history)}};
  }
 };
 const reader={async getById(id){
  spend('googleGet',latency.googleGet);
  return events.has(id)?{state:'found',event:clone(events.get(id))}:
   {state:'not-found-unconfirmed',status:404};
 }};
 const stager=Intent.makeStager({accountId,calendarId,deviceId,store,
   journal:Journal,planner:Planner,subtle:webcrypto.subtle,
   runExclusive:lock.within});
 const committer=Commit.makeCommitter({accountId,calendarId,deviceId,store,
   journal:Journal,planner:Planner,reader,subtle:webcrypto.subtle,
   runExclusive:lock.within});
 const writer={async insertGroup({pending,events:payloads,verifiedHeadId}){
   assert.equal(verifiedHeadId,head);
   assert.ok(pending.length>=1&&pending.length<=10);
   spend('batchPost',latency.batchPost);
   const results=pending.map((p,i)=>{
     const item=payloads[i];
     assert.equal(item.id,p.googleId);
     calls.calendarWrites++;
     assert.ok(!events.has(item.id),'duplicate POST attempt');
     events.set(item.id,clone(item));
     return {uid:p.uid,googleId:p.googleId,state:'insert-reported-success'};
   });
   return {state:'reported-success',results};
 }};
 const engine=Engine.makeEngine({accountId,calendarId,deviceId,store,journal:Journal,
   reader,stager,committer,writer,subtle:webcrypto.subtle,runExclusive:lock.run,
   readOutlook:async()=>{spend('outlook',0);return {complete:true,events:clone(source)};},
   readGoogle:async()=>{spend('googleScan',latency.scan);
     return {complete:true,calendarId,accessRole:'owner',
       events:clone([...events.values()])};}});
 return {engine,source,events,calls,get virtualMs(){return virtualMs},
   get history(){return history},groupSize};
}
function legacyCost(n,latency){
 // Historical architecture: two Drive history APPENDS per item, one
 // calendar POST per item. This estimate deliberately excludes all
 // extra reads and scans, so it is an optimistic LOWER BOUND.
 return n*(2*latency.driveAppend+latency.batchPost);
}
(async()=>{
 const scenarios=[
  {name:'quarterly-170',n:170,groupSize:10},
  {name:'quarterly-170-small-groups',n:170,groupSize:5},
  {name:'quarterly-170-high-latency',n:170,groupSize:10,
    latency:{scan:550,driveRead:350,driveAppend:900,googleGet:400,batchPost:950}},
  {name:'new-quarter-90',n:90,groupSize:10},
  {name:'small-batch-3',n:3,groupSize:10}
 ];
 for(const s of scenarios){
  const b=scenario(s.n,s);
  let review=await b.engine.inspect();
  assert.equal(review.newCount,s.n);
  let imported=0,completedGroups=0,approvals=0,result;
  do{
   approvals++;
   result=await b.engine.run({review,approved:true,groupSize:s.groupSize});
   assert.ok(['complete','limit-reached'].includes(result.state),s.name);
   imported+=result.created;completedGroups+=result.groups;
   if(result.state==='limit-reached'){
     review=await b.engine.inspect();
     assert.equal(review.newCount,s.n-imported,s.name);
   }
  }while(result.state==='limit-reached');
  assert.equal(imported,s.n,s.name);
  const expectedGroups=Math.ceil(s.n/s.groupSize);
  assert.equal(completedGroups,expectedGroups,s.name);
  assert.equal(b.calls.batchPost,expectedGroups,s.name);
  assert.equal(b.calls.historyAppend,expectedGroups*2,s.name);
  assert.equal(b.calls.calendarWrites,s.n,s.name);
  assert.equal(b.events.size,s.n,s.name);
  assert.equal(b.calls.outlook,2*approvals,s.name);
  assert.equal(b.calls.googleGet,s.n*3,s.name);
  assert.equal(Object.values(b.history.entries).filter(e=>e.state==='active').length,
    s.n,s.name);
  const checked=await b.engine.inspect();
  assert.equal(checked.newCount,0,s.name);
  const noOp=await b.engine.run({review:checked,approved:true,groupSize:s.groupSize});
  assert.equal(noOp.created,0,s.name);
  assert.equal(b.calls.calendarWrites,s.n,s.name);
  const lower=legacyCost(s.n,s.latency||{driveAppend:300,batchPost:320});
  console.log(JSON.stringify({scenario:s.name,appointments:s.n,
    groupSize:s.groupSize,groupPosts:expectedGroups,
    driveCommits:b.calls.historyAppend,googleGets:s.n*3,
    modeledBulkSeconds:+(b.virtualMs/1000).toFixed(2),
    optimisticLegacyWriteSeconds:+(lower/1000).toFixed(2),
    noDuplicates:true}));
 }
 // Models cannot establish wall-clock service-level performance; lock,
 // large-calendar scans and quota throttling must be checked live later.
 console.log('PASS: deterministic bulk benchmark, count invariants, repeat import and high-latency model');
})().catch(e=>{console.error(e);process.exitCode=1;});
