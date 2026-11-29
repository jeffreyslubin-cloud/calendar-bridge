'use strict';
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const fs=require('node:fs');
const Bulk=require('../sync-bulk-intent.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const BulkPlan=require('../sync-bulk-planner.js');
const accountId='user@example.com',calendarId='user@example.com',deviceId='browser-one';
const event=n=>({uid:'shift-'+n,summary:'ER shift '+n,location:'Hershey',
 start:'2027-02-01T12:00:00.000Z',end:'2027-02-01T20:00:00.000Z'});
const copy=x=>JSON.parse(JSON.stringify(x));
function rig(mode='verified',size=5){
 let history={version:1,accountId,calendarId,writerDeviceId:deviceId,entries:{}};
 let head='h0',appendCalls=0,readCalls=0;
 const events=Array.from({length:size},(_,n)=>event(n));
 const plan=BulkPlan.prepare({outlook:events,googleEvents:[],history,calendarId,
   completeOutlook:true,completeGoogle:true});
 const store={
  async read(){readCalls++;return {state:'loaded',head:{fileId:head},history:copy(history)};},
  async append(expected,next,a,c){
   appendCalls++;
   assert.equal(expected,head);
   assert.equal(a,accountId);assert.equal(c,calendarId);
   if(mode==='append-failed')throw Error('Drive unavailable');
   history=copy(next);head='h'+appendCalls;
   if(mode==='after-upload-failed')throw Error('Lost Drive response');
   if(mode==='tampered')history.entries[events[0].uid].requested.summary='Other title';
   const verifiedState={state:'loaded',head:{fileId:head},history:copy(history)};
   return mode==='fallback'?{fileId:head}:{fileId:head,verifiedState};
  }
 };
 const stager=Bulk.makeStager({accountId,calendarId,deviceId,store,journal:Journal,
   planner:Planner,subtle:webcrypto.subtle,
   runExclusive:async(a,c,fn)=>{assert.equal(a,accountId);assert.equal(c,calendarId);return fn();}});
 return {stager,events,plan,get history(){return history;},
   get head(){return head;},get appendCalls(){return appendCalls;},
   get readCalls(){return readCalls;},
   mutate(fn){history=fn(copy(history));head='outside';}};
}
(async()=>{
 const a=rig('verified',12);
 const result=await a.stager.stage({plan:a.plan,expectedHeadId:'h0'});
 assert.equal(result.state,'pending-durable');
 assert.equal(result.pending.length,10);
 assert.equal(a.appendCalls,1,'ten pending entries must use ONE append');
 assert.equal(a.readCalls,1,'use verified append receipt without redundant read');
 assert.equal(Object.keys(a.history.entries).length,10);
 assert.equal(a.events.length,12);
 assert.deepEqual(result.pending.map(x=>x.uid),a.events.slice(0,10).map(x=>x.uid));
 for(const item of result.pending){
   const entry=a.history.entries[item.uid];
   assert.equal(entry.state,'pending');
   assert.equal(entry.googleId,item.googleId);
   assert.ok(/^[0-9a-v]{54}$/.test(item.googleId));
 }
 assert.equal(a.plan.newEvents.length,12,'input plan unchanged');
 await assert.rejects(a.stager.stage({plan:a.plan,expectedHeadId:result.headId}),/pending operation/);
 assert.equal(a.appendCalls,1,'no second append while pending');
 const b=rig('fallback',3);
 const br=await b.stager.stage({plan:b.plan,expectedHeadId:'h0',maxItems:3});
 assert.equal(br.pending.length,3);
 assert.equal(b.appendCalls,1);assert.equal(b.readCalls,2);
 const wrong=rig('verified',2);
 wrong.mutate(h=>h);
 await assert.rejects(wrong.stager.stage({plan:wrong.plan,expectedHeadId:'h0'}),/History changed/);
 assert.equal(wrong.appendCalls,0);
 const failed=rig('append-failed',4);
 await assert.rejects(failed.stager.stage({plan:failed.plan,expectedHeadId:'h0'}),/Drive unavailable/);
 assert.equal(failed.appendCalls,1);assert.equal(Object.keys(failed.history.entries).length,0);
 const uncertain=rig('after-upload-failed',4);
 await assert.rejects(uncertain.stager.stage({plan:uncertain.plan,expectedHeadId:'h0'}),/Lost Drive response/);
 assert.equal(Object.values(uncertain.history.entries).filter(x=>x.state==='pending').length,4);
 await assert.rejects(uncertain.stager.stage({plan:uncertain.plan,expectedHeadId:'h0'}),/History changed/);
 const tampered=rig('tampered',3);
 await assert.rejects(tampered.stager.stage({plan:tampered.plan,expectedHeadId:'h0'}),/fields not verified/);
 const bad=rig('verified',3);
 await assert.rejects(bad.stager.stage({plan:{...bad.plan,ready:false},expectedHeadId:'h0'}),/ready plan/);
 await assert.rejects(bad.stager.stage({plan:{...bad.plan,calendarId:'wrong'},expectedHeadId:'h0'}),/ready plan/);
 await assert.rejects(bad.stager.stage({plan:bad.plan,expectedHeadId:'h0',maxItems:11}),/bounded group/);
 await assert.rejects(bad.stager.stage({plan:{...bad.plan,newEvents:[bad.events[0],bad.events[0]]},
   expectedHeadId:'h0'}),/Duplicate/);
 assert.equal(bad.appendCalls,0);
 const code=fs.readFileSync('sync-bulk-intent.js','utf8');
 assert.doesNotMatch(code,/\bfetch\s*\(|chrome\.|insertOnce|patchOnce|calendar\/v3|method:\s*['"]POST/);
 console.log('Grouped intent staging: one durable snapshot, deterministic IDs, recovery barriers, failure handling passed');
})().catch(e=>{console.error(e);process.exitCode=1});
