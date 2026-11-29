const assert=require('assert');
const {webcrypto}=require('crypto');
const Safety=require('../sync-create-safety.js');
const Shape=require('../sync-event-shape.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const Intent=require('../sync-update-intent.js');
const Tx=require('../sync-update-transaction.js');
const Recovery=require('../sync-create-recovery.js');
const source={uid:'outlook-1',summary:'Changed shift',location:'ER',
 start:'2026-12-11T22:00:00.000Z',end:'2026-12-12T06:00:00.000Z'};
const prior={...source,summary:'Original shift',
 start:'2026-12-11T21:00:00.000Z',end:'2026-12-12T05:00:00.000Z'};
const copy=x=>JSON.parse(JSON.stringify(x));
(async()=>{
 const id=await Safety.eventId('acct','work',source.uid,webcrypto.subtle);
 function google(fields,etag='"etag-v1"'){
   return {id,summary:fields.summary,location:fields.location,
     start:Shape.googleTimeField(fields.start),end:Shape.googleTimeField(fields.end),
     etag,extendedProperties:{private:{calendarBridge:'v1',
       calendarBridgeUid:source.uid}}};
 }
 function rig(mode='normal'){
   let current=google(prior);
   let history={version:1,accountId:'acct',calendarId:'work',
    writerDeviceId:'device-X',entries:{
     [source.uid]:{state:'active',googleId:id,
       lastSynced:{summary:prior.summary,location:prior.location,
         start:prior.start,end:prior.end}}
    }};
   let head='head-0',writes=0,patches=0,reads=0;
   const store={
      async read(){reads++;return {state:'loaded',head:{fileId:head},
        history:copy(history)};},
      async append(expected,updated){
       assert.strictEqual(expected,head);
       history=copy(updated);writes++;
       head='head-'+writes;return {fileId:head};
      }
   };
   const reader={async getById(gid){
     assert.strictEqual(gid,id);
     return {state:'found',event:copy(current)};
   }};
   const patcher={async patchOnce(gid,etag,requested){
     patches++;assert.strictEqual(gid,id);
     assert.strictEqual(etag,'"etag-v1"');
     if(mode==='uncertain')return {state:'unknown-outcome',reason:'timeout'};
     current=google(requested,'"etag-v2"');
     return {state:'patch-reported-success',id};
   }};
   const auth={schema:1,userApproved:true,accountId:'acct',
    calendarId:'work',calendarName:'Work',
    destination:{id:'work',summary:'Work',accessRole:'owner'},
    backup:{verified:true,accountId:'acct',calendarId:'work',
      backupId:'verified',checksum:'a'.repeat(64),eventCount:1},
    scan:{completeOutlook:true,completeGoogle:true,outlookCount:1,googleCount:1}};
   const tx=Tx.makeTransaction({store,planner:Planner,journal:Journal,
     intent:Intent,recovery:Recovery,reader,patcher,accountId:'acct',
     calendarId:'work',deviceId:'device-X',writeGate:Gate,
     authorization:auth,runExclusive:async(a,c,fn)=>fn()});
   const update=()=>tx.update(source,[source],[current],
     {completeOutlook:true,completeGoogle:true});
   return {tx,update,get patches(){return patches},get writes(){return writes},
      get history(){return history},setGoogle:x=>{current=x},
      get google(){return current}};
 }
 const done=rig();
 const result=await done.update();
 assert.strictEqual(result.state,'updated-and-mapped');
 assert.strictEqual(done.patches,1);
 assert.strictEqual(done.writes,2);
 assert.strictEqual(done.history.entries[source.uid].state,'active');
 assert.strictEqual(done.history.entries[source.uid].lastSynced.start,source.start);
 await assert.rejects(done.update(),/not permitted/);
 console.log('✓ conditional update writes pending intent, PATCHes once and verifies mapping');
 const pending=rig('uncertain');
 const stopped=await pending.update();
 assert.strictEqual(stopped.state,'pending-review');
 assert.strictEqual(pending.writes,1);
 assert.strictEqual(pending.history.entries[source.uid].state,'update-pending');
 assert.strictEqual(pending.patches,1);
 assert.strictEqual((await pending.tx.resumePending(source.uid)).state,'pending-review');
 assert.strictEqual(pending.patches,1);
 pending.setGoogle(google(source,'"etag-v2"'));
 const recovered=await pending.tx.resumePending(source.uid);
 assert.strictEqual(recovered.state,'updated-and-mapped');
 assert.strictEqual(pending.patches,1);
 console.log('✓ timeout never retries PATCH; later matching event recovered by GET only');
 const edited=rig();
 edited.setGoogle(google({...prior,summary:'Google manual correction'},'"etag-edited"'));
 await assert.rejects(edited.update(),/not permitted/);
 assert.strictEqual(edited.patches,0);
 assert.strictEqual(edited.writes,0);
 console.log('✓ manual Google correction blocks writes before intent');
 const allDay={...source,start:'2026-12-11',end:'2026-12-13'};
 assert.strictEqual(Shape.kind(allDay),'all-day');
 const state={version:1,accountId:'acct',calendarId:'work',
   entries:{[source.uid]:{state:'active',googleId:id,lastSynced:{
     summary:prior.summary,location:prior.location,start:prior.start,end:prior.end}}}};
 const staged=Intent.begin(state,source.uid,id,allDay,Journal.validHistory);
 assert.strictEqual(staged.entries[source.uid].state,'update-pending');
 assert.strictEqual(Planner.plan([allDay],[google(prior)],staged,{
    calendarId:'work',completeOutlook:true,completeGoogle:true
 }).counts.verifyMissing,1);
 console.log('✓ mixed all-day conversion survives staged intent and blocks duplicate updates');
 console.log('All conditional update transaction tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
