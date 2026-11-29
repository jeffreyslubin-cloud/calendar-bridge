const assert=require('assert');
const Deletion=require('../sync-confirm-google-deletion.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const event={uid:'deleted-shift',summary:'Shift',location:'ER',
 start:'2026-12-04T12:00:00.000Z',end:'2026-12-04T20:00:00.000Z'};
let history,head,appends,status,reads;
function reset(){
 history={version:1,accountId:'acct',calendarId:'work',
  writerDeviceId:'device-X',entries:{
    'deleted-shift':{state:'active',googleId:'google-1',
      lastSynced:{summary:event.summary,location:event.location,
       start:event.start,end:event.end}}
  }};
 head='head0';appends=0;status=404;reads=0;
}
function mock(overrides={}){
 return Deletion.makeExcluder({
  accountId:'acct',calendarId:'work',deviceId:'device-X',
  store:{
   read:async()=>({state:'loaded',head:{fileId:head},
      history:JSON.parse(JSON.stringify(history))}),
   append:async(expected,next)=>{
      assert.strictEqual(expected,head);
      appends++;head='head'+appends;history=next;return {fileId:head};
   }
  },journal:Journal,planner:Planner,
  captureGoogle:async()=>({calendar:{id:'work',accessRole:'owner'},
    eventCount:0,backup:{events:[]}}),
  outlookPreview:async()=>({success:true,delivery:'preview',
    skippedCount:0,eventCount:1,ics:'fixture'}),
  parseICS:()=>[event],
  getById:async()=>{reads++;return status===200?
     {state:'found',event:{id:'google-1',status:'confirmed'}}:
     status===201?
     {state:'found',event:{id:'google-1',status:'cancelled'}}:
     {state:'not-found-unconfirmed',status};},
  runExclusive:async(a,c,fn)=>fn(),
  ...overrides
 });
}
(async()=>{
 reset();
 const ex=mock();
 const review=await ex.inspect();
 assert.strictEqual(review.missingCount,1);
 assert.strictEqual(review.selected.uid,event.uid);
 await assert.rejects(ex.exclude({review,approved:false}),/approved/);
 assert.strictEqual(appends,0);
 const result=await ex.exclude({review,approved:true});
 assert.strictEqual(result.state,'excluded');
 assert.strictEqual(appends,1);
 assert.strictEqual(reads,2);
 assert.strictEqual(history.entries[event.uid].state,'excluded');
 assert.strictEqual(Planner.plan([event],[],history,{
   calendarId:'work',completeOutlook:true,completeGoogle:true
 }).counts.add,0);
 console.log('✓ two independent missing GETs and access check record a durable tombstone');
 reset();status=201;
 const cancelled=mock(),cr=await cancelled.inspect();
 const crResult=await cancelled.exclude({review:cr,approved:true});
 assert.strictEqual(crResult.state,'excluded');
 assert.strictEqual(reads,2);
 assert.strictEqual(history.entries[event.uid].state,'excluded');
 console.log('✓ HTTP 200 cancelled tombstones accepted only after two matching GETs');

 reset();status=200;
 const again=mock(),r=await again.inspect();
 await assert.rejects(again.exclude({review:r,approved:true}),/first GET/);
 assert.strictEqual(appends,0);
 reset();
 const stale=mock(),sr=await stale.inspect();
 head='external';
 await assert.rejects(stale.exclude({review:sr,approved:true}),/History changed/);
 assert.strictEqual(appends,0);
 reset();status=403;
 const denied=mock(),dr=await denied.inspect();
 await assert.rejects(denied.exclude({review:dr,approved:true}),/first GET/);
 assert.strictEqual(appends,0);
 console.log('✓ stale history, present event, permission errors or missing approval block');
 console.log('All manual Google deletion preservation tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
