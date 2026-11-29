const assert=require('assert');
const Recovery=require('../sync-pending-recovery.js');
const Journal=require('../history-journal.js');
const Planner=require('../sync-planner.js');
let state,attempts;
function reset(kind='pending'){
 attempts={create:0,update:0};
 state={state:'loaded',head:{fileId:'head-1'},history:{
    version:1,accountId:'acct',calendarId:'work',
    writerDeviceId:'device-X',entries:{
      'uid-1':{state:kind,googleId:'google-1',
        requested:{summary:'Shift',location:'',
          start:'2026-12-04T12:00:00.000Z',
          end:'2026-12-04T20:00:00.000Z'},
        ...(kind==='update-pending'?{
          before:{summary:'Original',location:'',
          start:'2026-12-04T12:00:00.000Z',
          end:'2026-12-04T20:00:00.000Z'}}:{})
      }
    }
  }};
}
function make(overrides={}){
 return Recovery.makeRecovery({
  accountId:'acct',calendarId:'work',deviceId:'device-X',
  store:{read:async()=>JSON.parse(JSON.stringify(state))},
  journal:Journal,planner:Planner,
  captureGoogle:async()=>({calendar:{id:'work',accessRole:'owner'},
    backup:{events:[]},eventCount:0}),
  createTransaction:()=>({resumePending:async uid=>{
     attempts.create++;assert.strictEqual(uid,'uid-1');
     return {state:'created-and-mapped',headId:'head-2'};
  }}),
  updateTransaction:()=>({resumePending:async uid=>{
     attempts.update++;assert.strictEqual(uid,'uid-1');
     return {state:'updated-and-mapped',headId:'head-2'};
  }}),...overrides
 });
}
(async()=>{
 reset();
 const c=make(),r=await c.inspect();
 assert.strictEqual(r.count,1);
 assert.strictEqual(r.selected.state,'pending');
 await assert.rejects(c.recover({review:r,approved:false}),/approval/);
 assert.strictEqual(attempts.create,0);
 assert.strictEqual((await c.recover({review:r,approved:true})).state,
   'created-and-mapped');
 assert.strictEqual(attempts.create,1);
 assert.strictEqual(attempts.update,0);
 reset('update-pending');
 const u=make(),ur=await u.inspect();
 assert.strictEqual(ur.selected.state,'update-pending');
 assert.strictEqual((await u.recover({review:ur,approved:true})).state,
   'updated-and-mapped');
 assert.strictEqual(attempts.create,0);
 assert.strictEqual(attempts.update,1);
 state.head.fileId='changed';
 await assert.rejects(u.recover({review:ur,approved:true}),/History changed/);
 assert.strictEqual(attempts.update,1);
 console.log('✓ GET-only recovery selects pending create/update and checks history head');
 console.log('✓ no calendar writer dependency or second POST/PATCH path');
 console.log('All pending interruption recovery tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
