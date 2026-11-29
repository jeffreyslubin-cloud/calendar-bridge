const assert=require('assert');
const Review=require('../sync-routine-update.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const before={uid:'shift',summary:'Night shift',location:'ER',
 start:'2026-12-18T21:00:00.000Z',end:'2026-12-19T05:00:00.000Z'};
const after={...before,summary:'Night shift revised',
 start:'2026-12-18T22:00:00.000Z',end:'2026-12-19T06:00:00.000Z'};
let baseline={...before},current={...after};
let google={id:'google-shift',summary:before.summary,location:before.location,
 start:{dateTime:before.start},end:{dateTime:before.end}};
let head='head-1',writes=0;
function make(overrides={}){
 return Review.makeUpdate({
  accountId:'acct',calendarId:'work',deviceId:'device-X',
  planner:Planner,journal:Journal,
  store:{read:async()=>({state:'loaded',head:{fileId:head},history:{
   version:1,accountId:'acct',calendarId:'work',writerDeviceId:'device-X',
   entries:{shift:{state:'active',googleId:'google-shift',
    lastSynced:{summary:baseline.summary,location:baseline.location,
      start:baseline.start,end:baseline.end}}}
  }})},
  backupTool:{verify:async()=>true},
  outlookPreview:async()=>({success:true,delivery:'preview',ics:'fixture',
    skippedCount:0,eventCount:1}),
  parseICS:()=>[current],
  captureGoogle:async()=>({calendar:{id:'work',summary:'Work',accessRole:'owner'},
    eventCount:1,sha256:'b'.repeat(64),
    backup:{calendar:{id:'work'},events:[google],checksum:{value:'b'.repeat(64)}}}),
  writeGate:Gate,
  transactionFactory:auth=>({async update(source,all,g){
    writes++;
    assert.strictEqual(source.summary,after.summary);
    assert.strictEqual(all.length,1);
    assert.strictEqual(g.length,1);
    Gate.assertAuthorized(auth,'acct','work');
    return {state:'updated-and-mapped',headId:'head-3'};
  }}),...overrides
 });
}
(async()=>{
 const m=make(),review=await m.inspect();
 assert.strictEqual(review.pendingUpdates,1);
 assert.strictEqual(review.selected.summary,after.summary);
 const done=await m.run({review,approved:true});
 assert.strictEqual(done.state,'updated-and-mapped');
 assert.strictEqual(writes,1);
 await assert.rejects(m.run({review,approved:false}),/approved/);
 head='external-change';
 await assert.rejects(m.run({review,approved:true}),/History changed/);
 head='head-1';
 google={...google,summary:'Manually edited Google title'};
 await assert.rejects(m.run({review,approved:true}),/no longer eligible/);
 assert.strictEqual(writes,1);
 google={...google,summary:before.summary};
 current={...after,summary:'Another Outlook revision'};
 await assert.rejects(m.run({review,approved:true}),/changed/);
 assert.strictEqual(writes,1);
 console.log('✓ authorized single source update only, account/calendar/backup checked');
 console.log('✓ Google edit, changed Outlook event, stale history and missing consent block');
 console.log('All routine update guard tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
