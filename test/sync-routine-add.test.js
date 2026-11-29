const assert=require('assert');
const Routine=require('../sync-routine-add.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const now={uid:'old',summary:'Old shift',
 start:'2026-12-01T12:00:00.000Z',end:'2026-12-01T20:00:00.000Z',location:''};
const incoming={uid:'new',summary:'New conference',start:'2026-12-20',
 end:'2026-12-22',location:''};
let created=0;
let head='head-1';
let history={version:1,accountId:'acct',calendarId:'work',
 writerDeviceId:'device-X',entries:{
 old:{state:'active',googleId:'old-google',lastSynced:{
 summary:now.summary,location:'',start:now.start,end:now.end}}
 }};
let google=[{id:'old-google',summary:now.summary,
 start:{dateTime:now.start},end:{dateTime:now.end}}];
const copy=x=>JSON.parse(JSON.stringify(x));
function make(overrides={}){
 const parts={
  accountId:'acct',calendarId:'work',deviceId:'device-X',
  outlookPreview:async()=>({success:true,delivery:'preview',ics:'fixture',
   skippedCount:0,eventCount:2}),
  parseICS:()=>[now,incoming],
  captureGoogle:async()=>({calendar:{id:'work',summary:'Work',
     accessRole:'owner'},eventCount:google.length,sha256:'a'.repeat(64),
     backup:{calendar:{id:'work'},events:copy(google),
       checksum:{value:'a'.repeat(64)}}}),
  store:{read:async()=>({state:'loaded',head:{fileId:head},history:copy(history)})},
  journal:Journal,planner:Planner,
  backupTool:{verify:async()=>true},writeGate:Gate,
  transactionFactory:auth=>({async create(e,outlook,gs){
    Gate.assertAuthorized(auth,'acct','work');
    assert.strictEqual(gs.length,google.length);
    created++;
    const id='new-google';
    google.push({id,summary:e.summary,
      start:{date:e.start},end:{date:e.end}});
    history.entries[e.uid]={state:'active',googleId:id,lastSynced:{
      summary:e.summary,location:'',start:e.start,end:e.end}};
    head='head-2';
    return {state:'created-and-mapped',headId:head};
  }}),
  ...overrides
 };
 return Routine.makeAdd(parts);
}
(async()=>{
 const m=make(),review=await m.inspect();
 assert.strictEqual(review.newCount,1);
 assert.strictEqual(review.unchanged,1);
 const res=await m.run({review,approved:true});
 assert.strictEqual(res.state,'complete');
 assert.strictEqual(res.created,1);
 assert.strictEqual(created,1);
 const again=await m.inspect();
 assert.strictEqual(again.newCount,0);
 assert.strictEqual((await m.run({review:again,approved:true})).created,0);
 assert.strictEqual(created,1);
 console.log('✓ existing mapping preserved, new all-day appointment added exactly once');
 await assert.rejects(m.run({review:again,approved:false}),/approved/);
 const changed=make({parseICS:()=>[{...now,summary:'Different'},incoming]});
 await assert.rejects(changed.run({review:again,approved:true}),/changed/);
 const edit=make({captureGoogle:async()=>({calendar:{id:'work',summary:'Work',
   accessRole:'owner'},eventCount:2,sha256:'a'.repeat(64),
   backup:{calendar:{id:'work'},checksum:{value:'a'.repeat(64)},events:[
   {...google[0],summary:'My Google change'},google[1]]}})});
 await assert.rejects(edit.inspect(),/conflict/);
 assert.strictEqual(created,1);
 console.log('✓ expired review, absent approval and Google manual edits fail closed');
 console.log('All routine add-only sync tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
