// Offline integration tests. No API calls, popup integration or credentials.
const assert=require('assert');
const Driver=require('../sync-import-driver-sandbox.js');
const Gate=require('../sync-write-gate.js');
const source=[
 {uid:'one',summary:'Shift A',location:'Hospital',start:'2026-12-01T12:00:00.000Z',end:'2026-12-01T20:00:00.000Z'},
 {uid:'two',summary:'Shift B',location:'Hospital',start:'2026-12-02T12:00:00.000Z',end:'2026-12-02T20:00:00.000Z'},
 {uid:'three',summary:'Shift C',location:'Hospital',start:'2026-12-03T12:00:00.000Z',end:'2026-12-03T20:00:00.000Z'}
];
const copy=x=>JSON.parse(JSON.stringify(x));
function build({mode='normal',maxEvents=3}={}){
 let written=[],head='root',reads=0,busy=false;
 const checkpoint=async()=>{
   reads++;
   if(mode==='checkpoint-fails'&&reads===2)throw Error('offline');
   const events=copy(source);
   if(mode==='source-changed'&&reads===2)events[1].summary='Updated shift';
   const google=written.map((uid,i)=>({id:'g'+i,summary:'Shift',uid}));
   const authorization={schema:1,userApproved:true,accountId:'account',
     calendarId:'dedicated',calendarName:'Work Calendar',
     destination:{id:'dedicated',summary:'Work Calendar',accessRole:'owner'},
     backup:{verified:true,accountId:'account',calendarId:'dedicated',
       backupId:'saved-file',checksum:'a'.repeat(64),eventCount:0},
     scan:{completeOutlook:true,completeGoogle:true,
       outlookCount:events.length,googleCount:google.length}};
   if(mode==='auth-lost'&&reads===2)authorization.userApproved=false;
   return {fresh:mode!=='stale'||reads!==2,
     headId:mode==='wrong-head'&&reads===2?'unexpected':head,
     outlookEvents:events,googleEvents:google,
     scan:{completeOutlook:true,completeGoogle:true},authorization};
 };
 const runner={async importBatch({outlookEvents,googleEvents,expectedHeadId,
    maxCreates,authorization}){
    assert.strictEqual(maxCreates,1);
    assert.strictEqual(expectedHeadId,head);
    assert.strictEqual(authorization.scan.googleCount,googleEvents.length);
    if(mode==='uncertain'&&written.length===1)return {state:'halted',reason:'pending'};
    if(mode==='missing-head'&&written.length===1){
       written.push('two');
       return {state:'checkpoint',created:1,uid:'two'};
    }
    const next=outlookEvents.find(e=>!written.includes(e.uid));
    if(!next)return {state:'nothing-to-import',created:0};
    written.push(next.uid);head='head-'+written.length;
    return {state:'checkpoint',created:1,uid:next.uid,headId:head};
 }};
 const driver=Driver.makeDriver({runner,checkpoint,writeGate:Gate,
    accountId:'account',calendarId:'dedicated',maxTotal:170});
 const run=()=>driver.run({approved:true,expectedSource:source,
    initialHeadId:'root',maxEvents});
 return {run,driver,get written(){return written.slice()},get reads(){return reads}};
}
(async()=>{
 await assert.rejects(build().driver.run({approved:false,expectedSource:source,
   initialHeadId:'root',maxEvents:3}),/approval/);
 const normal=build();
 const done=await normal.run();
 assert.strictEqual(done.state,'limit-reached');
 assert.strictEqual(done.created,3);
 assert.deepStrictEqual(normal.written,['one','two','three']);
 assert.strictEqual(normal.reads,3);
 const bounded=build({maxEvents:2});
 assert.strictEqual((await bounded.run()).state,'limit-reached');
 assert.deepStrictEqual(bounded.written,['one','two']);
 console.log('✓ three fresh read/checkpoint cycles, no excess writes');
 for(const [mode,reason] of [
   ['source-changed','outlook-changed'],
   ['stale','incomplete-or-stale-checkpoint'],
   ['wrong-head','incomplete-or-stale-checkpoint'],
   ['auth-lost','authorization-invalid'],
   ['checkpoint-fails','checkpoint-read-failed'],
   ['uncertain','pending'],
   ['missing-head','missing-committed-head']
 ]){
   const h=build({mode});
   const result=await h.run();
   assert.strictEqual(result.state,'halted',mode);
   assert.strictEqual(result.reason,reason,mode);
   assert.strictEqual(result.created,mode==='missing-head'?2:1,mode);
   assert.strictEqual(h.written.length,mode==='missing-head'?2:1,mode);
 }
 console.log('✓ changed source, stale head, read failure, revoked authorization, uncertain write all halt');
 console.log('✓ writer cannot continue without returned committed history head');
 console.log('All offline multi-event import driver tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
