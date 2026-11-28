// Offline-only runner tests: no credentials and no live Calendar requests.
const assert=require('assert');
const Runner=require('../sync-import-runner-sandbox.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const source=[
 {uid:'shift-1',summary:'Shift A',location:'Hospital',
  start:'2026-12-01T12:00:00.000Z',end:'2026-12-01T20:00:00.000Z'},
 {uid:'shift-2',summary:'Shift B',location:'Hospital',
  start:'2026-12-02T12:00:00.000Z',end:'2026-12-02T20:00:00.000Z'}
];
const scan={completeOutlook:true,completeGoogle:true};
function harness(mode='success'){
 let head='head0',posts=0,entries={},created=[];
 const store={async read(){return {state:'loaded',head:{fileId:head},history:{
    version:1,accountId:'acct',calendarId:'work',writerDeviceId:'device-X',
    entries:JSON.parse(JSON.stringify(entries))}};}};
 const transactionFactory=()=>({async create(event,outlook,google,flags){
    assert.strictEqual(flags.completeOutlook,true);
    assert.deepStrictEqual(outlook,source);
    assert.deepStrictEqual(google,[]);
    posts++;
    if(mode==='uncertain')return {state:'pending-review',reason:'network-error'};
    if(mode==='throw')throw Error('simulated crash');
    entries[event.uid]={state:'active',googleId:'g-'+event.uid,lastSynced:{
      summary:event.summary,start:event.start,end:event.end}};
    head='head1';
    created.push(event.uid);
    return {state:'created-and-mapped'};
 }});
 const runner=Runner.makeRunner({planner:Planner,journal:Journal,store,
    transactionFactory,accountId:'acct',calendarId:'work',deviceId:'device-X'});
 return {runner,store,history:()=>({head,entries,posts,created})};
}
(async()=>{
 const normal=harness();
 const r=await normal.runner.importBatch({
   outlookEvents:source,googleEvents:[],scan,authorization:{approved:true},
   expectedHeadId:'head0'});
 assert.strictEqual(r.state,'checkpoint');
 assert.strictEqual(r.created,1);
 assert.strictEqual(r.remaining,1);
 assert.deepStrictEqual(normal.history().created,['shift-1']);
 assert.strictEqual(normal.history().posts,1);
 await assert.rejects(normal.runner.importBatch({
   outlookEvents:source,googleEvents:[],scan,authorization:{approved:true},
   expectedHeadId:'head0'}),/History head changed/);
 console.log('✓ only one event attempted per fresh history checkpoint');
 const pending=harness('uncertain');
 const uncertain=await pending.runner.importBatch({
   outlookEvents:source,googleEvents:[],scan,authorization:{approved:true},
   expectedHeadId:'head0'});
 assert.strictEqual(uncertain.state,'halted');
 assert.strictEqual(pending.history().posts,1);
 console.log('✓ uncertainty stops batch before any second event');
 const crashed=harness('throw');
 const failed=await crashed.runner.importBatch({
   outlookEvents:source,googleEvents:[],scan,authorization:{approved:true},
   expectedHeadId:'head0'});
 assert.strictEqual(failed.state,'halted');
 assert.strictEqual(crashed.history().posts,1);
 const blocked=harness();
 await assert.rejects(blocked.runner.importBatch({
   outlookEvents:source,googleEvents:[],scan,authorization:{approved:true},
   expectedHeadId:'head0',maxCreates:10}),/bounded import authorization/);
 await assert.rejects(blocked.runner.importBatch({
   outlookEvents:[source[0],source[0]],googleEvents:[],scan,
   authorization:{approved:true},expectedHeadId:'head0'}),/Ambiguous/);
 await assert.rejects(blocked.runner.importBatch({
   outlookEvents:source,googleEvents:[],scan:{completeOutlook:false,
   completeGoogle:true},authorization:{approved:true},expectedHeadId:'head0'}),
   /Invalid bounded/);
 const changedOwner=Runner.makeRunner({planner:Planner,journal:Journal,
   store:blocked.store,transactionFactory:()=>{throw Error('must not run')},
   accountId:'acct',calendarId:'work',deviceId:'foreign'});
 await assert.rejects(changedOwner.importBatch({
   outlookEvents:source,googleEvents:[],scan,authorization:{approved:true},
   expectedHeadId:'head0'}),/Wrong account or writer/);
 assert.strictEqual(blocked.history().posts,0);
 console.log('✓ duplicate, incomplete scan, excessive batch and foreign writer refused');
 console.log('All initial-import runner tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
