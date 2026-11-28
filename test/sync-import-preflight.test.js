const assert=require('assert');
const Preflight=require('../sync-import-preflight.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const source=[{uid:'one',summary:'Shift',start:'2026-12-01T10:00:00.000Z',
 end:'2026-12-01T18:00:00.000Z',location:''}];
const google={calendar:{id:'work',summary:'Work',accessRole:'owner'},
 backup:{events:[]},eventCount:0};
const history={version:1,accountId:'account',calendarId:'work',
 writerDeviceId:'device-X',entries:{}};
const loaded={state:'loaded',head:{fileId:'head-0'},history};
const response={success:true,delivery:'preview',ics:'ICS',eventCount:1,skippedCount:0};
function make(overrides={}){
 const parts={
   outlookPreview:async()=>response,googleBackup:async()=>google,
   readHistory:async()=>loaded,getAccountId:async()=> 'account',
   parseICS:()=>source,planner:Planner,journal:Journal,
   deviceIdentity:{getOrCreate:async()=> 'device-X'},...overrides};
 return Preflight.makePreflight(parts);
}
(async()=>{
 const ok=await make().inspect('work');
 assert.strictEqual(ok.mode,'read-only');
 assert.strictEqual(ok.writesEnabled,false);
 assert.strictEqual(ok.candidates,1);
 assert.strictEqual(ok.historyHeadId,'head-0');
 assert.deepStrictEqual(ok.blockers,[]);
 await assert.rejects(make().inspect('primary'),/dedicated/);
 await assert.rejects(make({outlookPreview:async()=>({...response,skippedCount:1})})
     .inspect('work'),/incomplete/);
 await assert.rejects(make({parseICS:()=>[source[0],source[0]]})
     .inspect('work'),/identities/);
 await assert.rejects(make({googleBackup:async()=>({...google,
    calendar:{...google.calendar,id:'primary'}})}).inspect('work'),/metadata/);
 await assert.rejects(make({readHistory:async()=>({...loaded,
    history:{...history,writerDeviceId:'other'}})}).inspect('work'),
    /different browser/);
 await assert.rejects(make({readHistory:async()=>({state:'uninitialized'})})
    .inspect('work'),/not initialized/);
 const problematic=await make({parseICS:()=>[{
    ...source[0],start:'2026-12-01',end:'2026-12-02'
 }]}).inspect('work');
 assert(problematic.blockers.some(x=>x.includes('All-day')));
 assert.strictEqual(problematic.candidates,1);
 console.log('✓ read-only preflight counts candidates from verified history');
 console.log('✓ bad Outlook scan, wrong destination, uninitialized history and foreign device blocked');
 console.log('✓ unsupported all-day events reported as blockers');
 console.log('All import preflight tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
