// The one-event live boundary is tested with wholly in-memory adapters.
const assert=require('assert');
const Guard=require('../sync-live-one-guard.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const Gate=require('../sync-write-gate.js');
const source=[{uid:'holiday',summary:'Holiday',location:'',start:'2026-12-24',end:'2026-12-27'},
 {uid:'shift',summary:'Shift',location:'',start:'2026-12-28T12:00:00.000Z',
  end:'2026-12-28T20:00:00.000Z'}];
const backup={calendar:{id:'work',summary:'Work Calendar',accessRole:'owner'},
  events:[]};
const saved={calendar:backup.calendar,events:[]};
const google={calendar:backup.calendar,backup,eventCount:0};
const sourceResponse={success:true,delivery:'preview',ics:'ICS',eventCount:2,skippedCount:0};
const checksum='a'.repeat(64);
function rig(overrides={}){
 let creates=0,history={version:1,accountId:'acct',calendarId:'work',
  writerDeviceId:'device-X',entries:{}};
 const parts={
   planner:Planner,journal:Journal,
   backupVerifier:{verifySelection:async(b,c)=>({eventCount:b.events.length,
     activeEventCount:b.events.length,
     calendarName:b.calendar.summary,checksum})},
   backupTool:{},
   store:{read:async()=>({state:'loaded',head:{fileId:'root',data:{generation:0}},
       history})},
   transactionFactory:permit=>({create:async(event,outlook,events,scan)=>{
      creates++;assert.strictEqual(event.uid,'holiday');
      assert.strictEqual(outlook.length,2);
      assert.strictEqual(events.length,0);
      Gate.assertAuthorized(permit,'acct','work');
      assert.strictEqual(scan.completeGoogle,true);
      return {state:'created-and-mapped',headId:'h2'};
   }}),
   parseICS:()=>source,
   accountId:'acct',calendarId:'work',deviceId:'device-X',writeGate:Gate,
   ...overrides
 };
 return {guard:Guard.makeOne(parts),count:()=>creates};
}
const request={savedBackup:saved,liveBackup:google,sourceResponse,
 selectedUid:'holiday',approved:true};
(async()=>{
 const good=rig();
 assert.strictEqual((await good.guard.execute(request)).state,'created-and-mapped');
 assert.strictEqual(good.count(),1);
 const cases=[
  [rig(),{...request,approved:false},/approval/],
  [rig(),{...request,selectedUid:'not-here'},/Approved appointment/],
  [rig(),{...request,liveBackup:{...google,eventCount:1}},/no longer/],
  [rig(),{...request,sourceResponse:{...sourceResponse,skippedCount:1}},/incomplete/],
  [rig(),{...request,savedBackup:{...saved,events:[{id:'old'}]}},/empty/],
  [rig({deviceId:'foreign'}),request,/browser owner/],
  [rig({store:{read:async()=>({state:'loaded',
     head:{fileId:'root',data:{generation:1}},
     history:{version:1,accountId:'acct',calendarId:'work',
     writerDeviceId:'device-X',entries:{}}})}}),request,/untouched root/],
  [rig({parseICS:()=>[source[0],source[0]]}),request,/identities/],
  [rig({parseICS:()=>[{...source[0],end:'2026-12-23'},source[1]]}),
   request,/range/]
 ];
 for(const [h,req,pattern] of cases){
    await assert.rejects(h.guard.execute(req),pattern);
    assert.strictEqual(h.count(),0);
 }
 console.log('✓ explicitly approved all-day initial event passes guarded transaction');
 console.log('✓ changed calendar, backup, owner, source or history refuse all writes');
 console.log('All disconnected one-event live-boundary tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
