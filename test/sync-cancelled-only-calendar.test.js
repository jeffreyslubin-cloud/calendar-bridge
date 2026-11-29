const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const initializationUI=fs.readFileSync(path.join(__dirname,'..','sync-first-run-ui.js'),'utf8');
assert.match(initializationUI,/verified\.activeEventCount\s*!==\s*0/,
 'The actual Chrome popup must use active appointments, not total backup records');
assert.doesNotMatch(initializationUI,/verified\.eventCount\s*!==\s*0/,
 'The popup must not reject retained cancelled recurring occurrences');
const EventView=require('../sync-google-event-view.js');
const Verify=require('../sync-backup-verify.js');
const Initializer=require('../sync-first-run.js');
const Controller=require('../sync-first-run-controller.js');
const Journal=require('../history-journal.js');
const Preflight=require('../sync-import-preflight.js');
const Planner=require('../sync-planner.js');
const accountId='calendar-owner@example.com',calendarId=accountId;
const calendar={id:calendarId,summary:'Primary',accessRole:'owner'};
const cancellations=Array.from({length:12},(_,i)=>({
 id:'cancelled-'+i,status:'cancelled',recurringEventId:'old-series-'+(i%4),
 originalStartTime:{dateTime:'2026-11-'+String(i+1).padStart(2,'0')+'T10:00:00-05:00'}
}));
const backup={format:'calendar-bridge-backup',version:1,calendar,
 events:cancellations,checksum:{algorithm:'SHA-256',value:'a'.repeat(64)}};
const backupTool={verify:async b=>{assert.equal(b,backup);return true}};
const source=[{uid:'shift-one',summary:'ER shift',
 start:'2026-12-01T10:00:00.000Z',end:'2026-12-01T18:00:00.000Z'}];
const sourceResponse={success:true,delivery:'preview',ics:'fixture',
 eventCount:1,skippedCount:0};
let history=null,head=null,writes=0;
const store={read:async()=>head?{state:'loaded',head:{fileId:head},history}:
 {state:'uninitialized',head:null},
 append:async(expected,next)=>{assert.equal(expected,head);writes++;
 history=next;head='root';return {fileId:head}}};
const identity={getOrCreate:async()=> 'device-0123456789abcdef0123456789abcdef'};
const lock={runExclusive:async(a,c,fn)=>fn()};
(async()=>{
 assert.equal(EventView.active(cancellations).length,0);
 assert.equal(EventView.noActiveRecurrences(cancellations),true);
 assert.equal(backup.events.length,12,'backup must preserve all tombstones');
 const verified=await Verify.verifySelection(backup,calendarId,backupTool);
 assert.equal(verified.eventCount,12);
 assert.equal(verified.activeEventCount,0);
 const result=await Controller.initialize({accountId,calendarId,backup,
   approved:true,sourceResponse,parseICS:()=>source,backupTool,
   backupVerifier:Verify,captureLive:async()=>({
     calendar,eventCount:12,backup:{events:cancellations}}),
   journal:Journal,store,deviceIdentity:identity,lock,firstRun:Initializer});
 assert.equal(result.state,'initialized-empty-destination');
 assert.equal(writes,1);
 assert.deepEqual(history.entries,{});
 const preflight=Preflight.makePreflight({
   outlookPreview:async()=>sourceResponse,
   googleBackup:async()=>({calendar,eventCount:12,backup}),
   readHistory:async()=>store.read(),getAccountId:async()=>accountId,
   parseICS:()=>source,planner:Planner,journal:Journal,deviceIdentity:identity
 });
 const review=await preflight.inspect(calendarId);
 assert.equal(review.googleCount,0);
 assert.equal(review.candidates,1);
 assert.deepEqual(review.blockers,[]);
 assert.equal(writes,1,'review must not write history');
 await assert.rejects(Controller.initialize({accountId,calendarId,backup,
   approved:true,sourceResponse,parseICS:()=>source,backupTool,
   backupVerifier:Verify,captureLive:async()=>({
     calendar,eventCount:12,backup:{events:cancellations}}),
   journal:Journal,store,deviceIdentity:identity,lock,firstRun:Initializer}),
 /already exists/);
 assert.equal(writes,1,'cannot overwrite history');
 // A confirmed active event must still block empty-calendar setup.
 assert.equal(EventView.active([...cancellations,{id:'existing',status:'confirmed'}]).length,1);
 assert.throws(()=>EventView.noActiveRecurrences([...cancellations,{
   id:'recurring-master',recurrence:['RRULE:FREQ=WEEKLY']}]),/Active recurring/);
 assert.throws(()=>EventView.active([...cancellations,{
   id:'unexpected',status:'cancelled'}]),/Unrecognized cancelled/);
 console.log('✓ 12 cancelled occurrences preserved, zero active events allow history setup');
 console.log('✓ first-import preflight ignores cancelled markers; active events remain protected');
})().catch(e=>{console.error(e);process.exitCode=1;});
