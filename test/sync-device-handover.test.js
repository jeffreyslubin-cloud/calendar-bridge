'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const Handover=require('../sync-device-handover.js');
const Journal=require('../history-journal.js');
const accountId='owner@example.com',calendarId=accountId;
const oldId='device-'+'a'.repeat(32),newId='device-'+'b'.repeat(32);
const deep=x=>JSON.parse(JSON.stringify(x));
function setup(mode='normal'){
 const events=[
  {id:'cb'+'0'.repeat(52),summary:'ER Shift',
   extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:'shift1'}}},
  {id:'cb'+'1'.repeat(52),summary:'Changed manually',
   extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:'shift2'}}}
 ];
 let history={version:1,accountId,calendarId,writerDeviceId:oldId,
  entries:{
   shift1:{state:'active',googleId:events[0].id,
     lastSynced:{summary:'ER Shift',start:'2027-01-01T12:00:00Z',end:'2027-01-01T20:00:00Z'}},
   shift2:{state:'active',googleId:events[1].id,
     lastSynced:{summary:'Original',start:'2027-01-02T12:00:00Z',end:'2027-01-02T20:00:00Z'}},
   deleted:{state:'excluded',googleId:'cb'+'2'.repeat(52)}
  }};
 let head='original',appends=0,googleWrites=0,reads=0,verifies=0;
 const checksum='a'.repeat(64);
 const store={
  async read(){reads++;return {state:'loaded',head:{fileId:head},history:deep(history)};},
  async append(expected,next){
   assert.equal(expected,head);
   appends++;history=deep(next);head='h'+appends;
   return {fileId:head,verifiedState:{state:'loaded',
     head:{fileId:head},history:deep(history)}};
  }
 };
 const captureGoogle=async()=>({
  calendar:{id:calendarId,summary:'Work Schedule',accessRole:'owner'},
  backup:{calendar:{id:calendarId},events:deep(events),checksum:{algorithm:'SHA-256',value:checksum}},
  sha256:checksum,eventCount:events.length
 });
 const backupTool={async verify(data){verifies++;
   assert.equal(data.checksum.value,checksum);return true;}};
 const make=()=>Handover.makeRecovery({accountId,calendarId,deviceId:newId,
  store,journal:Journal,captureGoogle,backupTool,
  runExclusive:async(a,c,fn)=>{assert.equal(a,accountId);assert.equal(c,calendarId);return fn();}});
 return {make,events,get history(){return history;},get head(){return head;},
  get appends(){return appends;},get reads(){return reads;},
  get verifies(){return verifies;},get googleWrites(){return googleWrites;},
  changeHead(){head='other';},
  changeHistory(fn){history=fn(deep(history));},
  alterCalendar(fn){fn(events);}};
}
(async()=>{
 const a=setup(),h=a.make();
 const review=await h.inspect();
 assert.equal(review.state,'handover-review');
 assert.equal(review.mapped,2);assert.equal(review.matched,2);
 assert.equal(review.alreadyOwner,false);
 assert.equal(a.appends,0);
 await assert.rejects(h.recover({review,approved:false,confirmation:'TRANSFER DEVICE OWNERSHIP'}),/approval/);
 await assert.rejects(h.recover({review,approved:true,confirmation:'anything'}),/approval/);
 assert.equal(a.appends,0);
 const oldEntries=deep(a.history.entries);
 const result=await h.recover({review,approved:true,confirmation:'TRANSFER DEVICE OWNERSHIP'});
 assert.equal(result.state,'ownership-transferred');
 assert.equal(a.appends,1);
 assert.equal(a.history.writerDeviceId,newId);
 assert.deepEqual(a.history.entries,oldEntries);
 assert.equal(a.googleWrites,0);
 assert.equal((await h.inspect()).alreadyOwner,true);
 const again=await h.recover({review:await h.inspect(),
   approved:true,confirmation:'TRANSFER DEVICE OWNERSHIP'});
 assert.equal(again.state,'already-owner');assert.equal(a.appends,1);
 console.log('✓ verifies existing account/calendar and preserves every mapping with one Drive snapshot');
 {
  const f=setup(),tool=f.make(),r=await tool.inspect();
  f.changeHead();
  await assert.rejects(tool.recover({review:r,approved:true,
   confirmation:'TRANSFER DEVICE OWNERSHIP'}),/changed/);
  assert.equal(f.appends,0);
 }
 {
  const f=setup(),tool=f.make(),r=await tool.inspect();
  f.alterCalendar(e=>{e[1].summary='new';e[1].id='unrelated';});
  // Stub checksum constant is deliberately unrealistic; ownership marker
  // presence must STILL prevent moving history to another calendar.
  await assert.rejects(tool.recover({review:r,approved:true,
   confirmation:'TRANSFER DEVICE OWNERSHIP'}),/destination changed/);
  assert.equal(f.appends,0);
 }
 {
  const f=setup();
  f.alterCalendar(e=>e[0].extendedProperties.private.calendarBridgeUid='stolen');
  await assert.rejects(f.make().inspect(),/ownership marker mismatch/);
  assert.equal(f.appends,0);
 }
 {
  const f=setup();
  f.changeHistory(h=>{h.entries.shift1.state='pending';h.entries.shift1.requested={
    summary:'ER Shift',start:'2027-01-01T12:00:00Z',end:'2027-01-01T20:00:00Z'};
    return h;});
  await assert.rejects(f.make().inspect(),/Pending operations/);
 }
 {
  const f=setup();
  f.alterCalendar(e=>e.splice(0,2));
  await assert.rejects(f.make().inspect(),/Cannot establish continuity/);
 }
 {
  const f=setup();
  f.changeHistory(h=>{h.calendarId='someone-else';return h;});
  await assert.rejects(f.make().inspect(),/wrong-calendar|does not match/);
 }
 const html=fs.readFileSync('popup.html','utf8');
 const ui=fs.readFileSync('sync-device-handover-ui.js','utf8');
 const logic=fs.readFileSync('sync-device-handover.js','utf8');
 assert.match(html,/deviceHandoverReviewButton/);
 assert.match(html,/deviceHandoverTransferButton\"[^>]*disabled/);
 assert.match(html,/sync-device-handover\.js/);
 assert.match(html,/sync-device-handover-ui\.js/);
 assert.ok(html.indexOf('sync-device-handover.js')<html.indexOf('sync-device-handover-ui.js'));
 assert.match(ui,/confirmation:'TRANSFER DEVICE OWNERSHIP'/);
 assert.doesNotMatch(logic,/insertGroup|insertOnce|method:\s*['"]POST|fetch\s*\(/);
 console.log('PASS: device handover fail-closed tests and safe UI wiring');
})().catch(e=>{console.error(e);process.exitCode=1;});
