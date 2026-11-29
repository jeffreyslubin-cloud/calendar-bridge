const assert=require('assert');
const Review=require('../sync-routine-review.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const source=[
 {uid:'unchanged',summary:'ER shift',location:'',
  start:'2026-12-04T12:00:00.000Z',end:'2026-12-04T20:00:00.000Z'},
 {uid:'changed',summary:'ER shift NEW time',location:'',
  start:'2026-12-05T13:00:00.000Z',end:'2026-12-05T21:00:00.000Z'},
 {uid:'edit',summary:'Teach',location:'',
  start:'2026-12-06T12:00:00.000Z',end:'2026-12-06T20:00:00.000Z'},
 {uid:'new',summary:'Conference',location:'',
  start:'2026-12-07',end:'2026-12-09'}
];
const original={
 unchanged:source[0],
 changed:{...source[1],summary:'ER shift',start:'2026-12-05T12:00:00.000Z',
  end:'2026-12-05T20:00:00.000Z'},
 edit:source[2],
 old:{uid:'old',summary:'Aged out',start:'2026-11-10',end:'2026-11-11'}
};
const googleFor=(uid,event,override={})=>({
 id:'google-'+uid,summary:event.summary,location:event.location||'',
 start:event.start.includes('T')?{dateTime:event.start}:{date:event.start},
 end:event.end.includes('T')?{dateTime:event.end}:{date:event.end},...override
});
const google=[
 googleFor('unchanged',original.unchanged),
 googleFor('changed',original.changed),
 googleFor('edit',original.edit,{summary:'My corrected title'}),
 googleFor('old',original.old)
];
const record={version:1,accountId:'acct',calendarId:'work',
 writerDeviceId:'device-X',entries:Object.fromEntries(
 Object.entries(original).map(([uid,e])=>[uid,{
    state:'active',googleId:'google-'+uid,lastSynced:{
      summary:e.summary,location:e.location||'',start:e.start,end:e.end}
 }]))};
function make(opts={}){
 const parts={
  outlookPreview:async()=>({success:true,delivery:'preview',ics:'fixture',
   eventCount:source.length,skippedCount:0}),
  parseICS:()=>source,
  captureGoogle:async()=>({calendar:{id:'work',summary:'Work',accessRole:'owner'},
    backup:{events:google},eventCount:google.length}),
  store:{read:async()=>({state:'loaded',head:{fileId:'head'},history:record})},
  journal:Journal,planner:Planner,accountId:'acct',calendarId:'work',
  deviceId:'device-X',...opts};
 return Review.makeReview(parts);
}
(async()=>{
 const a=await make().inspect();
 assert.strictEqual(a.writesEnabled,false);
 assert.strictEqual(a.new,1);
 assert.strictEqual(a.unchanged,1);
 assert.strictEqual(a.sourceUpdates,1);
 assert.strictEqual(a.googleEdits,1);
 assert.strictEqual(a.historyOnly,1);
 assert.strictEqual(a.missingMapped,0);
 assert.strictEqual(a.active,4);
 assert.strictEqual(a.allDay,1);
 console.log('✓ detects new, source updates, manual edits, unchanged and window-aged events');
 await assert.rejects(make({captureGoogle:async()=>({
   calendar:{id:'primary',summary:'Wrong',accessRole:'owner'},
   backup:{events:google},eventCount:google.length})}).inspect(),/wrong/);
 await assert.rejects(make({outlookPreview:async()=>({
   success:true,delivery:'preview',ics:'fixture',eventCount:4,
   skippedCount:1})}).inspect(),/incomplete/);
 await assert.rejects(make({store:{read:async()=>({state:'loaded',
   head:{fileId:'head'},history:{...record,writerDeviceId:'another'}})}})
   .inspect(),/Wrong history/);
 console.log('✓ wrong calendar/owner and incomplete source fail closed');
 console.log('All routine synchronization review tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
