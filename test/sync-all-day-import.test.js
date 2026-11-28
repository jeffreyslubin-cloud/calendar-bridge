const assert=require('assert');
const {webcrypto}=require('crypto');
const Shape=require('../sync-event-shape.js');
const Safety=require('../sync-create-safety.js');
const Intent=require('../sync-create-intent.js');
const Recovery=require('../sync-create-recovery.js');
const Journal=require('../history-journal.js');
const Insert=require('../sync-insert-isolated.js');
const source={uid:'outlook-holiday',summary:'Three-day event',
 location:'',start:'2026-12-24',end:'2026-12-27'};
(async()=>{
 assert.strictEqual(Shape.kind(source),'all-day');
 assert.strictEqual(Shape.kind({...source,end:'2026-12-25'}),'all-day');
 assert.throws(()=>Shape.kind({...source,end:'2026-12-24'}),/range/);
 assert.throws(()=>Shape.kind({...source,start:'2026-02-30'}),/range/);
 assert.throws(()=>Shape.kind({...source,end:'2026-12-27T00:00:00.000Z'}),/range/);
 assert.strictEqual(Shape.normalizeGoogleField({date:'2026-12-27'}),'2026-12-27');
 assert.strictEqual(Shape.normalizeGoogleField({date:'2026-02-30'}),null);
 const history={version:1,calendarId:'work',accountId:'acct',
   writerDeviceId:'device-X',entries:{}};
 const plan={actions:{add:[{uid:source.uid}]}};
 const prepared=await Safety.prepareAdd(source,history,{
   accountId:'acct',calendarId:'work',completeOutlook:true,
   completeGoogle:true,expectedHistoryFileId:'head0',
   plan,googleEvents:[],subtle:webcrypto.subtle
 });
 assert.deepStrictEqual(prepared.event.start,{date:'2026-12-24'});
 assert.deepStrictEqual(prepared.event.end,{date:'2026-12-27'});
 const pending=Intent.begin(history,source.uid,prepared.id,source,Journal.validHistory);
 assert.strictEqual(pending.entries[source.uid].state,'pending');
 const verified=Recovery.inspectRecoveredEvent(prepared.id,source,prepared.event);
 assert.strictEqual(verified.state,'safe-to-record-existing');
 const done=Intent.complete(pending,source.uid,prepared.id,verified,Journal.validHistory);
 assert.strictEqual(done.entries[source.uid].state,'active');
 assert.strictEqual(done.entries[source.uid].lastSynced.end,'2026-12-27');
 assert.strictEqual(Recovery.inspectRecoveredEvent(prepared.id,source,
   {...prepared.event,end:{date:'2026-12-28'}}).state,'blocked');
 let posts=0;
 const writer=Insert.makeWriter(async (url,opts)=>{
   posts++;assert.strictEqual(opts.method,'POST');
   const sent=JSON.parse(opts.body);
   assert.deepStrictEqual(sent.start,{date:'2026-12-24'});
   assert.deepStrictEqual(sent.end,{date:'2026-12-27'});
   return {ok:true,status:200,json:async()=>({id:sent.id})};
 },'fake-token','work');
 assert.strictEqual((await writer.insertOnce(prepared.event)).state,
   'insert-reported-success');
 assert.strictEqual(posts,1);
 await assert.rejects(writer.insertOnce({...prepared.event,
   end:{dateTime:'2026-12-27T00:00:00.000Z'}}),/Invalid creation payload/);
 assert.strictEqual(posts,1);
 console.log('✓ all-day and multi-day exclusive end ranges preserved');
 console.log('✓ pending intent, recovered event and final mapping match date-only fields');
 console.log('✓ invalid mixed/date-inaccurate payloads never reach POST');
 console.log('All all-day event import tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
