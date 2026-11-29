const assert=require('assert');
const Writer=require('../sync-patch-isolated.js');
const id='cb'+'0'.repeat(52);
const source={uid:'shift',summary:'Rescheduled',location:'ER',
 start:'2026-12-18T21:00:00.000Z',end:'2026-12-19T05:00:00.000Z'};
(async()=>{
 let code=200,calls=0;
 const patcher=Writer.makePatcher(async(url,options)=>{
   calls++;
   assert.strictEqual(options.method,'PATCH');
   assert.strictEqual(options.headers['If-Match'],'"revision-1"');
   assert.strictEqual(options.headers.Authorization,'Bearer token');
   assert(url.includes('sendUpdates=none'));
   const body=JSON.parse(options.body);
   assert.strictEqual(body.start.dateTime,source.start);
   assert.strictEqual(body.end.dateTime,source.end);
   assert.strictEqual(body.summary,source.summary);
   return {ok:code===200,status:code,json:async()=>({id})};
 },'token','work');
 assert.strictEqual((await patcher.patchOnce(id,'"revision-1"',source)).state,
  'patch-reported-success');
 code=412;
 assert.strictEqual((await patcher.patchOnce(id,'"revision-1"',source)).state,
   'blocked');
 code=500;
 assert.strictEqual((await patcher.patchOnce(id,'"revision-1"',source)).state,
   'unknown-outcome');
 assert.strictEqual(calls,3);
 await assert.rejects(patcher.patchOnce(id,'',source),/identity/);
 await assert.rejects(patcher.patchOnce('wrong','"revision-1"',source),/identity/);
 assert.strictEqual(calls,3);
 assert.throws(()=>Writer.makePatcher(()=>{},'token','primary'),/Invalid/);
 console.log('✓ conditional single PATCH; 412 and unknown HTTP outcomes never auto-retry');
 console.log('All isolated Google PATCH adapter tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
