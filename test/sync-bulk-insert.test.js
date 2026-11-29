'use strict';
const assert=require('node:assert/strict');
const Bulk=require('../sync-bulk-insert.js');
const fs=require('node:fs');
const calendarId='user@example.com';
const id=i=>'cb'+i.toString(32).padStart(52,'0');
const pending=n=>Array.from({length:n},(_,i)=>({uid:'shift-'+i,googleId:id(i)}));
const payload=p=>({id:p.googleId,summary:'ER shift',location:'Hershey',
 start:{dateTime:'2027-03-01T12:00:00.000Z'},
 end:{dateTime:'2027-03-01T20:00:00.000Z'},
 extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:p.uid}}});
const response=(items,b='response_test_boundary')=>{
 const data=items.map((x,i)=>
   '--'+b+'\r\nContent-Type: application/http\r\n'+
   'Content-ID: <response-cb-item-'+i+'>\r\n\r\n'+
   'HTTP/1.1 '+x.status+' OK\r\nContent-Type: application/json\r\n\r\n'+
   JSON.stringify(x.body||{})+'\r\n').join('')+'--'+b+'--\r\n';
 return {ok:true,status:200,headers:{get:k=>k==='content-type'?
   'multipart/mixed; boundary='+b:null},async text(){return data;}};
};
const request={pending:pending(10),events:pending(10).map(payload),
 verifiedHeadId:'durable-drive-head'};
(async()=>{
 let calls=0;
 const writer=Bulk.makeWriter(async(url,init)=>{
  calls++;
  assert.equal(url,'https://www.googleapis.com/batch/calendar/v3');
  assert.equal(init.method,'POST');
  assert.equal(init.cache,'no-store');
  assert.match(init.headers['Content-Type'],/^multipart\/mixed; boundary=calendar_bridge_/);
  assert.equal((init.body.match(/Content-ID: <cb-item-/g)||[]).length,10);
  assert.equal((init.body.match(/POST \/calendar\/v3\/calendars\/user%40example.com\/events\?sendUpdates=none/g)||[]).length,10);
  assert.equal((init.body.match(/"calendarBridge":"v1"/g)||[]).length,10);
  return response(request.pending.map(p=>({status:200,body:{id:p.googleId}})));
 },'token',calendarId,()=> 'abcdefgh-1234');
 const result=await writer.insertGroup(request);
 assert.equal(calls,1);
 assert.equal(result.state,'reported-success');
 assert.equal(result.results.length,10);
 assert.equal(result.results.filter(x=>x.state==='insert-reported-success').length,10);
 assert.equal(result.results[0].googleId,id(0));
 console.log('✓ ten deterministic POSTs in one multipart request, successes remain unverified');
 const mixed=Bulk.makeWriter(async()=>response([
  {status:200,body:{id:id(0)}},{status:429},{status:409},
  {status:500},{status:200,body:{id:'wrong-id'}},
  {status:403,body:{error:{errors:[{reason:'userRateLimitExceeded'}]}}},
 ]),'token',calendarId,()=> 'abcdefgh-1234');
 const req={pending:pending(6),events:pending(6).map(payload),verifiedHeadId:'h'};
 const mr=await mixed.insertGroup(req);
 assert.equal(mr.state,'unconfirmed');
 assert.deepEqual(mr.results.map(x=>x.state),[
  'insert-reported-success','unknown-outcome','unknown-outcome',
  'unknown-outcome','unknown-outcome','unknown-outcome']);
 assert.equal(mr.results[1].reason,'rate-limit-reconcile');
 assert.equal(mr.results[2].reason,'conflict-409');
 assert.equal(mr.results[5].reason,'rate-limit-reconcile');
 console.log('✓ per-part failures, mismatched IDs and rate limits never retry blindly');
 for(const errorMode of ['throw','outer','malformed']){
  let n=0;
  const network=Bulk.makeWriter(async()=>{
   n++;
   if(errorMode==='throw')throw Error('network');
   if(errorMode==='outer')return {ok:false,status:503};
   return {ok:true,status:200,headers:{get:()=>null},text:async()=>''};
  },'token',calendarId,()=> 'abcdefgh-1234');
  const out=await network.insertGroup(req);
  assert.equal(n,1);
  assert.equal(out.results.length,6);
  assert.ok(out.results.every(x=>x.state==='unknown-outcome'));
 }
 console.log('✓ uncertain outer response leaves every event for independent reconciliation');
 {
  const b='parts_test';
  const good=response([{status:200,body:{id:id(0)}},{status:200,body:{id:id(1)}}],b);
  const text=await good.text();
  assert.equal(Bulk.parseResponse(text,'multipart/mixed; boundary='+b,2).length,2);
  assert.throws(()=>Bulk.parseResponse(text.replace('response-cb-item-1','response-cb-item-0'),
     'multipart/mixed; boundary='+b,2),/Duplicate/);
  assert.throws(()=>Bulk.parseResponse(text.replace('--parts_test--',''),
     'multipart/mixed; boundary='+b,2),/Incomplete/);
  assert.throws(()=>Bulk.parseResponse(text,'application/json',2),/boundary/);
 }
 console.log('✓ multipart parser rejects duplicated, missing and malformed response parts');
 {
  let posts=0;
  const invalid=Bulk.makeWriter(async()=>{posts++;return response([]);},
    'token',calendarId,()=> 'abcdefgh-1234');
  await assert.rejects(invalid.insertGroup({...request,verifiedHeadId:''}),/Verified pending/);
  await assert.rejects(invalid.insertGroup({...request,pending:[...request.pending,request.pending[0]]}),/Verified pending/);
  await assert.rejects(invalid.insertGroup({pending:[request.pending[0],request.pending[0]],
    events:[request.events[0],request.events[0]],verifiedHeadId:'head'}),/Duplicate/);
  await assert.rejects(invalid.insertGroup({pending:[request.pending[0]],
    events:[{...request.events[0],id:'wrong'}],verifiedHeadId:'head'}),/mismatched/);
  await assert.rejects(invalid.insertGroup({pending:[request.pending[0]],
    events:[{...request.events[0],extendedProperties:{private:{
      calendarBridge:'v1',calendarBridgeUid:'different'}}}],verifiedHeadId:'head'}),/mismatched/);
  await assert.rejects(invalid.insertGroup({pending:[request.pending[0]],
    events:[{...request.events[0],start:{date:'2027-03-01'}}],verifiedHeadId:'head'}),/mismatched/);
  assert.equal(posts,0,'invalid payloads must fail before network');
 }
 const source=fs.readFileSync('sync-bulk-insert.js','utf8');
 assert.doesNotMatch(source,/setTimeout|\.retry\(|\.insertOnce\(|method:['"]PATCH|method:['"]DELETE/);
 console.log('All bounded batch-insert adapter tests passed');
})().catch(err=>{console.error(err);process.exitCode=1});
