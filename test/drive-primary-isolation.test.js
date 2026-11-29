// Ensure primary-calendar journal isolation without accessing Google services.
const assert=require('node:assert/strict');
const Journal=require('../history-journal.js');
const Drive=require('../drive-journal.js');
const clone=x=>JSON.parse(JSON.stringify(x));
const files=[];
let serial=0;
const reply=data=>({ok:true,status:200,json:async()=>clone(data)});
const fetchMock=async(url,options)=>{
  if(options.method==='POST'){
    const chunks=options.body.split('\r\n\r\n');
    const meta=JSON.parse(chunks[1].split('\r\n--')[0]);
    const data=JSON.parse(chunks[2].split('\r\n--')[0]);
    const id='snapshot-'+(++serial);
    files.push({id,name:meta.name,data});
    return reply({id});
  }
  if(url.includes('alt=media')){
    const id=decodeURIComponent(url.match(/\/files\/([^?]+)/)[1]);
    const found=files.find(f=>f.id===id);
    assert.ok(found,'snapshot exists');
    return reply(found.data);
  }
  const query=new URL(url).searchParams.get('q')||'';
  const prefix=query.match(/name contains '([^']+)'/)?.[1];
  return reply({files:files.filter(f=>f.name.includes(prefix)).map(f=>({
    id:f.id,name:f.name
  }))});
};
const store=Drive.makeStore(fetchMock,'mock-token',Journal,()=>String(serial)+'random',
  {checkpointStorage:null});
const work={version:1,accountId:'account@example.com',calendarId:'work-id',entries:{}};
const primary={...work,calendarId:'account@example.com'};
(async()=>{
  assert.equal(Drive.prefixFor(work.accountId,work.calendarId),Drive.PREFIX);
  assert.equal(Drive.prefixFor(primary.accountId,primary.calendarId),Drive.PRIMARY_PREFIX);
  const w=await store.append(null,work,work.accountId,work.calendarId);
  assert.equal((await store.read(work.accountId,work.calendarId)).count,1);
  assert.equal((await store.read(primary.accountId,primary.calendarId)).state,'uninitialized');
  const p=await store.append(null,primary,primary.accountId,primary.calendarId);
  assert.equal((await store.read(primary.accountId,primary.calendarId)).head.fileId,p.fileId);
  assert.equal((await store.read(work.accountId,work.calendarId)).head.fileId,w.fileId);
  assert.equal(files.length,2);
  assert.ok(files[0].name.startsWith(Drive.PREFIX));
  assert.ok(files[1].name.startsWith(Drive.PRIMARY_PREFIX));
  console.log('Primary and Work Schedule have separate immutable history chains.');
})().catch(e=>{console.error(e);process.exitCode=1;});
