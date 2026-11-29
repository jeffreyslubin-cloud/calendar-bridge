// Checkpoint regression tests simulate a fresh Chrome popup with the same
// local storage, plus Drive mutations and competing forks.
const assert=require('assert');
const J=require('../history-journal.js');
const D=require('../drive-journal.js');
const history={version:1,accountId:'acct',calendarId:'work',entries:{}};
const files=[];
let parent=null;
for(let i=0;i<45;i++) {
  const id='history-'+i;
  files.push({id,name:D.PREFIX+String(i).padStart(7,'0')+'-test.json',
    data:J.snapshot(i,parent,history,'2026-11-28T12:00:00.000Z'),
    md5:'md5-'+i});
  parent=id;
}
let reads=0,listing=0,posts=0;
let cache={};
const storage={
  async get(key){return {[key]:cache[key]};},
  async set(value){cache={...cache,...value};}
};
const response=x=>({ok:true,status:200,json:async()=>x});
const fake=async(url,opts)=>{
  assert.strictEqual(opts.headers.Authorization,'Bearer token');
  if(opts.method==='POST') {
    posts++;
    const parts=opts.body.split('\r\n\r\n');
    const metadata=JSON.parse(parts[1].split('\r\n--')[0]);
    const payload=JSON.parse(parts[2].split('\r\n--')[0]);
    const id='history-'+files.length;
    files.push({id,name:metadata.name,data:payload,md5:'md5-'+files.length});
    return response({id});
  }
  if(url.includes('alt=media')) {
    reads++;
    const id=decodeURIComponent(url.split('/files/')[1].split('?')[0]);
    return response(files.find(f=>f.id===id).data);
  }
  listing++;
  return response({files:files.map(f=>({
    id:f.id,name:f.name,modifiedTime:'2026-11-28T12:00:00.000Z',
    md5Checksum:f.md5,size:'500'
  }))});
};
const store=()=>D.makeStore(fake,'token',J,()=> 'uuid'+(files.length+1),
  {checkpointStorage:storage});
(async()=>{
  let a=await store().read('acct','work');
  assert.strictEqual(a.head.fileId,'history-44');
  assert.strictEqual(reads,45);
  assert.strictEqual(Object.keys(cache).length,1);
  console.log('✓ initial run fully verifies 45 Drive snapshots and persists compact checkpoint');

  // New store instance corresponds to a freshly opened browser popup.
  a=await store().read('acct','work');
  assert.strictEqual(a.head.fileId,'history-44');
  assert.strictEqual(reads,45,'no historical media reads across popup sessions');
  assert.strictEqual(listing,2,'each popup must still scan authoritative metadata');
  console.log('✓ reopened popup requires zero snapshot media GETs with unchanged metadata');

  const writer=store();
  const appended=await writer.append('history-44',history,'acct','work');
  assert.strictEqual(appended.generation,45);
  assert.strictEqual(reads,46,'only the new snapshot fetched after append');
  const verified=await store().read('acct','work');
  assert.strictEqual(verified.head.fileId,appended.fileId);
  assert.strictEqual(reads,46);
  console.log('✓ append rechecks head and persists checkpoint, new popup trusts verified prefix');

  files[7].md5='changed-md5';
  await assert.rejects(store().read('acct','work'),/immutable history snapshot changed/);
  assert.strictEqual(reads,46,'changed verified history must halt before media reads');
  console.log('✓ altered historical fingerprint fails closed before any writes');
  files[7].md5='md5-7';

  const fork=J.snapshot(45,'history-44',history,'2026-11-28T12:00:00.000Z');
  files.push({id:'fork',name:D.PREFIX+'0000045-fork.json',
    data:fork,md5:'md5-fork'});
  await assert.rejects(store().read('acct','work'),/Concurrent/);
  assert.strictEqual(posts,1);
  console.log('✓ competing history branches still block all writes');
  console.log('All persistent Drive checkpoint tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
