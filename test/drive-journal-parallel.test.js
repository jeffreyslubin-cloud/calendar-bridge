const assert=require('assert');
const J=require('../history-journal.js');
const D=require('../drive-journal.js');
const history={version:1,accountId:'acct',calendarId:'work',entries:{}};
const files=[];
let parent=null;
for(let i=0;i<40;i++){
 const id='head-'+i;
 files.push({id,name:D.PREFIX+String(i).padStart(7,'0')+'-mock.json',
   data:J.snapshot(i,parent,history,'2026-11-28T12:00:00.000Z')});
 parent=id;
}
let active=0,peak=0,media=0;
const response=data=>({ok:true,status:200,json:async()=>data});
const mock=async(url,options)=>{
 assert.strictEqual(options.method||'GET','GET');
 if(url.includes('?alt=media')){
   active++;media++;peak=Math.max(peak,active);
   const id=decodeURIComponent(url.match(/\/files\/([^?]+)/)[1]);
   await Promise.resolve();await Promise.resolve();
   active--;
   return response(files.find(x=>x.id===id).data);
 }
 return response({files:files.map(x=>({id:x.id,name:x.name,
   modifiedTime:'2026-11-28T12:00:00.000Z',
   md5Checksum:'md5-'+x.id,size:'500'}))});
};
(async()=>{
 const store=D.makeStore(mock,'token',J,()=> 'uuid');
 const a=await store.read('acct','work');
 assert.strictEqual(a.head.fileId,'head-39');
 assert.strictEqual(media,40);
 assert(peak>1,'snapshots must read concurrently');
 assert(peak<=8,'concurrency must be bounded');
 await store.read('acct','work');
 assert.strictEqual(media,40,'unchanged immutable snapshot fetches must be cached');
 console.log('✓ 40 snapshots loaded concurrently (maximum 8)');
 console.log('✓ verified immutable snapshots cached across reads');
 console.log('All parallel journal tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1;});
