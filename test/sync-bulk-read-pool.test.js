'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const Pool=require('../sync-bulk-read-pool.js');
(async()=>{
 let active=0,peak=0;
 const gates=[];
 const all=Array.from({length:10},(_,i)=>i);
 const results=Pool.map(all,async i=>{
   active++;peak=Math.max(peak,active);
   assert.ok(active<=3,'read concurrency must never exceed three');
   // Asynchronous microtask yield simulates overlapping GETs.
   await Promise.resolve();
   await Promise.resolve();
   active--;
   return 'event-'+i;
 });
 assert.deepEqual(await results,all.map(i=>'event-'+i));
 assert.equal(peak,3);
 assert.deepEqual(await Pool.map([],async()=>{throw Error('should not run');}),[]);
 await assert.rejects(Pool.map([1,2],async x=>{
   if(x===2)throw Error('GET failed');return x;
 }),/GET failed/);
 await assert.rejects(Pool.map([1],async x=>x,4),/Invalid bounded/);
 const engine=fs.readFileSync('sync-bulk-engine.js','utf8');
 const commit=fs.readFileSync('sync-bulk-commit.js','utf8');
 assert.match(engine,/reads\.map\(pending/);
 assert.match(commit,/reads\.map\(selected/);
 const pool=fs.readFileSync('sync-bulk-read-pool.js','utf8');
 assert.doesNotMatch(pool,/\bfetch\s*\(|\.insertOnce\(|\.insertGroup\(|\.append\s*\(/);
 console.log('PASS: bulk GET pool maintains original order, caps concurrency at three and propagates failures');
})().catch(e=>{console.error(e);process.exitCode=1});
