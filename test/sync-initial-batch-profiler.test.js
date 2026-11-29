'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const ui=fs.readFileSync('sync-initial-batch-ui.js','utf8');
const profilerSource=fs.readFileSync('sync-profiler.js','utf8');
// This slice is instrumentation-only: the existing initial-import controller
// and transaction machinery must remain untouched.
assert.match(ui,/const profiler=window\.CalendarBridgeSyncProfiler\.makeProfiler\(\)/);
assert.match(ui,/profiler\.wrap\(profiler\.wrap\(rawStore,'read','history-read'\),\s*'append','history-append'\)/);
assert.match(ui,/profiler\.wrap\(rawBackup,'verify','google-verify'\)/);
assert.match(ui,/profiler\.measure\('outlook',outlookPreview\)/);
assert.match(ui,/profiler\.measure\('google',\(\)=>parts\.backupTool\.capture\(id\)\)/);
assert.match(ui,/getById','calendar-lookup'/);
assert.match(ui,/insertOnce','calendar-create'/);
assert.match(ui,/Existing appointments were not recreated\. '\+profiler\.format\(\)/);
assert.match(ui,/review the current history first\. '\+\s*profiler\.format\(\)/);
assert.match(ui,/review current history\. '\+\s*profiler\.format\(\)/);
assert.ok(!ui.includes('JSON.stringify(profiler.report())'), 'No raw event details in timing');
const profiler=require('../sync-profiler.js');
(async()=>{
 let now=0,reads=0;
 const p=profiler.makeProfiler(()=>now);
 const service=p.wrap({async read(){reads++;now+=37;return {ok:true};}},'read','history-read');
 assert.deepEqual(await service.read(),{ok:true});
 await assert.rejects(()=>p.measure('google',async()=>{now+=12;throw Error('expected');}),/expected/);
 assert.equal(reads,1);
 const steps=p.report().steps;
 assert.deepEqual(steps.map(x=>[x.stage,x.count,x.ms]),
   [['history-read',1,37],['google',1,12]]);
 assert.match(p.format(),/Drive history reads: 0\.04s \/ 1 call/);
 assert.match(p.format(),/Google full scans: 0\.01s \/ 1 call/);
 console.log('Initial bulk-import profiler wiring and failure accounting verified');
})().catch(e=>{console.error(e);process.exitCode=1;});
