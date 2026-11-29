const assert=require('assert');
const Profiler=require('../sync-profiler.js');
(async()=>{
 let ticks=0;
 const profiler=Profiler.makeProfiler(()=>ticks);
 const target={async read(x){ticks+=25;return {x};},
   async append(){ticks+=60;throw Error('expected failure');}};
 const decorated=profiler.wrap(profiler.wrap(target,'read','history-read'),
   'append','history-append');
 assert.deepStrictEqual(await decorated.read(5),{x:5});
 await assert.rejects(decorated.append(),/expected failure/);
 assert.deepStrictEqual(profiler.report(),{
   elapsedMs:85,steps:[
     {stage:'history-read',count:1,ms:25,maxMs:25},
     {stage:'history-append',count:1,ms:60,maxMs:60}
   ]
 });
 assert(profiler.format().includes('Drive history reads: 0.03s / 1 call'));
 assert(!profiler.format().includes('expected failure'));
 profiler.reset();assert.strictEqual(profiler.report().steps.length,0);
 const observed=await profiler.measure('google',async()=>{ticks+=125;return 42;});
 assert.strictEqual(observed,42);
 assert.strictEqual(profiler.report().steps[0].ms,125);
 assert.throws(()=>profiler.record?.('event-private','secret')||Profiler.makeProfiler(5),/clock/);
 console.log('✓ timings measure fulfilled and rejected operations without changing results');
 console.log('✓ reports expose stage names, counts and milliseconds only');
 console.log('All routine sync profiler tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
