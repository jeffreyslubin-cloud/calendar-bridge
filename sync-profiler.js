// Local, opt-in-by-use performance measurements for routine Sync now.
// No credentials, appointment titles, IDs, URLs, or event data are recorded.
// Timings are in-memory and discarded when the popup closes.
(function(root){
'use strict';
function makeProfiler(clock=()=>root.performance?.now?.()??Date.now()){
 if(typeof clock!=='function')throw Error('Performance clock required');
 const steps=new Map();
 let started=clock();
 function record(name,elapsed){
   if(typeof name!=='string'||!/^[a-z][a-z0-9-]*$/.test(name))
     throw Error('Unexpected timing category');
   const ms=Math.max(0,Math.round(Number(elapsed)||0));
   const old=steps.get(name)||{count:0,ms:0,maxMs:0};
   steps.set(name,{count:old.count+1,ms:old.ms+ms,
     maxMs:Math.max(old.maxMs,ms)});
 }
 async function measure(name,run){
   const begin=clock();
   try{return await run();}
   finally{record(name,clock()-begin);}
 }
 function wrap(object,method,name){
   if(!object||typeof object[method]!=='function')
     throw Error('Performance adapter is incomplete');
   return {...object,[method]:(...args)=>measure(name,()=>object[method](...args))};
 }
 function reset(){steps.clear();started=clock();}
 function report(){
   const list=Array.from(steps.entries()).map(([stage,v])=>({
      stage,count:v.count,ms:v.ms,maxMs:v.maxMs
   }));
   return {elapsedMs:Math.max(0,Math.round(clock()-started)),steps:list};
 }
 function format(){
   const r=report();
   const names={
    'outlook':'Outlook export',
    'google':'Google full scans',
    'google-verify':'Google backup verification',
    'history-read':'Drive history reads',
    'history-append':'Drive history commits (including verification)',
    'calendar-lookup':'Google event lookups',
    'calendar-create':'Google event creation',
    'calendar-update':'Google event updates'
   };
   const parts=r.steps.map(s=>
     (names[s.stage]||s.stage)+': '+(s.ms/1000).toFixed(2)+
     's / '+s.count+' call'+(s.count===1?'':'s'));
   return 'Performance: '+(r.elapsedMs/1000).toFixed(2)+
     's total. '+(parts.length?parts.join('; ')+'.':
       'No measured operations.');
 }
 return {measure,wrap,report,format,reset};
}
const api={makeProfiler};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeSyncProfiler=api;
})(typeof window!=='undefined'?window:globalThis);
