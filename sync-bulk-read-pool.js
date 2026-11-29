// Ordered bounded read-only work pool. Calendar Bridge uses at most three
// concurrent GET-by-ID requests to avoid serial network latency while keeping
// write operations strictly sequential and protected by durable intent.
(function(root){
'use strict';
async function map(items,worker,limit=3){
 if(!Array.isArray(items)||typeof worker!=='function'||
    !Number.isSafeInteger(limit)||limit<1||limit>3)
   throw Error('Invalid bounded read pool');
 const output=new Array(items.length);
 let cursor=0;
 async function consume(){
   while(cursor<items.length){
     const i=cursor++;
     // Promise.all rejects once a worker fails; the other GET-only workers
     // may finish, but no network write is issued by this helper.
     output[i]=await worker(items[i],i);
   }
 }
 await Promise.all(Array.from({length:Math.min(limit,items.length)},consume));
 return output;
}
const api={map};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkReadPool=api;
})(typeof window!=='undefined'?window:globalThis);
