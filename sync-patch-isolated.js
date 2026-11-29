// Single-shot Google Calendar PATCH with ETag precondition.
// Never retries after timeout, HTTP 412, or any uncertain response.
// Caller must commit durable update-pending history before calling.
(function(root){
'use strict';
const shape=typeof module!=='undefined'&&module.exports?
 require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
function makePatcher(fetchImpl,token,calendarId) {
 if(typeof fetchImpl!=='function'||!token||!calendarId||
    calendarId==='primary')
    throw Error('Invalid dedicated update destination');
 async function patchOnce(id,etag,source) {
   if(typeof id!=='string'||!/^cb[0-9a-v]{52}$/.test(id)||
      typeof etag!=='string'||!etag.trim()||
      typeof source?.uid!=='string')
      throw Error('Missing immutable update identity or Google ETag');
   shape.kind(source);
   const url='https://www.googleapis.com/calendar/v3/calendars/'+
      encodeURIComponent(calendarId)+'/events/'+encodeURIComponent(id)+
      '?sendUpdates=none';
   const body={summary:source.summary,location:source.location||'',
      start:shape.googleTimeField(source.start),
      end:shape.googleTimeField(source.end)};
   let response;
   try{
     response=await fetchImpl(url,{
       method:'PATCH',cache:'no-store',
       headers:{Authorization:'Bearer '+token,
         'Content-Type':'application/json','If-Match':etag},
       body:JSON.stringify(body)
     });
   }catch(e){
     return {state:'unknown-outcome',reason:'network-uncertain'};
   }
   if(!response)return {state:'unknown-outcome',reason:'missing-response'};
   if(response.status===412)return {state:'blocked',reason:'etag-changed-412'};
   if(!response.ok)
     return {state:'unknown-outcome',reason:'http-'+response.status};
   let result;
   try{result=await response.json();}
   catch{return {state:'unknown-outcome',reason:'malformed-response'};}
   if(result?.id!==id)
     return {state:'unknown-outcome',reason:'wrong-resource-confirmation'};
   return {state:'patch-reported-success',id};
 }
 return {patchOnce};
}
const api={makePatcher};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeIsolatedPatch=api;
})(typeof window!=='undefined'?window:globalThis);
