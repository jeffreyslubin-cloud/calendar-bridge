// Slice 5: isolated Google Calendar multipart batch POST adapter.
// Not loaded by the extension. Call ONLY after durable pending intents have
// been verified. A reported success still requires GET-by-ID and Drive commit.
// No automatic retry for ANY result, including 409/429/5xx/network failures.
(function(root){
'use strict';
const shape=typeof module!=='undefined'&&module.exports?
 require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
const URL='https://www.googleapis.com/batch/calendar/v3';
const ID=/^cb[0-9a-v]{52}$/;
function validEvent(e,uid,id){
 if(!e||e.id!==id||!ID.test(e.id)||!e.summary||
    !shape.normalizeGoogleField(e.start)||
    !shape.normalizeGoogleField(e.end)||
    Boolean(e.start?.date)!==Boolean(e.end?.date)||
    e.extendedProperties?.private?.calendarBridge!=='v1'||
    e.extendedProperties.private.calendarBridgeUid!==uid)
   throw Error('Invalid or mismatched bulk creation payload');
}
function parseBoundary(contentType){
 const match=/^multipart\/mixed\s*;\s*boundary=(?:"([^"]+)"|([a-zA-Z0-9_.-]+))(?:\s*;.*)?$/i.exec(
   String(contentType||'').trim());
 const value=match?.[1]||match?.[2];
 if(!value||value.length>70||!/^[-a-zA-Z0-9_.]+$/.test(value))
   throw Error('Invalid batch response boundary');
 return value;
}
function headersOf(text){
 const headers=new Map();
 for(const line of text.split(/\r?\n/)){
   const m=/^([a-z0-9-]+):\s*(.*)$/i.exec(line);
   if(m)headers.set(m[1].toLowerCase(),m[2].trim());
 }
 return headers;
}
function parseResponse(responseText,contentType,count){
 const boundary=parseBoundary(contentType);
 const raw=String(responseText);
 const segments=raw.split('--'+boundary);
 const parts=new Map();
 let closing=false;
 for(let i=1;i<segments.length;i++){
   const piece=segments[i];
   if(piece.startsWith('--')){closing=true;break;}
   const trimmed=piece.replace(/^\r?\n/,'').replace(/\r?\n$/,'');
   const outerBreak=trimmed.search(/\r?\n\r?\n/);
   if(outerBreak<0)throw Error('Malformed batch part headers');
   const outerHeaders=headersOf(trimmed.slice(0,outerBreak));
   if(!/^application\/http\b/i.test(outerHeaders.get('content-type')||''))
     throw Error('Batch part is not HTTP');
   const contentId=outerHeaders.get('content-id')||'';
   const idMatch=/^<?response-cb-item-(\d+)>?$/i.exec(contentId);
   if(!idMatch)throw Error('Missing response content ID');
   const index=Number(idMatch[1]);
   if(index<0||index>=count||parts.has(index))
     throw Error('Duplicate or unexpected batch response ID');
   const inner=trimmed.slice(outerBreak).replace(/^\r?\n\r?\n/,'');
   const first=inner.match(/^HTTP\/1\.[01] (\d{3})[^\r\n]*(?:\r?\n|$)/i);
   if(!first)throw Error('Malformed nested batch HTTP response');
   const status=Number(first[1]);
   const rest=inner.slice(first[0].length);
   const bodyStart=rest.search(/\r?\n\r?\n/);
   if(bodyStart<0)throw Error('Malformed nested batch body');
   const sep=rest.match(/\r?\n\r?\n/);
   const nestedHeaders=headersOf(rest.slice(0,bodyStart));
   const payload=rest.slice(bodyStart+sep[0].length).trim();
   let json=null;
   if(payload){try{json=JSON.parse(payload);}catch{/* unknown outcome */}}
   parts.set(index,{status,json,headers:nestedHeaders});
 }
 if(!closing||parts.size!==count)
   throw Error('Incomplete multipart batch response');
 return Array.from({length:count},(_,i)=>parts.get(i));
}
function makeWriter(fetchImpl,token,calendarId,randomId=()=>root.crypto.randomUUID()){
 if(typeof fetchImpl!=='function'||!token||!calendarId||
    calendarId==='primary'||typeof randomId!=='function')
   throw Error('Invalid bulk writer dependencies');
 async function insertGroup({pending,events,verifiedHeadId}={}){
   if(!verifiedHeadId||!Array.isArray(pending)||!Array.isArray(events)||
      pending.length<1||pending.length>10||pending.length!==events.length)
     throw Error('Verified pending group of 1–10 events required');
   const ids=new Set(),uids=new Set();
   for(let i=0;i<events.length;i++){
     const p=pending[i],event=events[i];
     if(!p||typeof p.uid!=='string'||!p.uid||
        !p.googleId||ids.has(p.googleId)||uids.has(p.uid))
       throw Error('Duplicate or invalid pending identity');
     validEvent(event,p.uid,p.googleId);
     ids.add(p.googleId);uids.add(p.uid);
   }
   const nonce=randomId();
   if(typeof nonce!=='string'||!/^[a-zA-Z0-9-]{8,64}$/.test(nonce))
     throw Error('Invalid batch nonce');
   const boundary='calendar_bridge_'+nonce;
   const path='/calendar/v3/calendars/'+encodeURIComponent(calendarId)+
     '/events?sendUpdates=none';
   const body=events.map((event,i)=>
     '--'+boundary+'\r\nContent-Type: application/http\r\n'+
     'Content-ID: <cb-item-'+i+'>\r\n\r\n'+
     'POST '+path+' HTTP/1.1\r\n'+
     'Content-Type: application/json; charset=UTF-8\r\n\r\n'+
     JSON.stringify(event)+'\r\n').join('')+'--'+boundary+'--\r\n';
   // One network attempt, regardless of the outcome. A server may have
   // processed some parts even when the outer request fails.
   let response;
   try{
     response=await fetchImpl(URL,{method:'POST',cache:'no-store',
       headers:{Authorization:'Bearer '+token,
         'Content-Type':'multipart/mixed; boundary='+boundary},body});
   }catch{
     return {state:'unconfirmed',results:pending.map(p=>({
       uid:p.uid,googleId:p.googleId,state:'unknown-outcome',reason:'network-error'}))};
   }
   const unknown=reason=>({state:'unconfirmed',results:pending.map(p=>({
     uid:p.uid,googleId:p.googleId,state:'unknown-outcome',reason}))});
   if(!response||!response.ok)return unknown('batch-http-'+(response?.status||'no-response'));
   let items;
   try{
     items=parseResponse(await response.text(),
       response.headers?.get?.('content-type'),pending.length);
   }catch{return unknown('malformed-batch-response');}
   const results=items.map((item,i)=>{
     const p=pending[i];
     if(item.status>=200&&item.status<300&&item.json?.id===p.googleId)
       return {uid:p.uid,googleId:p.googleId,state:'insert-reported-success'};
     const rateLimited=item.status===429||item.status===403&&
       /ratelimitexceeded|userratelimitexceeded|quotaexceeded/i.test(
         JSON.stringify(item.json||{}));
     return {uid:p.uid,googleId:p.googleId,state:'unknown-outcome',
       reason:rateLimited?'rate-limit-reconcile':
         item.status===409?'conflict-409':
         'part-http-'+item.status};
   });
   return {state:results.every(x=>x.state==='insert-reported-success')?
     'reported-success':'unconfirmed',results};
 }
 return {insertGroup};
}
const api={makeWriter,parseResponse};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkInsert=api;
})(typeof window!=='undefined'?window:globalThis);
