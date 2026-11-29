// Pure pending-before-PATCH transaction. Never assumes a lost response means
// it is safe to resend; recovery uses authoritative GET only.
(function(root){
'use strict';
const shape=typeof module!=='undefined'&&module.exports?
 require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
const own=(o,k)=>Object.prototype.hasOwnProperty.call(o,k);
const clean=x=>String(x||'').trim().replace(/\s+/g,' ').toLowerCase();
function fields(e){
 if(!e||!e.uid)throw Error('Update requires Outlook event UID');
 shape.kind(e);
 return {summary:e.summary,location:e.location||'',start:e.start,end:e.end};
}
function equal(a,b){
 return !!a&&!!b&&['summary','location','start','end'].every(k=>
   k==='summary'||k==='location'?clean(a[k])===clean(b[k]):a[k]===b[k]);
}
function begin(history,uid,googleId,source,validator){
 validator(history);
 const existing=history.entries[uid];
 if(!uid||!googleId||existing?.state!=='active'||existing.googleId!==googleId||
    !existing.lastSynced||!source||source.uid!==uid)
    throw Error('No active verified mapping for update');
 const requested=fields(source);
 if(equal(existing.lastSynced,requested))
    throw Error('Source event has not changed');
 return {...history,entries:{...history.entries,[uid]:{
   state:'update-pending',googleId,
   before:{...existing.lastSynced},
   requested
 }}};
}
function complete(history,uid,googleId,verified,validator){
 validator(history);
 const pending=history.entries[uid];
 if(!pending||pending.state!=='update-pending'||pending.googleId!==googleId||
    !verified||verified.state!=='safe-to-record-existing'||
    verified.id!==googleId||!equal(pending.requested,verified.fields))
    throw Error('Update outcome not durably verified');
 return {...history,entries:{...history.entries,[uid]:{
   state:'active',googleId,lastSynced:{...pending.requested}
 }}};
}
const api={fields,equal,begin,complete};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeUpdateIntent=api;
})(typeof window!=='undefined'?window:globalThis);
