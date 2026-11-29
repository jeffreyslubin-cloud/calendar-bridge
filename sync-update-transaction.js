// Conservative single-event update transaction. NOT loaded into popup.
// Writes ONLY after explicit approval, verified full scans, and a durable
// update-pending history record. Any interruption requires GET-only recovery.
(function(root){
'use strict';
function makeTransaction({store,planner,journal,intent,recovery,reader,patcher,
 accountId,calendarId,deviceId,writeGate,authorization,runExclusive}) {
 if(!store||!planner||!journal||!intent||!recovery||!reader||!patcher||
    !accountId||!calendarId||calendarId==='primary'||!deviceId||
    !writeGate||typeof runExclusive!=='function')
    throw Error('Incomplete update transaction dependencies');
 async function load(){
    const s=await store.read(accountId,calendarId);
    if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
      throw Error('Sync history missing');
    journal.validHistory(s.history);
    planner.validateHistory(s.history,calendarId);
    if(s.history.accountId!==accountId||
       s.history.calendarId!==calendarId||
       s.history.writerDeviceId!==deviceId)
      throw Error('Wrong writer/account/calendar history');
    return s;
 }
 async function append(s,history) {
    const saved=await store.append(s.head.fileId,history,accountId,calendarId);
    const confirmed=await load();
    if(saved?.fileId!==confirmed.head.fileId)
       throw Error('Update history commit cannot be verified');
    return confirmed;
 }
 async function byId(id,source) {
    const response=await reader.getById(id);
    if(response?.state!=='found')return {state:'blocked',reason:'missing-event'};
    const checked=recovery.inspectRecoveredEvent(id,source,response.event);
    return {verified:checked,event:response.event};
 }
 async function finalize(state,source,id,verified){
    const updated=intent.complete(state.history,source.uid,id,
      verified,journal.validHistory);
    const saved=await append(state,updated);
    if(saved.history.entries[source.uid]?.state!=='active')
       throw Error('Final update mapping was not durably confirmed');
    return {state:'updated-and-mapped',headId:saved.head.fileId};
 }
 async function update(source,outlookEvents,googleEvents,scan) {
   return runExclusive(accountId,calendarId,async()=>{
     if(scan?.completeOutlook!==true||scan?.completeGoogle!==true||
        !Array.isArray(outlookEvents)||!Array.isArray(googleEvents)||
        outlookEvents.filter(e=>e.uid===source?.uid).length!==1)
       throw Error('Incomplete update scans');
     if(['summary','location','start','end'].some(k=>
       String(outlookEvents.find(e=>e.uid===source.uid)?.[k]||'')!==
       String(source[k]||'')))
       throw Error('Selected Outlook event changed');
     writeGate.assertAuthorized(authorization,accountId,calendarId);
     if(authorization.scan.outlookCount!==outlookEvents.length||
        authorization.scan.googleCount!==googleEvents.length)
       throw Error('Update authorization scan counts disagree');
     let s=await load();
     const plan=planner.plan(outlookEvents,googleEvents,s.history,{
       calendarId,completeOutlook:true,completeGoogle:true});
     if(plan.actions.updateCandidate.filter(e=>e.uid===source.uid).length!==1)
       throw Error('Update not permitted by three-way planner');
     const old=s.history.entries[source.uid];
     const id=old.googleId;
     const current=await byId(id,{uid:source.uid,...old.lastSynced});
     if(current.verified?.state!=='safe-to-record-existing'||
        typeof current.event?.etag!=='string'||!current.event.etag)
       throw Error('Google event differs from last synced baseline or lacks ETag');
     const etag=current.event.etag;
     // Record intent BEFORE patch, preserving the old baseline for recovery.
     const pending=intent.begin(s.history,source.uid,id,source,journal.validHistory);
     s=await append(s,pending);
     if(s.history.entries[source.uid]?.state!=='update-pending')
       throw Error('Update pending intent was not persisted');
     // Re-read after intent persistence; any intervening edit blocks PATCH.
     const before=await byId(id,{uid:source.uid,...old.lastSynced});
     if(before.verified?.state!=='safe-to-record-existing'||
        before.event?.etag!==etag)
       return {state:'pending-review',reason:'google-changed-before-patch'};
     const result=await patcher.patchOnce(id,etag,source);
     let after;
     try{after=await byId(id,source);}
     catch{return {state:'pending-review',reason:'read-after-update-failed'};}
     if(after.verified?.state==='safe-to-record-existing')
       return finalize(s,source,id,after.verified);
     return {state:'pending-review',reason:after.verified?.reason||
       result?.reason||'update-outcome-uncertain'};
   });
 }
 async function resumePending(uid) {
   return runExclusive(accountId,calendarId,async()=>{
     const s=await load();
     const e=s.history.entries[uid];
     if(e?.state!=='update-pending')
       throw Error('No pending update to review');
     const result=await byId(e.googleId,{uid,...e.requested});
     if(result.verified?.state==='safe-to-record-existing')
        return finalize(s,{uid,...e.requested},e.googleId,result.verified);
     return {state:'pending-review',
       reason:result.verified?.reason||result.reason||'unconfirmed-update'};
     // Never automatically re-PATCH in this recovery route.
   });
 }
 return {update,resumePending};
}
const api={makeTransaction};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeUpdateTransaction=api;
})(typeof window!=='undefined'?window:globalThis);
