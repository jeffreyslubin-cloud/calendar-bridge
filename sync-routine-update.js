// Review and explicitly approve ONE changed Outlook appointment.
// Never patches a Google event that differs from the last-synced baseline.
// The full destination is re-backed-up at decision time; no automatic updates.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
 require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
const shape=typeof module!=='undefined'&&module.exports?
 require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
function makeUpdate({accountId,calendarId,deviceId,planner,journal,store,
 backupTool,outlookPreview,parseICS,captureGoogle,writeGate,transactionFactory}) {
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
    !planner||!journal||!store||!backupTool||
    typeof backupTool.verify!=='function'||
    typeof outlookPreview!=='function'||typeof parseICS!=='function'||
    typeof captureGoogle!=='function'||!writeGate||
    typeof transactionFactory!=='function')
    throw Error('Missing update review prerequisites');
 async function source(){
   const r=await outlookPreview();
   if(r?.success!==true||r.delivery!=='preview'||r.skippedCount!==0||
      !Number.isSafeInteger(r.eventCount)||r.eventCount<1)
      throw Error('Outlook scan incomplete');
   const e=parseICS(r.ics);
   if(e.length!==r.eventCount||new Set(e.map(x=>x.uid)).size!==e.length)
      throw Error('Outlook event identity or count mismatch');
   for(const x of e)shape.kind(x);
   return e;
 }
 async function destination(){
   const g=await captureGoogle(calendarId);
   if(g?.calendar?.id!==calendarId||
      !['owner','writer'].includes(g.calendar.accessRole)||
      g.backup?.calendar?.id!==calendarId||
      !Array.isArray(g.backup.events)||
      g.backup.events.length!==g.eventCount||
      !/^[a-f0-9]{64}$/.test(g.sha256||'')||
      g.backup.checksum?.value!==g.sha256)
      throw Error('Incomplete Google destination backup');
   await backupTool.verify(g.backup);
   eventView.noActiveRecurrences(g.backup.events);
   const active=eventView.active(g.backup.events);
   return {...g,eventCount:active.length,
     backup:{...g.backup,events:active}};
 }
 async function history(){
   const state=await store.read(accountId,calendarId);
   if(state?.state!=='loaded'||!state.head?.fileId||!state.history)
      throw Error('Missing durable history');
   journal.validHistory(state.history);
   planner.validateHistory(state.history,calendarId);
   if(state.history.accountId!==accountId||
      state.history.calendarId!==calendarId||
      state.history.writerDeviceId!==deviceId)
      throw Error('History ownership mismatch');
   return state;
 }
 function choices(events,g,s){
   const plan=planner.plan(events,g.backup.events,s.history,{
      calendarId,completeOutlook:true,completeGoogle:true});
   if(plan.counts.ambiguous>0||plan.counts.adopt>0)
      throw Error('Ambiguous identity or adoption requires separate review');
   return plan.actions.updateCandidate;
 }
 async function inspect(){
   const events=await source(),g=await destination(),s=await history();
   const candidates=choices(events,g,s);
   const first=candidates[0];
   const event=first&&events.find(e=>e.uid===first.uid);
   const prior=first&&s.history.entries[first.uid];
   return {calendarName:g.calendar.summary,
     pendingUpdates:candidates.length,
     googleEditsPreserved:planner.plan(events,g.backup.events,s.history,{
       calendarId,completeOutlook:true,completeGoogle:true}).counts.conflict,
     selected:event?{...event}:null,
     before:prior?{...prior.lastSynced}:null,
     headId:s.head.fileId};
 }
 async function run({review,approved}){
   if(approved!==true||!review?.selected?.uid||!review?.headId)
      throw Error('Explicitly approved Outlook update required');
   const events=await source(),g=await destination(),s=await history();
   if(s.head.fileId!==review.headId)
      throw Error('History changed since update review');
   const selected=events.find(e=>e.uid===review.selected.uid);
   if(!selected||['summary','location','start','end'].some(k=>
      String(selected[k]||'')!==String(review.selected[k]||'')))
      throw Error('Outlook event changed since review');
   const proposed=choices(events,g,s);
   if(proposed.filter(e=>e.uid===selected.uid).length!==1)
      throw Error('Google event no longer eligible for safe update');
   const old=s.history.entries[selected.uid];
   if(!old||['summary','location','start','end'].some(k=>
      String(old.lastSynced?.[k]||'')!==String(review.before?.[k]||'')))
      throw Error('Original synchronized baseline changed');
   const authorization={
      schema:1,userApproved:true,accountId,calendarId,
      calendarName:g.calendar.summary,
      destination:{id:calendarId,summary:g.calendar.summary,
        accessRole:g.calendar.accessRole},
      backup:{verified:true,accountId,calendarId,
        backupId:'update-sha256:'+g.sha256,
        checksum:g.sha256,eventCount:g.eventCount},
      scan:{completeOutlook:true,completeGoogle:true,
        outlookCount:events.length,googleCount:g.eventCount}
   };
   writeGate.assertAuthorized(authorization,accountId,calendarId);
   return transactionFactory(authorization).update(selected,events,
       g.backup.events,{completeOutlook:true,completeGoogle:true});
 }
 return {inspect,run};
}
const api={makeUpdate};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeRoutineUpdate=api;
})(typeof window!=='undefined'?window:globalThis);
