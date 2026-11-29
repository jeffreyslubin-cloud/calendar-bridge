// Read-only bulk preparation. Reuses the proven single-event planner rather
// than creating a second identity-matching algorithm.
// The returned plan is NOT approval to write to Google or Drive.
(function(root){
'use strict';
const planner=typeof module!=='undefined'&&module.exports?
  require('./sync-planner.js'):root.CalendarBridgeSync;
const eventShape=typeof module!=='undefined'&&module.exports?
  require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
const eventView=typeof module!=='undefined'&&module.exports?
  require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
function prepare({outlook,googleEvents,history,calendarId,
                 completeOutlook,completeGoogle}={}){
 if(!calendarId||calendarId==='primary')
   throw Error('Resolved destination calendar ID required');
 if(completeOutlook!==true||completeGoogle!==true)
   throw Error('Complete Outlook and Google scans required');
 if(!Array.isArray(outlook)||!Array.isArray(googleEvents))
   throw Error('Both event lists are required');
 planner.validateHistory(history,calendarId);
 const seen=new Set();
 for(const e of outlook){
   eventShape.kind(e);
   if(seen.has(e.uid))throw Error('Duplicate Outlook UID; bulk plan blocked');
   seen.add(e.uid);
 }
 eventView.noActiveRecurrences(googleEvents);
 const active=eventView.active(googleEvents);
 const plan=planner.plan(outlook,active,history,{
   calendarId,completeOutlook:true,completeGoogle:true
 });
 const pending=Object.entries(history.entries).filter(([,e])=>
   e.state==='pending'||e.state==='update-pending').map(([uid])=>uid);
 const mapped=new Set(Object.values(history.entries)
   .map(e=>e.googleId).filter(Boolean));
 const unknownBridge=active.filter(e=>!mapped.has(e.id)&&
   e.extendedProperties?.private?.calendarBridge==='v1').map(e=>e.id);
 // Ambiguous/adopt proposals cannot authorize creation. A missing mapping
 // cannot be interpreted as a new Outlook event. Pending blocks the WHOLE batch,
 // even when the affected UID lies outside the export window.
 const blockers=[];
 if(pending.length)blockers.push('pending-history');
 if(plan.counts.ambiguous)blockers.push('ambiguous-identity');
 if(plan.counts.adopt)blockers.push('unapproved-adoption');
 if(unknownBridge.length)blockers.push('unmapped-bridge-event');
 const byUid=new Map(outlook.map(e=>[e.uid,e]));
 const newEvents=plan.actions.add.map(({uid})=>byUid.get(uid));
 if(newEvents.some(e=>!e))throw Error('Planner proposed an unknown UID');
 const counts={...plan.counts,pendingHistory:pending.length,
   unknownBridge:unknownBridge.length,scannedOutlook:outlook.length,
   scannedGoogle:active.length};
 return {
   calendarId,ready:blockers.length===0,blockers,counts,
   // All returned arrays are informational and do not authorize writes.
   newEvents:newEvents.map(e=>({
     uid:e.uid,summary:e.summary,location:e.location||'',
     start:e.start,end:e.end
   })),
   existing:plan.actions.unchanged.map(x=>x.uid),
   updates:plan.actions.updateCandidate.map(x=>x.uid),
   conflicts:plan.actions.conflict.map(x=>x.uid),
   missing:plan.actions.verifyMissing.map(x=>x.uid),
   excluded:plan.actions.excluded.map(x=>x.uid),
   adoption:plan.actions.adopt.map(x=>x.uid),
   ambiguous:plan.actions.ambiguous.map(x=>x.uid),
   pending,unknownBridge
 };
}
const api={prepare};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeBulkPlanner=api;
})(typeof window!=='undefined'?window:globalThis);
