// Routine synchronization inspection: READ ONLY.
// Imports completed earlier may exceed the moving Outlook export window.
// History-only entries are never interpreted as deletion: source window
// absence and explicit Google event deletion are different things.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
  require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
const shape=typeof module!=='undefined'&&module.exports?
  require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
function makeReview({outlookPreview,parseICS,captureGoogle,store,journal,
  planner,accountId,calendarId,deviceId}){
  if(!outlookPreview||!parseICS||!captureGoogle||!store||!journal||
    !planner||!accountId||!calendarId||calendarId==='primary'||!deviceId)
    throw Error('Missing routine sync inspection dependencies');
  async function inspect(){
    const response=await outlookPreview();
    if(response?.success!==true||response.delivery!=='preview'||
       response.skippedCount!==0||typeof response.ics!=='string'||
       !Number.isSafeInteger(response.eventCount)||response.eventCount<1)
       throw Error('Outlook extraction incomplete');
    const outlook=parseICS(response.ics);
    if(!Array.isArray(outlook)||outlook.length!==response.eventCount)
       throw Error('Outlook event count does not match scan');
    const seen=new Set();
    for(const e of outlook){
       shape.kind(e);
       if(seen.has(e.uid))throw Error('Duplicate Outlook identity');
       seen.add(e.uid);
    }
    const google=await captureGoogle(calendarId);
    if(google?.calendar?.id!==calendarId||
       !['owner','writer'].includes(google.calendar.accessRole)||
       !Array.isArray(google.backup?.events)||
       google.backup.events.length!==google.eventCount)
       throw Error('Incomplete or wrong Google destination scan');
    eventView.noActiveRecurrences(google.backup.events);
    const current=eventView.active(google.backup.events);
    const activeGoogle={...google,eventCount:current.length,
      backup:{...google.backup,events:current}};
    const state=await store.read(accountId,calendarId);
    if(state?.state!=='loaded'||!state.head?.fileId||!state.history)
       throw Error('Initialized history is missing');
    journal.validHistory(state.history);
    planner.validateHistory(state.history,calendarId);
    if(state.history.accountId!==accountId||
       state.history.calendarId!==calendarId||
       state.history.writerDeviceId!==deviceId)
       throw Error('Wrong history account, calendar, or browser installation');
    const plan=planner.plan(outlook,activeGoogle.backup.events,state.history,{
       calendarId,completeOutlook:true,completeGoogle:true
    });
    const historyOnly=Object.keys(state.history.entries).filter(uid=>!seen.has(uid));
    const active=Object.values(state.history.entries).filter(e=>e.state==='active');
    const excluded=Object.values(state.history.entries).filter(e=>e.state==='excluded');
    const pending=Object.values(state.history.entries).filter(e=>
      e.state==='pending'||e.state==='update-pending');
    const accounted=new Set([...active,...excluded,...pending]
      .filter(e=>e.googleId).map(e=>e.googleId));
    const unmapped=activeGoogle.backup.events.filter(e=>!accounted.has(e.id));
    return {mode:'read-only',writesEnabled:false,
      calendarName:google.calendar.summary,
      scannedOutlook:outlook.length,scannedGoogle:activeGoogle.eventCount,
      totalHistory:Object.keys(state.history.entries).length,
      historyOnly:historyOnly.length,unmappedGoogle:unmapped.length,
      active:active.length,excluded:excluded.length,pending:pending.length,
      new:plan.counts.add,unchanged:plan.counts.unchanged,
      sourceUpdates:plan.counts.updateCandidate,
      googleEdits:plan.counts.conflict,
      missingMapped:plan.counts.verifyMissing,
      adoptionCandidates:plan.counts.adopt,
      ambiguous:plan.counts.ambiguous,
      allDay:outlook.filter(e=>shape.kind(e)==='all-day').length,
      headId:state.head.fileId};
  }
  return {inspect};
}
const api={makeReview};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeRoutineReview=api;
})(typeof window!=='undefined'?window:globalThis);
