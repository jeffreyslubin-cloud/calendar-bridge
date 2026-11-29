// Explicit first-run setup controller. This only writes a single Drive
// history ROOT snapshot; it has no Google Calendar event writing capability.
// Caller must supply a downloaded, independently verifiable empty-calendar
// backup and a complete, fresh Outlook preview.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
  require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
async function initialize({
 calendarId,accountId,backup,approved,sourceResponse,
 parseICS,backupTool,backupVerifier,captureLive,
 journal,store,deviceIdentity,lock,firstRun
}) {
 if(approved!==true||!calendarId||calendarId==='primary'||!accountId||
    !backup||typeof parseICS!=='function'||!sourceResponse||
    !backupTool||!backupVerifier||typeof captureLive!=='function'||
    !journal||!store||!deviceIdentity||!lock||!firstRun)
    throw Error('First-run initialization prerequisites missing');
 // Require an actually complete Outlook export, without skipped events.
 if(sourceResponse.success!==true||sourceResponse.delivery!=='preview'||
    typeof sourceResponse.ics!=='string'||sourceResponse.skippedCount!==0||
    !Number.isSafeInteger(sourceResponse.eventCount)||sourceResponse.eventCount<1)
    throw Error('Incomplete Outlook scan; no history initialized');
 const events=parseICS(sourceResponse.ics);
 if(!Array.isArray(events)||events.length!==sourceResponse.eventCount||
    events.some(e=>!e.uid||!e.summary||!e.start||!e.end)||
    new Set(events.map(e=>e.uid)).size!==events.length)
    throw Error('Outlook identity/count mismatch; no history initialized');
 const verified=await backupVerifier.verifySelection(backup,calendarId,backupTool);
 if(verified.activeEventCount!==0)
    throw Error('Downloaded backup is not from an empty calendar');
 const deviceId=await deviceIdentity.getOrCreate();
 return lock.runExclusive(accountId,calendarId,async()=>{
    // Read once inside lock BEFORE the live scan to detect existing history.
    const prior=await store.read(accountId,calendarId);
    if(prior?.state!=='uninitialized'||prior.head!==null)
       throw Error('Sync history already exists; initialization is forbidden');
    const live=await captureLive(calendarId);
    if(live.eventCount!==live.backup.events.length||
       eventView.active(live.backup.events).length!==0)
       throw Error('Google destination is no longer empty');
    if(live.calendar?.id!==calendarId||
       live.calendar.summary!==verified.calendarName||
       live.calendar.accessRole!==backup.calendar.accessRole)
       throw Error('Google calendar metadata changed after backup');
    const initializer=firstRun.makeInitializer({store,journal,
       backupTool,backupVerifier,accountId,calendarId,deviceId});
    return initializer.initialize({
       backup,approved:true,liveCalendar:live.calendar,
       liveEvents:eventView.active(live.backup.events)
    });
 });
}
const api={initialize};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeFirstRunController=api;
})(typeof window!=='undefined'?window:globalThis);
