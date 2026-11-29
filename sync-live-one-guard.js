// Real-adapter-ready ONE EVENT initial import boundary.
// Deliberately NOT loaded in Chrome. The caller supplies real Google/Outlook
// read adapters and a transaction; this module itself makes no network calls.
// Safely exercising this with live credentials requires later explicit user
// approval from a reviewed UI, NOT an automatic rollout.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
    require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
const shape=typeof module!=='undefined'&&module.exports?
    require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
function makeOne({planner,journal,backupVerifier,backupTool,store,
    transactionFactory,parseICS,accountId,calendarId,deviceId,writeGate}) {
    if(!planner||!journal||!backupVerifier||!backupTool||!store||
       typeof transactionFactory!=='function'||typeof parseICS!=='function'||
       !accountId||!calendarId||calendarId==='primary'||!deviceId||
       !writeGate||typeof writeGate.assertAuthorized!=='function')
        throw Error('Missing one-event import dependencies');
    async function execute({savedBackup,liveBackup,sourceResponse,
        selectedUid,approved}) {
        if(approved!==true||typeof selectedUid!=='string'||!selectedUid)
            throw Error('One-event import needs explicit appointment approval');
        const verified=await backupVerifier.verifySelection(
            savedBackup,calendarId,backupTool);
        if(verified.activeEventCount!==0)
            throw Error('First-import backup must show an empty destination');
        if(!liveBackup||liveBackup.calendar?.id!==calendarId||
           liveBackup.calendar?.summary!==verified.calendarName||
           liveBackup.calendar?.accessRole!==savedBackup.calendar.accessRole||
           !Array.isArray(liveBackup.backup?.events)||
           liveBackup.eventCount!==liveBackup.backup.events.length||
           eventView.active(liveBackup.backup.events).length!==0)
            throw Error('Destination is no longer the verified empty calendar');
        if(sourceResponse?.success!==true||sourceResponse.delivery!=='preview'||
           sourceResponse.skippedCount!==0||
           typeof sourceResponse.ics!=='string'||
           !Number.isSafeInteger(sourceResponse.eventCount)||
           sourceResponse.eventCount<1)
            throw Error('Outlook export is incomplete');
        const outlook=parseICS(sourceResponse.ics);
        if(!Array.isArray(outlook)||outlook.length!==sourceResponse.eventCount||
           new Set(outlook.map(e=>e.uid)).size!==outlook.length)
            throw Error('Outlook identities/count do not match');
        for(const e of outlook)shape.kind(e);
        const source=outlook.find(e=>e.uid===selectedUid);
        if(!source)throw Error('Approved appointment is not in current Outlook scan');
        const state=await store.read(accountId,calendarId);
        if(state?.state!=='loaded'||!state.head?.fileId||!state.history)
            throw Error('Missing initialized sync history');
        journal.validHistory(state.history);
        if(state.history.accountId!==accountId||
           state.history.calendarId!==calendarId||
           state.history.writerDeviceId!==deviceId)
            throw Error('Wrong account, calendar or browser owner');
        if(state.head.data?.generation!==0||
           Object.keys(state.history.entries).length!==0)
            throw Error('One-event initial-import test only permits untouched root history');
        const plan=planner.plan(outlook,[],state.history,{
            calendarId,completeOutlook:true,completeGoogle:true});
        if(plan.counts.add!==outlook.length||
           Object.entries(plan.counts).some(([key,count])=>key!=='add'&&count>0))
            throw Error('Initial import plan is not free of conflicts');
        const authorization={
            schema:1,userApproved:true,accountId,calendarId,
            calendarName:verified.calendarName,
            destination:{id:calendarId,summary:verified.calendarName,
                accessRole:liveBackup.calendar.accessRole},
            backup:{verified:true,accountId,calendarId,
                backupId:'local-sha256:'+verified.checksum,
                checksum:verified.checksum,eventCount:0},
            scan:{completeOutlook:true,completeGoogle:true,
                outlookCount:outlook.length,googleCount:0}
        };
        writeGate.assertAuthorized(authorization,accountId,calendarId);
        // Underlying transaction obtains the browser lock, rechecks history,
        // saves pending intent first, posts once and verifies via GET.
        return transactionFactory(authorization).create(
            source,outlook,[],{completeOutlook:true,completeGoogle:true});
    }
    return {execute};
}
const api={makeOne};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeLiveOneGuard=api;
})(typeof window!=='undefined'?window:globalThis);
