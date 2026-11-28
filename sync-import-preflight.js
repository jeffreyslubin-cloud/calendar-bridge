// Read-only preflight for a future initial import. Used by Chrome popup.
// This module has no Calendar event writer or Drive history append method.
// A successful preflight is NOT a permit to execute any write.
(function(root){
'use strict';
function makePreflight({outlookPreview,googleBackup,readHistory,
    getAccountId,parseICS,planner,journal,deviceIdentity}) {
    if([outlookPreview,googleBackup,readHistory,getAccountId,parseICS]
        .some(fn=>typeof fn!=='function')||!planner||!journal||
        !deviceIdentity||typeof deviceIdentity.getOrCreate!=='function')
        throw Error('Missing read-only preflight dependencies');
    async function inspect(calendarId) {
        if(typeof calendarId!=='string'||!calendarId.trim()||
           calendarId.trim()==='primary')
            throw Error('Select a dedicated, non-primary Google calendar');
        const id=calendarId.trim();
        const accountId=await getAccountId();
        if(typeof accountId!=='string'||!accountId.trim())
            throw Error('Google account identity unavailable');
        // Re-read all three independently rather than relying on prior UI.
        const outlookResponse=await outlookPreview();
        if(outlookResponse?.success!==true||
           outlookResponse.delivery!=='preview'||
           typeof outlookResponse.ics!=='string'||
           !Number.isSafeInteger(outlookResponse.eventCount)||
           outlookResponse.eventCount<1||
           outlookResponse.skippedCount!==0)
            throw Error('Outlook export incomplete or omitted appointments');
        const outlookEvents=parseICS(outlookResponse.ics);
        if(!Array.isArray(outlookEvents)||
           outlookEvents.length!==outlookResponse.eventCount||
           new Set(outlookEvents.map(e=>e.uid)).size!==outlookEvents.length||
           outlookEvents.some(e=>!e?.uid||!e.summary||
               !Number.isFinite(Date.parse(e.start))||
               !Number.isFinite(Date.parse(e.end))||
               Date.parse(e.end)<=Date.parse(e.start)))
            throw Error('Outlook event identities, times or counts are invalid');
        const google=await googleBackup(id);
        if(!google?.backup||google.calendar?.id!==id||
           !['owner','writer'].includes(google.calendar?.accessRole)||
           !Array.isArray(google.backup.events)||
           google.eventCount!==google.backup.events.length)
            throw Error('Google calendar metadata or complete scan invalid');
        if(google.backup.events.some(e=>e.recurrence||e.recurringEventId))
            throw Error('Recurring Google events need separate review');
        const historyState=await readHistory(accountId,id);
        if(historyState?.state!=='loaded'||!historyState.head?.fileId||
           !historyState.history)
            throw Error('Synchronization history is not initialized');
        journal.validHistory(historyState.history);
        if(historyState.history.accountId!==accountId||
           historyState.history.calendarId!==id)
            throw Error('Wrong history account or calendar');
        const deviceId=await deviceIdentity.getOrCreate();
        if(historyState.history.writerDeviceId!==deviceId)
            throw Error('History belongs to a different browser installation');
        const plan=planner.plan(outlookEvents,google.backup.events,
           historyState.history,{calendarId:id,
               completeOutlook:true,completeGoogle:true});
        const blockers=['ambiguous','conflict','verifyMissing','adopt',
            'updateCandidate'].filter(k=>plan.counts[k]>0)
            .map(k=>k+': '+plan.counts[k]);
        const allDay=outlookEvents.filter(e=>!e.start.includes('T')||
            !e.end.includes('T')).length;
        if(allDay)blockers.push('All-day events need separate handling: '+allDay);
        // Leave output strictly descriptive. Never return authorization
        // receipts or a write-capable action handle from this function.
        return {mode:'read-only',writesEnabled:false,calendarId:id,
            calendarName:google.calendar.summary,
            outlookCount:outlookEvents.length,googleCount:google.eventCount,
            historyHeadId:historyState.head.fileId,
            candidates:plan.counts.add,excluded:plan.counts.excluded,
            unchanged:plan.counts.unchanged,blockers};
    }
    return {inspect};
}
const api={makePreflight};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeImportPreflight=api;
})(typeof window!=='undefined'?window:globalThis);
