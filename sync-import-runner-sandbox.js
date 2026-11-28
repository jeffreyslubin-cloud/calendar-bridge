// Offline-only initial-import runner. NOT loaded into the Chrome extension.
// Executes a bounded, sequential set of already-planned creates. Each create
// is a separate durable transaction; uncertainty stops the batch immediately.
// This module cannot mint authorization, write Calendar APIs or retry pending
// creates. Its adapters are supplied by tests or a future reviewed integrator.
(function(root){
'use strict';
const own=(o,k)=>Object.prototype.hasOwnProperty.call(o,k);
function makeRunner({planner,store,journal,transactionFactory,accountId,
    calendarId,deviceId,runExclusive}) {
    if(!planner||!store||!journal||typeof transactionFactory!=='function'||
       !accountId||!calendarId||calendarId==='primary'||!deviceId||
       typeof runExclusive!=='function')
        throw Error('Incomplete import runner dependencies');
    async function load() {
        const state=await store.read(accountId,calendarId);
        if(state?.state!=='loaded'||!state.head?.fileId||!state.history)
            throw Error('Initialized history is required');
        journal.validHistory(state.history);
        planner.validateHistory(state.history,calendarId);
        if(state.history.accountId!==accountId||
           state.history.writerDeviceId!==deviceId)
            throw Error('Wrong account or writer installation');
        return state;
    }
    function checkSource(outlookEvents) {
        if(!Array.isArray(outlookEvents)||!outlookEvents.length)
            throw Error('Empty or incomplete Outlook import scan');
        const seen=new Set();
        for(const e of outlookEvents) {
            if(!e||typeof e.uid!=='string'||!e.uid.trim()||seen.has(e.uid)||
               typeof e.summary!=='string'||!e.summary.trim()||
               typeof e.start!=='string'||typeof e.end!=='string'||
               !Number.isFinite(Date.parse(e.start))||
               !Number.isFinite(Date.parse(e.end))||
               Date.parse(e.end)<=Date.parse(e.start)||
               !e.start.includes('T')||!e.end.includes('T'))
                throw Error('Ambiguous, all-day or incomplete Outlook scan');
            seen.add(e.uid);
        }
    }
    async function importBatch({outlookEvents,googleEvents,scan,authorization,
        maxCreates=1,expectedHeadId}) {
        if(scan?.completeOutlook!==true||scan?.completeGoogle!==true||
            !Array.isArray(googleEvents)||!authorization||
            !Number.isInteger(maxCreates)||maxCreates<1||maxCreates>10||
            typeof expectedHeadId!=='string'||!expectedHeadId)
            throw Error('Invalid bounded import authorization');
        checkSource(outlookEvents);
        // No lock is held across individual transactions, which already
        // acquire the same per-calendar lock. Revalidation happens per create.
        const state=await load();
        if(state.head.fileId!==expectedHeadId)
            throw Error('History head changed since import was reviewed');
        const plan=planner.plan(outlookEvents,googleEvents,state.history,{
            calendarId,completeOutlook:true,completeGoogle:true
        });
        const blockers=['ambiguous','conflict','verifyMissing','adopt',
            'updateCandidate'].flatMap(key=>plan.actions[key]||[]);
        if(blockers.length)
            return {state:'blocked',reason:'Unresolved existing events or mappings',
                blockers:plan.counts,created:0};
        if(!plan.actions.add.length)
            return {state:'nothing-to-import',created:0};
        // Each attempted create commits pending intent before any Calendar POST.
        // stop on first unknown, error, or changed plan. Never skip a pending
        // item and advance to other Outlook events in the same batch.
        let created=0;
        for(const action of plan.actions.add.slice(0,maxCreates)) {
            const source=outlookEvents.find(e=>e.uid===action.uid);
            // Different transaction per event guarantees no cached history
            // head in this coordinator; each transaction must load its own.
            try{
                const result=await transactionFactory(authorization).create(
                    source,outlookEvents,googleEvents,scan);
                if(result?.state!=='created-and-mapped')
                    return {state:'halted',created,uid:action.uid,
                        reason:result?.reason||result?.state||'unconfirmed-create'};
            }catch(error) {
                return {state:'halted',created,uid:action.uid,
                    reason:'transaction-error',detail:error?.message||String(error)};
            }
            created++;
            // The initial Google list is now stale: subsequent transactions
            // need a NEW authoritative full scan and user receipt. This
            // deliberately limits each invocation to ONE create even when the
            // caller asks for more. Enables safe checkpoint-driven progression.
            return {state:'checkpoint',created,uid:action.uid,
                remaining:plan.actions.add.length-created,
                message:'Re-scan destination and re-authorize before next creation'};
        }
        throw Error('Import runner reached invalid execution state');
    }
    return {importBatch};
}
const api={makeRunner};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeImportRunnerSandbox=api;
})(typeof window!=='undefined'?window:globalThis);
