// OFFLINE-ONLY import orchestration: NOT loaded into Chrome.
// A future approved UI can inject read-only complete scans and a transaction
// factory. The driver does not mint permissions or make network requests.
// Initial user approval covers a bounded run; each event gets a fresh scan,
// fresh history head and separately validated authorization receipt.
(function(root){
'use strict';
function sourceDigest(events){
    if(!Array.isArray(events)||!events.length)throw Error('Missing source events');
    const ids=new Set();
    const canonical=events.map(e=>{
        if(!e||typeof e.uid!=='string'||!e.uid.trim()||ids.has(e.uid)||
           !e.summary||!e.start||!e.end)throw Error('Invalid or duplicate source');
        ids.add(e.uid);
        return {uid:e.uid,summary:e.summary,location:e.location||'',
            start:e.start,end:e.end};
    }).sort((a,b)=>a.uid.localeCompare(b.uid));
    return JSON.stringify(canonical);
}
function makeDriver({runner,checkpoint,writeGate,accountId,calendarId,
    maxTotal=170}){
    if(!runner||typeof runner.importBatch!=='function'||
       typeof checkpoint!=='function'||!writeGate||
       typeof writeGate.assertAuthorized!=='function'||!accountId||
       !calendarId||calendarId==='primary'||!Number.isSafeInteger(maxTotal)||
       maxTotal<1||maxTotal>500)
        throw Error('Missing safe import driver prerequisites');
    let running=false;
    async function run({approved,expectedSource,initialHeadId,maxEvents}) {
        if(approved!==true||typeof initialHeadId!=='string'||
           !initialHeadId||!Number.isSafeInteger(maxEvents)||
           maxEvents<1||maxEvents>maxTotal)
            throw Error('Explicit bounded import approval required');
        if(running)throw Error('Import is already running');
        // Freeze the user-reviewed Outlook data: if it changes during the
        // run, stop without touching the next appointment.
        const expected=sourceDigest(expectedSource);
        running=true;
        let created=0,lastHead=initialHeadId;
        try{
            for(let step=0;step<maxEvents;step++){
                // Caller must perform a NEW complete Outlook/Google/Drive
                // capture each iteration, not reuse cached results.
                let fresh;
                try{fresh=await checkpoint();}
                catch(e){return {state:'halted',created,reason:'checkpoint-read-failed'};}
                if(!fresh||fresh.fresh!==true||
                   fresh.scan?.completeOutlook!==true||
                   fresh.scan?.completeGoogle!==true||
                   !Array.isArray(fresh.googleEvents)||
                   !fresh.authorization||!fresh.headId||
                   fresh.headId!==lastHead)
                    return {state:'halted',created,reason:'incomplete-or-stale-checkpoint'};
                if(sourceDigest(fresh.outlookEvents)!==expected)
                    return {state:'halted',created,reason:'outlook-changed'};
                try{
                    writeGate.assertAuthorized(fresh.authorization,accountId,calendarId);
                    if(fresh.authorization.scan.outlookCount!==fresh.outlookEvents.length||
                       fresh.authorization.scan.googleCount!==fresh.googleEvents.length)
                        throw Error('Scan count does not match authorization');
                }catch(e){return {state:'halted',created,reason:'authorization-invalid'};}
                let result;
                try{
                    result=await runner.importBatch({
                        outlookEvents:fresh.outlookEvents,
                        googleEvents:fresh.googleEvents,
                        scan:fresh.scan,
                        authorization:fresh.authorization,
                        expectedHeadId:fresh.headId,maxCreates:1
                    });
                }catch(e){
                    return {state:'halted',created,reason:'transaction-check-failed'};
                }
                if(result?.state==='nothing-to-import')
                    return {state:'complete',created};
                if(result?.state!=='checkpoint'||result.created!==1||
                   !result.uid)
                    return {state:'halted',created,
                        reason:result?.reason||result?.state||'unknown-result'};
                created++;
                // The runner must provide a committed head. Never assume
                // the old head + 1, and never continue without it.
                if(!result.headId||result.headId===lastHead)
                    return {state:'halted',created,reason:'missing-committed-head'};
                lastHead=result.headId;
            }
            return {state:'limit-reached',created,headId:lastHead};
        }finally{running=false;}
    }
    return {run};
}
const api={makeDriver,sourceDigest};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeImportDriverSandbox=api;
})(typeof window!=='undefined'?window:globalThis);
