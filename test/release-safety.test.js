// Regression gate: explicit approval and saved backup are required for live
// create paths. Update/delete and unattended/background writes stay disabled.
const assert=require('assert');
const fs=require('fs'),path=require('path');
const root=path.join(__dirname,'..');
const read=p=>fs.readFileSync(path.join(root,p),'utf8');
const html=read('popup.html');
const background=read('background.js');
const manifest=JSON.parse(read('manifest.json'));
const content=manifest.content_scripts.flatMap(x=>x.js);
const loadedScripts=[...html.matchAll(/<script src="([^"]+)"><\/script>/g)]
    .map(m=>m[1]);
for(const forbidden of [
    'sync-import-runner-sandbox.js',
    'sync-import-driver-sandbox.js',
    'sync-coordinator-sandbox.js'
]) {
    assert(!loadedScripts.includes(forbidden),'Chrome popup must not load '+forbidden);
    assert(!content.includes(forbidden),'Content script must not load '+forbidden);
    assert(!background.includes(forbidden),'Background must not load '+forbidden);
}
assert(!/calendar\/v3\/calendars\/.*\/events\?sendUpdates/.test(background));
assert(loadedScripts.includes('sync-insert-isolated.js'));
assert(loadedScripts.includes('sync-transaction-sandbox.js'));
assert(loadedScripts.includes('sync-live-one-guard.js'));
assert(loadedScripts.includes('sync-live-one-ui.js'));
assert(html.includes('Import exactly ONE appointment (LIVE)'));
assert(html.includes('<input type="checkbox" id="syncOneApprove">'));
const liveUI=read('sync-live-one-ui.js');
assert(liveUI.includes('approval.checked!==true'));
assert(liveUI.includes('backupInput.files?.length!==1'));
assert(!/importBatch|\.run\(/.test(liveUI));
const writer=read('sync-insert-isolated.js');
assert(writer.includes("method:'POST'"));
assert(!/method:'(?:PATCH|DELETE)'/.test(writer));
const tx=read('sync-transaction-sandbox.js');
assert(!/return \{create,resumePending,delete|function update\(/.test(tx));
for(const script of ['google-backup-ui.js','sync-backup-verify-ui.js',
    'sync-readiness-ui.js','google-preview.js','sync-import-preflight-ui.js']) {
    const code=read(script);
    assert(!/\b(?:POST|PATCH|DELETE)\b/.test(code.replace(/\/\/[^\n]*/g,'')),
        'Read-only UI must not contain calendar mutations: '+script);
}
const scopes=manifest.oauth2.scopes;
assert(scopes.includes('https://www.googleapis.com/auth/calendar.events'));
assert(scopes.includes('https://www.googleapis.com/auth/calendar.calendarlist.readonly'));
assert(scopes.includes('https://www.googleapis.com/auth/drive.appdata'));
assert(!scopes.includes('https://www.googleapis.com/auth/calendar'));
// Custom checkboxes hide the native input. The immediately following visual
// .box element is mandatory, or the approval control is invisible.
assert(html.includes('<input type="checkbox" id="syncInitializeApproval">') &&
    html.includes('<span class="box" aria-hidden="true"></span>'),
    'First-run approval checkbox must have its visible custom box');
assert(loadedScripts.includes('sync-first-run-ui.js'));
assert(loadedScripts.includes('sync-first-run.js'));
assert(loadedScripts.includes('sync-event-shape.js'));
assert(loadedScripts.includes('sync-import-preflight.js'));
assert(loadedScripts.includes('sync-import-preflight-ui.js'));
assert(html.includes('Review first import (no changes)'));
assert(!loadedScripts.includes('sync-import-driver-sandbox.js'));
assert(!loadedScripts.includes('sync-import-runner-sandbox.js'));
assert(loadedScripts.includes('sync-initial-batch.js'));
assert(loadedScripts.includes('sync-initial-batch-ui.js'));
assert(loadedScripts.includes('sync-routine-review.js'));
assert(loadedScripts.includes('sync-routine-review-ui.js'));
assert(loadedScripts.includes('sync-routine-add.js'));
assert(loadedScripts.includes('sync-routine-add-ui.js'));
assert(loadedScripts.includes('sync-routine-sync.js'));
assert(loadedScripts.includes('sync-routine-sync-ui.js'));
assert(loadedScripts.includes('sync-profiler.js'));
assert(loadedScripts.indexOf('sync-profiler.js') <
       loadedScripts.indexOf('sync-routine-sync-ui.js'));
const timedUI=read('sync-routine-sync-ui.js');
assert(timedUI.includes("profiler.wrap(rawStore,'read','history-read')")||
       timedUI.includes("profiler.wrap(\n    profiler.wrap(rawStore,'read','history-read')"));
assert(timedUI.includes("profiler.format()"));

assert(loadedScripts.includes('sync-calendar-preference-ui.js'));
assert(loadedScripts.includes('sync-pending-recovery.js'));
assert(loadedScripts.includes('sync-pending-recovery-ui.js'));
assert(html.includes('Advanced setup, migration and recovery tools'));
assert(html.includes('Reconcile ONE pending event (GET-only)'));
const recoveryUi=read('sync-pending-recovery-ui.js');
assert(recoveryUi.includes('approval.checked!==true'));
assert(recoveryUi.includes("insertOnce:()=>{throw Error('Recovery cannot insert events')"));
assert(recoveryUi.includes("patchOnce:()=>{throw Error('Recovery cannot patch events')"));
const recoveryCore=read('sync-pending-recovery.js');
assert(!/method:'(?:POST|PATCH|DELETE)'/.test(recoveryCore));
assert(recoveryCore.includes('resumePending(uid)'));

assert(loadedScripts.includes('sync-confirm-google-deletion.js'));
assert(loadedScripts.includes('sync-confirm-google-deletion-ui.js'));
assert(html.includes('Sync reviewed safe changes (LIVE)'));
assert(html.includes('<input type="checkbox" id="syncNowApprove">'));
const nowUI=read('sync-routine-sync-ui.js');
assert(nowUI.includes('consent.checked!==true'));
assert(nowUI.includes('maxWrites:25'));
assert(nowUI.includes('Keep popup open'));
const nowCore=read('sync-routine-sync.js');
assert(nowCore.includes('await backupTool.verify(g.backup)'));
assert(nowCore.includes("e.state==='update-pending'"));
assert(!/method:'DELETE'/.test(nowCore));
const deletionCode=read('sync-confirm-google-deletion.js');
assert(deletionCode.includes('secondStatus:second.status'));
assert(deletionCode.includes('calendarAccessible:true'));
assert(!/method:'DELETE'/.test(deletionCode));

assert(loadedScripts.includes('sync-update-intent.js'));
assert(loadedScripts.includes('sync-patch-isolated.js'));
assert(loadedScripts.includes('sync-update-transaction.js'));
assert(loadedScripts.includes('sync-routine-update.js'));
assert(loadedScripts.includes('sync-routine-update-ui.js'));
assert(html.includes('Apply ONE reviewed Outlook change (LIVE)'));
assert(html.includes('<input type="checkbox" id="syncUpdateApprove">'));
const updateUI=read('sync-routine-update-ui.js');
assert(updateUI.includes('consent.checked!==true'));
assert(!/importBatch|\.delete\(/.test(updateUI));
const patchCode=read('sync-patch-isolated.js');
assert(patchCode.includes("'If-Match':etag"));
assert(patchCode.includes("method:'PATCH'"));
assert(!patchCode.includes("method:'DELETE'"));
const updateTx=read('sync-update-transaction.js');
assert(updateTx.includes("state!=='update-pending'"));
assert(!updateTx.includes("method:'DELETE'"));

assert(html.includes('Sync new appointments (LIVE)'));
assert(html.includes('<input type="checkbox" id="syncRoutineAddApprove">'));
const addUI=read('sync-routine-add-ui.js');
assert(addUI.includes('consent.checked!==true'));
assert(addUI.includes('maxCreates:25'));
const addCore=read('sync-routine-add.js');
assert(addCore.includes('await backupTool.verify(g.backup)'));
assert(addCore.includes("result?.state!=='created-and-mapped'"));
assert(!/method:'(?:PATCH|DELETE)'/.test(addCore));

assert(html.includes('Check ongoing synchronization (no changes)'));
const routineUi=read('sync-routine-review-ui.js');
assert(!routineUi.includes('insertOnce'));
assert(!/method:'(?:POST|PATCH|DELETE)'/.test(routineUi));
const routineCore=read('sync-routine-review.js');
assert(routineCore.includes("mode:'read-only'"));
assert(!/\.append\(|\.insertOnce\(/.test(routineCore));

assert(html.includes('Import remaining appointments (LIVE)'));
assert(html.includes('<input type="checkbox" id="syncBatchApprove">'));
const batchUI=read('sync-initial-batch-ui.js');
assert(batchUI.includes('approval.checked!==true'));
assert(batchUI.includes('backupInput.files?.length!==1'));
assert(batchUI.includes('maxCreates:Math.min(reviewed.remaining,170)'));
assert(batchUI.includes('Keep this popup open'));
const batchCore=read('sync-initial-batch.js');
assert(batchCore.includes("await backupVerifier.verifySelection"));
assert(batchCore.includes('const [finalGoogle,finalState]=await Promise.all([live(),state()])'),
  'Final Google and Drive checks must both complete before import success');
assert(batchCore.includes("result?.state!=='created-and-mapped'"));
assert(!/method:\\s*['"](?:PATCH|DELETE)['"]/.test(batchCore));
assert(!/\.delete\(|\.patch\(/.test(batchUI));

const firstRunCode=read('sync-first-run-ui.js');
assert(!/calendar\/v3\/calendars\/.*\/events/.test(firstRunCode));
assert(!/insertOnce|events.insert|events.patch|events.delete/.test(firstRunCode));
console.log('✓ backed-up, explicitly approved initial batch and one-event imports; no update/delete');
console.log('✓ read-only UI and least-privilege requested scopes checked');
console.log('All release safety gates passed.');
