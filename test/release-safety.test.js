// Regression gate: only explicitly user-approved one-event Calendar creation
// may be reachable from Chrome. Batch writes, updates and deletes stay disabled.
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
const firstRunCode=read('sync-first-run-ui.js');
assert(!/calendar\/v3\/calendars\/.*\/events/.test(firstRunCode));
assert(!/insertOnce|events.insert|events.patch|events.delete/.test(firstRunCode));
console.log('✓ only an explicitly approved, backed-up, one-event creation path is reachable');
console.log('✓ read-only UI and least-privilege requested scopes checked');
console.log('All release safety gates passed.');
