'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const html=fs.readFileSync('popup.html','utf8');
const ui=fs.readFileSync('sync-bulk-live-validation-ui.js','utf8');
const engine=fs.readFileSync('sync-bulk-engine.js','utf8');
const required=[
 'sync-bulk-planner.js','sync-bulk-intent.js','sync-bulk-read-pool.js',
 'sync-bulk-commit.js','sync-bulk-insert.js','sync-bulk-lock.js',
 'sync-bulk-engine.js','sync-bulk-recovery.js','sync-bulk-live-validation-ui.js'
];
for(const script of required){
 assert.match(html,new RegExp('<script src="'+script.replaceAll('.','\\.')+'"></script>'));
}
const loadedScripts=[...html.matchAll(/<script src="([^"]+)"><\/script>/g)].map(x=>x[1]);
for(const dependency of required.slice(0,-1))
 assert.ok(loadedScripts.indexOf(dependency)<loadedScripts.indexOf('sync-bulk-live-validation-ui.js'));
assert.match(html,/<details class="field sync-large-import" id="bulkLiveValidation">/);
assert.match(html,/bulkLiveReviewButton/);
assert.match(html,/bulkLiveApprove/);
assert.match(html,/bulkLiveApplyButton"[^>]*disabled/);
assert.match(html,/bulkRecoveryApprove/);
assert.match(html,/bulkRecoveryApplyButton"[^>]*disabled/);
assert.match(ui,/maxGroups:Math\.ceil\(review\.newCount\/10\),groupSize:10/);
assert.match(ui,/if\(!review\.newCount|if\(review\.newCount<1/);
assert.match(ui,/window\.CalendarBridgeWriteGate\.assertAuthorized\(/);
assert.match(ui,/await backup\.verify\(g\.backup\)/);
assert.match(ui,/const scope=window\.CalendarBridgeBulkLock\.makeScope/);
assert.match(ui,/runExclusive:scope\.run/);
assert.match(ui,/runExclusive:scope\.within/);
assert.match(ui,/recover\(\{review,approved:true\}\)/);
assert.match(ui,/window\.CalendarBridgeBulkRecovery\.makeRecovery/);
assert.match(ui,/review\.proposed\.entries\(\)/);
assert.match(ui,/review\.newCount>200/);
assert.match(html,/id="bulkLiveProposedList"/);
assert.match(html,/Import reviewed appointments/);
assert.match(ui,/reviewed\.calendarId!==destination\.value\.trim\(\)/);
assert.match(engine,/await authorizeGroup\(/);
assert.ok(engine.indexOf('await authorizeGroup(')<engine.indexOf('stager.stage('));
assert.doesNotMatch(ui,/\.insertOnce\(|\.insertGroup\(/);
console.log('PASS: full bulk review capped at 200, checksum-verified, explicitly gated, and GET-only recoverable');
