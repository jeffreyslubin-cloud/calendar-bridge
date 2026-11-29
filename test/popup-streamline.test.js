'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const html=fs.readFileSync('popup.html','utf8');
const ids=['googleCalendarId','syncSelectPrimaryCalendarButton','syncNowReviewButton',
 'syncNowApprove','syncNowApplyButton','syncNowStatus','syncNowProgress',
 'timezone','calendarName','exportDays','includeDeclined','includeOOO',
 'deviceHandoverReviewButton','deviceHandoverApprove',
 'bulkLiveReviewButton','bulkLiveApplyButton',
 'syncAdvancedTools','syncInitializeHistoryButton','syncRecoveryRunButton',
 'runButton','googlePreviewButton'];
for(const id of ids){
 const occurrences=html.match(new RegExp('\\bid="'+id+'"','g'))||[];
 assert.equal(occurrences.length,1,id+' must remain wired exactly once');
}
assert.ok(html.indexOf('id="googleCalendarId"')<
 html.indexOf('id="syncNowReviewButton"'));
assert.ok(html.indexOf('id="syncNowReviewButton"')<
 html.indexOf('id="syncSourceOptions"'));
assert.ok(html.indexOf('id="syncSourceOptions"')<
 html.indexOf('id="syncMaintenance"'));
const maintenance=html.slice(html.indexOf('id="syncMaintenance"'));
for(const id of ['deviceHandover','bulkLiveValidation','syncAdvancedTools',
 'legacyExportMethods','legacyExportActions','runButton']){
 assert.match(maintenance,new RegExp('id="'+id+'"'));
}
for(const id of ['syncNowApprove','deviceHandoverApprove','bulkLiveApprove',
 'bulkRecoveryApprove']){
 assert.match(html,new RegExp('<input type="checkbox" id="'+id+
  '">\\s*<span class="box"'));
}
assert.match(html,/<button id="syncNowApplyButton"[^>]*disabled/);
assert.match(html,/<button id="bulkLiveApplyButton"[^>]*disabled/);
console.log('PASS: primary sync visible first, maintenance collapsed, all legacy controls preserved');
