const assert=require('assert');
const fs=require('fs'),path=require('path');
const root=path.join(__dirname,'..');
const html=fs.readFileSync(path.join(root,'popup.html'),'utf8');
const scripts=[...html.matchAll(/<script src="([^"]+)"><\/script>/g)]
  .map(m=>m[1]);
const ids=[...html.matchAll(/\bid="([^"]+)"/g)].map(x=>x[1]);
assert.strictEqual(new Set(ids).size,ids.length,'Popup must not repeat element IDs');
assert.strictEqual(new Set(scripts).size,scripts.length,'Popup scripts must not load twice');
for(const s of scripts)
 assert(fs.existsSync(path.join(root,s)),'Missing script: '+s);
const before=(a,b)=>{
 const ia=scripts.indexOf(a),ib=scripts.indexOf(b);
 assert(ia>=0&&ib>=0&&ia<ib,a+' must precede '+b);
};
for(const consumer of ['sync-routine-review.js','sync-routine-add.js',
 'sync-initial-batch.js','sync-routine-update.js','sync-routine-sync.js']){
 before('sync-event-shape.js',consumer);
}
before('sync-create-intent.js','sync-transaction-sandbox.js');
before('sync-create-recovery.js','sync-transaction-sandbox.js');
before('sync-patch-isolated.js','sync-routine-sync-ui.js');
before('sync-update-intent.js','sync-update-transaction.js');
before('sync-update-transaction.js','sync-routine-sync-ui.js');
before('sync-routine-sync.js','sync-routine-sync-ui.js');
before('sync-confirm-google-deletion.js','sync-confirm-google-deletion-ui.js');
before('sync-pending-recovery.js','sync-pending-recovery-ui.js');
assert(html.indexOf('id="googleCalendarId"')<
       html.indexOf('id="syncNowReviewButton"'));
assert(html.indexOf('id="syncNowReviewButton"')<
       html.indexOf('id="syncAdvancedTools"'));
const manifest=JSON.parse(fs.readFileSync(path.join(root,'manifest.json')));
assert.strictEqual(manifest.version,'1.4.0');
assert(!manifest.permissions.includes('alarms'),
  'Routine synchronization must not schedule unapproved background writes');
assert(!html.includes('id="googleCalendarId" value=""'));
console.log('✓ all popup IDs/scripts unique and dependencies load before consumers');
console.log('✓ primary routine sync prominent; migration and recovery tools collapsed');
console.log('✓ no unattended background scheduler or calendar access expansion');
console.log('All popup integrity tests passed.');
