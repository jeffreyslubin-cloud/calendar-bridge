// Primary calendar is selected through Google's canonical calendar ID.
// Literal "primary" remains rejected until it has been resolved by the UI.
const assert=require('node:assert/strict');
const BackupVerify=require('../sync-backup-verify.js');
const Gate=require('../sync-write-gate.js');
const FirstRun=require('../sync-first-run.js');
const Batch=require('../sync-initial-batch.js');
const accountId='person@example.com';
const backup={calendar:{id:accountId,summary:'Personal',accessRole:'owner'},
  events:[],checksum:{value:'a'.repeat(64)}};
const tool={verify:async()=>true};
(async()=>{
  const receipt=await BackupVerify.verifySelection(backup,accountId,tool);
  assert.equal(receipt.calendarId,accountId);
  await assert.rejects(BackupVerify.verifySelection(backup,'primary',tool),/literal primary alias/);
  const permit={schema:1,userApproved:true,accountId,calendarId:accountId,
    calendarName:'Personal',
    destination:{id:accountId,summary:'Personal',accessRole:'owner'},
    backup:{verified:true,accountId,calendarId:accountId,backupId:'backup',
      checksum:'a'.repeat(64),eventCount:0},
    scan:{completeOutlook:true,completeGoogle:true,outlookCount:2,googleCount:0}};
  assert.equal(Gate.assertAuthorized(permit,accountId,accountId),true);
  assert.throws(()=>Gate.assertAuthorized(permit,accountId,'primary'));
  // Initial batch accepts canonical primary IDs but still requires
  // all normal dependencies and later explicit user authorization.
  assert.throws(()=>Batch.makeBatch({accountId,calendarId:accountId}),
    /Incomplete batch import dependencies/);
  assert.throws(()=>FirstRun.makeInitializer({accountId,calendarId:accountId}),
    /Invalid initial migration destination/);
  console.log('Canonical primary destination accepted; unresolved alias remains blocked.');
})().catch(e=>{console.error(e);process.exitCode=1});
