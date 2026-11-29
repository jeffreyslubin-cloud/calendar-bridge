const assert=require('assert');
const Controller=require('../sync-first-run-controller.js');
const Initializer=require('../sync-first-run.js');
const Journal=require('../history-journal.js');
const Verify=require('../sync-backup-verify.js');
const source=[{uid:'u1',summary:'ER shift',start:'2026-12-01T20:00:00.000Z',
    end:'2026-12-02T04:00:00.000Z'}];
const backup={format:'calendar-bridge-backup',version:1,
    calendar:{id:'work',summary:'Work Schedule',accessRole:'owner'},
    events:[],checksum:{algorithm:'SHA-256',value:'a'.repeat(64)}};
let head=null,history=null,appends=0,scans=0,lockCalls=0;
const store={
    async read(){return head===null?{state:'uninitialized',head:null}:{
        state:'loaded',head:{fileId:head},history};},
    async append(expected,next){
        assert.strictEqual(expected,head);
        head='root-file';history=next;appends++;
        return {fileId:head};
    }
};
const backupTool={verify:async x=>{if(x!==backup)throw Error('bad backup')}};
const deviceIdentity={getOrCreate:async()=> 'device-0123456789abcdef0123456789abcdef'};
const lock={runExclusive:async(a,c,fn)=>{
    assert.strictEqual(a,'account');
    assert.strictEqual(c,'work');
    lockCalls++;
    return fn();
}};
const calendar={id:'work',summary:'Work Schedule',accessRole:'owner'};
let occupied=false;
const captureLive=async()=>{scans++;return {calendar,
    eventCount:occupied?1:0,backup:{events:occupied?[{id:'preexisting'}]:[]}};};
const preview={success:true,delivery:'preview',ics:'SAMPLE',
    eventCount:1,skippedCount:0};
const opts={
    calendarId:'work',accountId:'account',backup,approved:true,
    sourceResponse:preview,parseICS:()=>source,backupTool,
    backupVerifier:Verify,captureLive,journal:Journal,store,
    deviceIdentity,lock,firstRun:Initializer
};
(async()=>{
    // Fail closed before any history write.
    await assert.rejects(Controller.initialize({...opts,approved:false}),/prerequisites/);
    await assert.rejects(Controller.initialize({...opts,calendarId:'primary'}),/prerequisites/);
    await assert.rejects(Controller.initialize({...opts,sourceResponse:{
        ...preview,skippedCount:1}}),/Incomplete Outlook/);
    await assert.rejects(Controller.initialize({...opts,parseICS:()=>[source[0],source[0]]}),
        /Outlook identity\/count mismatch/);
    assert.strictEqual(appends,0);
    occupied=true;
    await assert.rejects(Controller.initialize(opts),/no longer empty/);
    assert.strictEqual(appends,0);
    occupied=false;
    const result=await Controller.initialize(opts);
    assert.strictEqual(result.state,'initialized-empty-destination');
    assert.strictEqual(history.writerDeviceId,await deviceIdentity.getOrCreate());
    assert.strictEqual(appends,1);
    assert.strictEqual(history.calendarId,'work');
    assert.deepStrictEqual(history.entries,{});
    await assert.rejects(Controller.initialize(opts),/already exists/);
    assert.strictEqual(appends,1);
    assert(lockCalls>=3);
    console.log('✓ explicit approval and complete unique Outlook scan required');
    console.log('✓ occupied destination and repeated initialization rejected');
    console.log('✓ a single empty, device-owned Drive history root initialized');
    console.log('All first-run controller tests passed.');
})().catch(e=>{console.error(e);process.exitCode=1});
