// Controlled, explicitly approved initial batch import.
// The user must select the ORIGINAL, checksum-verified empty-calendar backup.
// This controller does not fetch or create credentials and has NO delete/update.
// Each event gets a fresh full Google scan and an independently verified
// durable transaction; pending/ambiguous outcomes stop the entire run.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
  require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
const shape=typeof module!=='undefined'&&module.exports?
  require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
const fields=['summary','location','start','end'];
const normalize=s=>String(s||'').trim().replace(/\s+/g,' ').toLowerCase();
function sourceKey(events) {
  if(!Array.isArray(events)||events.length<2)throw Error('Incomplete Outlook import');
  const found=new Set();
  const ordered=[];
  for(const e of events) {
    shape.kind(e);
    if(found.has(e.uid))throw Error('Repeated Outlook event identity');
    found.add(e.uid);
    ordered.push({uid:e.uid,summary:e.summary,location:e.location||'',
      start:e.start,end:e.end});
  }
  return JSON.stringify(ordered.sort((a,b)=>a.uid.localeCompare(b.uid)));
}
function makeBatch({accountId,calendarId,deviceId,planner,journal,
  store,backupVerifier,backupTool,writeGate,
  outlookPreview,parseICS,captureGoogle,transactionFactory}) {
  if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
     !planner||!journal||!store||!backupVerifier||!backupTool||
     !writeGate||typeof writeGate.assertAuthorized!=='function'||
     typeof outlookPreview!=='function'||typeof parseICS!=='function'||
     typeof captureGoogle!=='function'||typeof transactionFactory!=='function')
     throw Error('Incomplete batch import dependencies');
  let running=false;
  async function source() {
    const r=await outlookPreview();
    if(r?.success!==true||r.delivery!=='preview'||
       typeof r.ics!=='string'||r.skippedCount!==0||
       !Number.isSafeInteger(r.eventCount)||r.eventCount<2)
      throw Error('Outlook extraction incomplete');
    const events=parseICS(r.ics);
    if(events.length!==r.eventCount)throw Error('Outlook count changed');
    sourceKey(events);
    return events;
  }
  async function state() {
    const s=await store.read(accountId,calendarId);
    if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
       throw Error('Initialized history unavailable');
    journal.validHistory(s.history);
    planner.validateHistory(s.history,calendarId);
    if(s.history.accountId!==accountId||
       s.history.calendarId!==calendarId||
       s.history.writerDeviceId!==deviceId)
       throw Error('Calendar history belongs to a different account or browser');
    return s;
  }
  async function live() {
    const g=await captureGoogle(calendarId);
    if(g?.calendar?.id!==calendarId||
       !['owner','writer'].includes(g.calendar.accessRole)||
       !Array.isArray(g.backup?.events)||g.backup.events.length!==g.eventCount||
       g.backup.calendar?.id && g.backup.calendar.id!==calendarId)
       throw Error('Incomplete Google scan or unsupported recurring destination');
    const current=eventView.active(g.backup.events);
    eventView.noActiveRecurrences(g.backup.events);
    // Do not modify the integrity-checked downloadable JSON backup.
    // Transactions and their authorization see only live appointments.
    return {...g,eventCount:current.length,
       backup:{...g.backup,events:current}};
  }
  async function check(events,g,s) {
    const p=planner.plan(events,g.backup.events,s.history,{
       calendarId,completeOutlook:true,completeGoogle:true
    });
    for(const k of ['ambiguous','conflict','verifyMissing','adopt','updateCandidate'])
       if(p.counts[k])throw Error('Import blocked by '+k+' ('+p.counts[k]+')');
    const active=Object.entries(s.history.entries).filter(([uid,e])=>e.state==='active');
    const excluded=Object.values(s.history.entries).filter(e=>e.state==='excluded').length;
    if(active.length+excluded+p.counts.add!==events.length)
       throw Error('History does not account for all Outlook appointments');
    // Every existing Google event must be tracked in this history, with no
    // unrecognized events. This is a FIRST import, not general two-way sync.
    if(g.backup.events.length!==active.length)
       throw Error('Unexpected Google events in destination');
    const ids=new Set(active.map(([uid,e])=>e.googleId));
    if(ids.size!==active.length||
       g.backup.events.some(e=>!ids.has(e.id)))
       throw Error('Unmapped Google event exists; import stopped');
    return {plan:p,active:active.length,excluded};
  }
  async function verifyBackup(saved,g) {
    const b=await backupVerifier.verifySelection(saved,calendarId,backupTool);
    if(b.activeEventCount!==0||!b.checksum)
       throw Error('Original empty-calendar backup required');
    if(g.calendar.summary!==b.calendarName||
       g.calendar.accessRole!==saved.calendar.accessRole)
       throw Error('Google destination identity or access changed');
    return b;
  }
  function permit(b,g,events) {
    return {schema:1,userApproved:true,accountId,calendarId,
       calendarName:b.calendarName,
       destination:{id:calendarId,summary:b.calendarName,
         accessRole:g.calendar.accessRole},
       backup:{verified:true,accountId,calendarId,
         backupId:'local-sha256:'+b.checksum,checksum:b.checksum,
         eventCount:0},
       scan:{completeOutlook:true,completeGoogle:true,
         outlookCount:events.length,googleCount:g.eventCount}};
  }
  async function inspect(savedBackup) {
    const events=await source();
    // Independent read-only snapshots can be acquired concurrently.
    const [g,s]=await Promise.all([live(),state()]);
    const b=await verifyBackup(savedBackup,g);
    const info=await check(events,g,s);
    return {calendarName:b.calendarName,outlookCount:events.length,
      imported:info.active,excluded:info.excluded,
      remaining:info.plan.counts.add,allDay:events.filter(e=>
         shape.kind(e)==='all-day').length,
      headId:s.head.fileId,sourceKey:sourceKey(events)};
  }
  async function run({savedBackup,approved,review,onProgress,maxCreates=170}) {
    if(approved!==true||!review?.headId||!review?.sourceKey||
       !Number.isSafeInteger(maxCreates)||maxCreates<1||maxCreates>170)
       throw Error('Reviewed import and explicit batch approval required');
    if(running)throw Error('Batch import already running');
    running=true;
    let created=0;
    try {
      // Refresh Outlook once at the start; Google and journal are rescanned
      // before EVERY event to check intervening manual edits/deletions.
      const events=await source();
      if(sourceKey(events)!==review.sourceKey)
         throw Error('Outlook changed since import review');
      const first=await state();
      if(first.head.fileId!==review.headId)
         throw Error('History changed since import review; review again');
      for(let n=0;n<maxCreates;n++) {
        let g,s,b,info;
        try {
          // Read Google and Drive concurrently; both must pass every
          // existing authorization and consistency check before any write.
          [g,s]=await Promise.all([live(),state()]);
          b=await verifyBackup(savedBackup,g);
          info=await check(events,g,s);
        }catch(e){return {state:'halted',created,reason:e.message||String(e)};}
        if(!info.plan.actions.add.length)
          return {state:'complete',created,total:info.active,remaining:0};
        const next=info.plan.actions.add[0];
        const event=events.find(e=>e.uid===next.uid);
        if(!event)return {state:'halted',created,reason:'Planned identity vanished'};
        const authorization=permit(b,g,events);
        try{writeGate.assertAuthorized(authorization,accountId,calendarId);}
        catch(e){return {state:'halted',created,reason:'Authorization failed'};}
        let result;
        try {
          result=await transactionFactory(authorization).create(event,events,
             g.backup.events,{completeOutlook:true,completeGoogle:true});
        }catch(e) {
          return {state:'halted',created,reason:'Transaction stopped: '+(e.message||String(e))};
        }
        if(result?.state!=='created-and-mapped'||!result.headId)
          return {state:'halted',created,reason:result?.reason||result?.state||
             'Unconfirmed event outcome; do not blindly retry'};
        created++;
        if(typeof onProgress==='function')
          onProgress({created,total:events.length,remaining:events.length-
             info.excluded-info.active-created,last:event.summary});
      }
      // After the final attempt, verify the live calendar and every persisted
      // mapping before claiming the full import is complete.
      try {
        const [finalGoogle,finalState]=await Promise.all([live(),state()]);
        await verifyBackup(savedBackup,finalGoogle);
        const finalInfo=await check(events,finalGoogle,finalState);
        if(finalInfo.plan.counts.add===0)
          return {state:'complete',created,total:finalInfo.active,remaining:0};
        return {state:'limit-reached',created,
          remaining:finalInfo.plan.counts.add,
          reason:'Approved batch limit reached; re-review to continue'};
      }catch(e){
        return {state:'halted',created,
          reason:'Final verification failed: '+(e.message||String(e))};
      }
    }finally{running=false;}
  }
  return {inspect,run};
}
const api={makeBatch,sourceKey};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeInitialBatch=api;
})(typeof window!=='undefined'?window:globalThis);
