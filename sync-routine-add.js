// Explicitly-approved routine NEW-appointment synchronization.
// Reuses proven durable one-event transaction; does not PATCH or DELETE.
// A fresh, verified pre-write backup of the CURRENT destination (not the
// initial empty-calendar backup) authorizes creation after a read-only review.
(function(root){
'use strict';
const eventView=typeof module!=='undefined'&&module.exports?
 require('./sync-google-event-view.js'):root.CalendarBridgeGoogleEventView;
const shape=typeof module!=='undefined'&&module.exports?
 require('./sync-event-shape.js'):root.CalendarBridgeEventShape;
function makeAdd({accountId,calendarId,deviceId,outlookPreview,parseICS,
 captureGoogle,store,journal,planner,backupTool,writeGate,
 transactionFactory}){
 if(!accountId||!calendarId||calendarId==='primary'||!deviceId||
   typeof outlookPreview!=='function'||typeof parseICS!=='function'||
   typeof captureGoogle!=='function'||!store||!journal||!planner||
   !backupTool||typeof backupTool.verify!=='function'||!writeGate||
   typeof transactionFactory!=='function')
    throw Error('Routine import dependencies unavailable');
 let busy=false;
 async function source(){
   const r=await outlookPreview();
   if(r?.success!==true||r.delivery!=='preview'||
      !Number.isSafeInteger(r.eventCount)||r.eventCount<1||
      r.skippedCount!==0||typeof r.ics!=='string')
       throw Error('Outlook export incomplete');
   const events=parseICS(r.ics);
   if(!Array.isArray(events)||events.length!==r.eventCount)
       throw Error('Outlook counts disagree');
   const seen=new Set();
   for(const e of events){
     shape.kind(e);
     if(seen.has(e.uid))throw Error('Duplicate Outlook UID');
     seen.add(e.uid);
   }
   return events;
 }
 async function capture(){
   const g=await captureGoogle(calendarId);
   if(g?.calendar?.id!==calendarId||
      !['owner','writer'].includes(g.calendar.accessRole)||
      g.backup?.calendar?.id!==calendarId||
      !Array.isArray(g.backup.events)||g.backup.events.length!==g.eventCount||
      typeof g.sha256!=='string'||!/^[a-f0-9]{64}$/.test(g.sha256)||
      g.backup.checksum?.value!==g.sha256)
      throw Error('Google calendar full snapshot invalid');
   await backupTool.verify(g.backup);
   eventView.noActiveRecurrences(g.backup.events);
   const active=eventView.active(g.backup.events);
   return {...g,eventCount:active.length,
      backup:{...g.backup,events:active}};
 }
 async function history(){
   const s=await store.read(accountId,calendarId);
   if(s?.state!=='loaded'||!s.head?.fileId||!s.history)
      throw Error('Missing durable history');
   journal.validHistory(s.history);
   planner.validateHistory(s.history,calendarId);
   if(s.history.accountId!==accountId||
      s.history.calendarId!==calendarId||
      s.history.writerDeviceId!==deviceId)
      throw Error('Wrong history owner');
   return s;
 }
 function inspectPlan(events,g,s){
   const p=planner.plan(events,g.backup.events,s.history,{
     calendarId,completeOutlook:true,completeGoogle:true
   });
   // First routine release: fail closed on all unresolved updates or
   // manual Google edits rather than allow an unrelated add to mask them.
   for(const key of ['conflict','verifyMissing','ambiguous','adopt',
      'updateCandidate'])
      if(p.counts[key])throw Error('Resolve '+key+' before adding events');
   const existing=new Set(Object.values(s.history.entries)
     .filter(e=>e.state==='active'||e.state==='excluded')
     .map(e=>e.googleId).filter(Boolean));
   if(g.backup.events.some(e=>!existing.has(e.id)))
      throw Error('Untracked Google appointment; review before syncing');
   return p;
 }
 async function inspect(){
   const events=await source(),g=await capture(),s=await history();
   const plan=inspectPlan(events,g,s);
   return {calendarName:g.calendar.summary,
     newCount:plan.counts.add,unchanged:plan.counts.unchanged,
     headId:s.head.fileId,
     outlookDigest:JSON.stringify(events.map(e=>[
       e.uid,e.summary,e.location||'',e.start,e.end
     ]).sort((a,b)=>a[0].localeCompare(b[0])))};
 }
 async function run({review,approved,onProgress,maxCreates=25}){
   if(!review?.headId||!review?.outlookDigest||approved!==true||
     !Number.isSafeInteger(maxCreates)||maxCreates<1||maxCreates>25)
      throw Error('Explicitly approved routine sync review required');
   if(busy)throw Error('Routine sync already in progress');
   busy=true;
   let created=0;
   try{
     const events=await source();
     const digest=JSON.stringify(events.map(e=>[
       e.uid,e.summary,e.location||'',e.start,e.end
     ]).sort((a,b)=>a[0].localeCompare(b[0])));
     if(digest!==review.outlookDigest)
       throw Error('Outlook appointments changed since review');
     const first=await history();
     if(first.head.fileId!==review.headId)
       throw Error('History changed since review');
     for(let i=0;i<maxCreates;i++){
       let g,s,p;
       try{
         g=await capture();s=await history();
         p=inspectPlan(events,g,s);
       }catch(e){return {state:'halted',created,reason:e.message};}
       if(!p.actions.add.length)
         return {state:'complete',created};
       const next=p.actions.add[0];
       const entry=events.find(e=>e.uid===next.uid);
       const auth={
         schema:1,userApproved:true,accountId,calendarId,
         calendarName:g.calendar.summary,
         destination:{id:calendarId,summary:g.calendar.summary,
           accessRole:g.calendar.accessRole},
         backup:{verified:true,accountId,calendarId,
           backupId:'current-sha256:'+g.sha256,
           checksum:g.sha256,eventCount:g.eventCount},
         scan:{completeOutlook:true,completeGoogle:true,
           outlookCount:events.length,googleCount:g.eventCount}
       };
       try{
         writeGate.assertAuthorized(auth,accountId,calendarId);
         const result=await transactionFactory(auth).create(entry,events,
           g.backup.events,{completeOutlook:true,completeGoogle:true});
         if(result?.state!=='created-and-mapped'||!result.headId)
           return {state:'halted',created,reason:result?.reason||
             result?.state||'Uncertain creation; inspect history'};
       }catch(e){
         return {state:'halted',created,reason:e.message||String(e)};
       }
       created++;
       if(onProgress)onProgress({created,last:entry.summary});
     }
     // Full final reconciliation before declaring completion.
     try {
       const g=await capture(),s=await history();
       const plan=inspectPlan(events,g,s);
       return plan.actions.add.length===0?
         {state:'complete',created}:
         {state:'limit-reached',created,remaining:plan.actions.add.length};
     }catch(e){return {state:'halted',created,reason:e.message};}
   }finally{busy=false;}
 }
 return {inspect,run};
}
const api={makeAdd};
if(typeof module!=='undefined'&&module.exports)module.exports=api;
root.CalendarBridgeRoutineAdd=api;
})(typeof window!=='undefined'?window:globalThis);
