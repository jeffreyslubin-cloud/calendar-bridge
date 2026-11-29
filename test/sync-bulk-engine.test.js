'use strict';
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const fs=require('node:fs');
const Engine=require('../sync-bulk-engine.js');
const Bulk=require('../sync-bulk-planner.js');
const Stager=require('../sync-bulk-intent.js');
const Committer=require('../sync-bulk-commit.js');
const Safety=require('../sync-create-safety.js');
const Journal=require('../history-journal.js');
const Planner=require('../sync-planner.js');
const Recovery=require('../sync-create-recovery.js');
const accountId='user@example.com',calendarId=accountId,deviceId='one-browser';
const copy=x=>JSON.parse(JSON.stringify(x));
function event(i){return {uid:'shift-'+i,summary:'ER shift '+i,location:'Hershey',
 start:new Date(Date.UTC(2027,1,1+i,12)).toISOString(),
 end:new Date(Date.UTC(2027,1,1+i,20)).toISOString()};}
function google(e,id){return {id,summary:e.summary,location:e.location,
 start:{dateTime:e.start},end:{dateTime:e.end},
 extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:e.uid}}};}
function rig(n=170,mode='normal'){
 let history={version:1,accountId,calendarId,writerDeviceId:deviceId,entries:{}};
 let head='h0',appends=0,posts=0,groupPosts=0,gets=0,googleScans=0,outlookScans=0;
 const source=Array.from({length:n},(_,i)=>event(i)),calendar=new Map();
 const store={
  async read(){return {state:'loaded',head:{fileId:head},history:copy(history)};},
  async append(expected,next){
   assert.equal(expected,head);
   appends++;
   history=copy(next);head='h'+appends;
   return {fileId:head,verifiedState:{
    state:'loaded',head:{fileId:head},history:copy(history)}};
  }
 };
 const reader={async getById(id){
  gets++;
  return calendar.has(id)?{state:'found',event:copy(calendar.get(id))}:
    {state:'not-found-unconfirmed',status:404};
 }};
 const lock=async(a,c,fn)=>fn();
 const stager=Stager.makeStager({accountId,calendarId,deviceId,store,
  journal:Journal,planner:Planner,subtle:webcrypto.subtle,runExclusive:lock});
 const committer=Committer.makeCommitter({accountId,calendarId,deviceId,store,
  journal:Journal,planner:Planner,reader,subtle:webcrypto.subtle,runExclusive:lock});
 const writer={async insertGroup({pending,events,verifiedHeadId}){
  groupPosts++;
  assert.equal(verifiedHeadId,head);
  assert.equal(pending.length,events.length);
  const results=[];
  for(let i=0;i<pending.length;i++){
   posts++;
   const p=pending[i],e=events[i];
   assert.equal(e.id,p.googleId);
   if(mode==='partial'&&i===1){
    results.push({uid:p.uid,googleId:p.googleId,state:'unknown-outcome',reason:'rate-limit'});
    continue;
   }
   calendar.set(e.id,copy(e));
   results.push({uid:p.uid,googleId:p.googleId,state:'insert-reported-success'});
  }
  return {state:results.every(r=>r.state==='insert-reported-success')?
    'reported-success':'unconfirmed',results};
 }};
 const engine=Engine.makeEngine({accountId,calendarId,deviceId,store,
  journal:Journal,reader,stager,committer,writer,subtle:webcrypto.subtle,
  runExclusive:async fn=>fn(),
  readOutlook:async()=>{outlookScans++;return {complete:true,events:copy(source)};},
  readGoogle:async()=>{googleScans++;return {
    complete:true,calendarId,accessRole:'owner',events:copy([...calendar.values()])};}});
 return {engine,source,calendar,get history(){return history},
  get head(){return head},get appends(){return appends},
  get posts(){return posts},get groupPosts(){return groupPosts},
  get gets(){return gets},get googleScans(){return googleScans},
  get outlookScans(){return outlookScans},
  mutateGoogle(fn){fn(calendar);},
  mutateHistory(fn){history=fn(copy(history));head='changed';}};
}
(async()=>{
 {
  const a=rig(170);
  const review=await a.engine.inspect();
  assert.equal(review.ready,true);assert.equal(review.newCount,170);
  assert.equal(review.proposed.length,170,'review must list every proposed appointment');
  assert.equal(new Set(review.proposed.map(e=>e.uid)).size,170);
  const progress=[];
  const result=await a.engine.run({review,approved:true,
   onProgress:p=>progress.push(p)});
  assert.deepEqual({state:result.state,created:result.created,groups:result.groups},
    {state:'complete',created:170,groups:17});
  assert.equal(a.groupPosts,17);
  assert.equal(a.posts,170);
  assert.equal(a.appends,34,'17 pending snapshots + 17 confirmed snapshots');
  assert.equal(a.calendar.size,170);
  assert.equal(Object.values(a.history.entries).filter(x=>x.state==='active').length,170);
  assert.equal(a.outlookScans,2,'Outlook scanned during review and once during apply');
  assert.ok(a.googleScans<=20,'Google scanned per group, not per appointment');
  assert.equal(progress.length,17);
  const again=await a.engine.inspect();
  assert.equal(again.newCount,0);
  const second=await a.engine.run({review:again,approved:true});
  assert.equal(second.state,'complete');assert.equal(second.created,0);
  assert.equal(a.appends,34);assert.equal(a.posts,170);
  console.log('✓ 170 imports in 17 group POSTs and 34 Drive commits; rerun creates no duplicates');
 }
 {
  const a=rig(13),review=await a.engine.inspect();
  const first=await a.engine.run({review,approved:true,maxGroups:1});
  assert.equal(first.state,'limit-reached');assert.equal(first.created,10);
  assert.equal(first.remaining,3);
  const nextReview=await a.engine.inspect();
  const second=await a.engine.run({review:nextReview,approved:true});
  assert.equal(second.state,'complete');assert.equal(second.created,3);
  assert.equal(a.posts,13);assert.equal(a.appends,4);
  console.log('✓ bounded batches resume safely from fresh history');
 }
 {
  const a=rig(5,'partial'),review=await a.engine.inspect();
  const result=await a.engine.run({review,approved:true});
  assert.equal(result.state,'halted');assert.equal(result.created,4);
  assert.equal(result.pending,1);
  assert.equal(a.appends,2);
  assert.equal(Object.values(a.history.entries).filter(x=>x.state==='pending').length,1);
  assert.equal(a.calendar.size,4);
  const again=await a.engine.inspect();
  assert.equal(again.ready,false);
  assert.ok(again.blockers.includes('pending-history'));
  await assert.rejects(a.engine.run({review,approved:true}),/changed since review/);
  await assert.rejects(a.engine.run({review:again,approved:true}),/approval/);
  assert.equal(a.groupPosts,1);
  console.log('✓ partial failure commits verified subset and blocks further POST');
 }
 {
  const a=rig(3),review=await a.engine.inspect();
  a.mutateGoogle(map=>map.set('manual-event',{
   id:'manual-event',summary:'Personal',start:{dateTime:'2027-03-02T12:00:00.000Z'},
   end:{dateTime:'2027-03-02T13:00:00.000Z'}}));
  await assert.rejects(a.engine.run({review,approved:true}),/changed since review/);
  assert.equal(a.posts,0);assert.equal(a.appends,0);
 }
 {
  const a=rig(3),review=await a.engine.inspect();
  a.mutateHistory(h=>h);
  await assert.rejects(a.engine.run({review,approved:true}),/changed since review/);
  assert.equal(a.posts,0);
 }
 {
  const a=rig(4),review=await a.engine.inspect();
  await assert.rejects(a.engine.run({review,approved:false}),/approval/);
  await assert.rejects(a.engine.run({review:{...review,calendarId:'wrong'},approved:true}),/approval/);
  assert.equal(a.posts,0);assert.equal(a.appends,0);
 }
 {
  const a=rig(4),review=await a.engine.inspect();
  assert.equal(review.proposed.length,4);
  await assert.rejects(a.engine.run({review:{...review,proposed:review.proposed.slice(0,3)},
    approved:true}),/Complete exact-appointment approval list/);
  const substituted=await a.engine.run({review:{...review,
    proposed:review.proposed.map((e,i)=>i===0?{...e,uid:'unknown'}:e)},
    approved:true});
  assert.equal(substituted.state,'halted');
  assert.match(substituted.reason,/Proposed appointments differ/);
  assert.equal(a.posts,0);assert.equal(a.appends,0);
  console.log('✓ missing or substituted proposal list cannot authorize writes');
 }
 {
  const a=rig(3),review=await a.engine.inspect();
  a.mutateGoogle(map=>map.set('manual-note',{
    id:'manual-note',summary:'Original',location:'',
    start:{dateTime:'2027-03-02T12:00:00.000Z'},
    end:{dateTime:'2027-03-02T13:00:00.000Z'}}));
  // Existing ID is unchanged, only the title differs after review.
  a.mutateGoogle(map=>map.set('manual-note',{...map.get('manual-note'),
    summary:'Manually changed'}));
  await assert.rejects(a.engine.run({review,approved:true}),/changed since review/);
  assert.equal(a.posts,0);
 }
 {
  const a=rig(4),review=await a.engine.inspect();
  // The owner manually changes an existing event without changing its ID.
  a.mutateGoogle(map=>map.set('existing',{
    id:'existing',summary:'Initial',location:'',
    start:{dateTime:'2027-02-20T12:00:00Z'},end:{dateTime:'2027-02-20T13:00:00Z'}
  }));
  const fresh=await a.engine.inspect();
  a.mutateGoogle(map=>map.get('existing').summary='Manual correction');
  await assert.rejects(a.engine.run({review:fresh,approved:true}),/changed since review/);
  assert.equal(a.posts,0);assert.equal(a.appends,0);
  console.log('✓ Google manual edit invalidates a stale review even when event IDs match');
 }
 {
  const a=rig(3);
  const mapped=a.source[0],excluded=a.source[1];
  const mappedId=await Safety.eventId(accountId,calendarId,mapped.uid,webcrypto.subtle);
  a.mutateHistory(h=>{
    h.entries[mapped.uid]={state:'active',googleId:mappedId,
      lastSynced:{summary:mapped.summary,location:mapped.location,
        start:mapped.start,end:mapped.end}};
    h.entries[excluded.uid]={state:'excluded',googleId:'old-deleted-google-id'};
    return h;
  });
  // Existing history entries are outside available Google scan; neither is new.
  const review=await a.engine.inspect();
  assert.equal(review.newCount,1);
  assert.equal(review.proposed[0].uid,a.source[2].uid);
  const result=await a.engine.run({review,approved:true});
  assert.equal(result.state,'complete');assert.equal(result.created,1);
  assert.equal(a.posts,1);
  assert.equal(a.history.entries[mapped.uid].state,'active');
  assert.equal(a.history.entries[excluded.uid].state,'excluded');
  console.log('✓ missing mapped and explicitly excluded events never get recreated');
 }
 {
  const a=rig(3);
  const mapped=a.source[0],excluded=a.source[1];
  const mappedId=await Safety.eventId(accountId,calendarId,mapped.uid,webcrypto.subtle);
  a.mutateHistory(h=>{
    h.entries[mapped.uid]={state:'active',googleId:mappedId,
      lastSynced:{summary:mapped.summary,location:mapped.location,
        start:mapped.start,end:mapped.end}};
    h.entries[excluded.uid]={state:'excluded',googleId:'intentionally-deleted'};
    return h;
  });
  a.mutateGoogle(map=>map.set(mappedId,{
    ...google(mapped,mappedId),summary:'MANUALLY CORRECTED IN GOOGLE'
  }));
  const review=await a.engine.inspect();
  assert.equal(review.newCount,1);
  assert.equal(review.counts.conflict,1);
  assert.equal(review.counts.excluded,1);
  const result=await a.engine.run({review,approved:true});
  assert.equal(result.state,'complete');
  assert.equal(result.created,1);
  assert.equal(a.calendar.get(mappedId).summary,'MANUALLY CORRECTED IN GOOGLE');
  assert.equal(a.history.entries[mapped.uid].lastSynced.summary,mapped.summary);
  assert.equal(a.history.entries[excluded.uid].state,'excluded');
  assert.equal(a.posts,1);
  console.log('✓ manual Google edits and excluded deletions preserved during bulk writes');
 }
 {
  const a=rig(5,'partial'),review=await a.engine.inspect();
  const result=await a.engine.run({review,approved:true});
  assert.equal(result.state,'halted');
  assert.equal(a.history.entries['shift-1'].state,'pending');
  const rerun=await a.engine.inspect();
  assert.equal(rerun.ready,false);
  await assert.rejects(a.engine.run({review:rerun,approved:true}),/approval/);
  assert.equal(a.groupPosts,1);
  console.log('✓ unknown partial batch cannot be automatically retried');
 }
 {
  const src=fs.readFileSync('sync-bulk-engine.js','utf8');
  assert.doesNotMatch(src,/\bfetch\s*\(|chrome\.|\bsetTimeout\b/);
  assert.match(fs.readFileSync('popup.html','utf8'),/sync-bulk-engine\.js/);
  assert.match(fs.readFileSync('popup.html','utf8'),/bulkLiveApprove/);
 }
 console.log('All isolated end-to-end bulk-engine integration tests passed');
})().catch(e=>{console.error(e);process.exitCode=1});
