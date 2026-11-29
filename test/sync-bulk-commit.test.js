'use strict';
const assert=require('node:assert/strict');
const {webcrypto}=require('node:crypto');
const fs=require('node:fs');
const Commit=require('../sync-bulk-commit.js');
const Safety=require('../sync-create-safety.js');
const Planner=require('../sync-planner.js');
const Journal=require('../history-journal.js');
const accountId='user@example.com',calendarId='user@example.com',deviceId='browser-one';
const copy=x=>JSON.parse(JSON.stringify(x));
const event=i=>({uid:'shift-'+i,summary:'ER shift '+i,location:'Hershey',
 start:'2027-02-01T12:00:00.000Z',end:'2027-02-01T20:00:00.000Z'});
async function rig(mode='normal',size=5){
 const events=Array.from({length:size},(_,i)=>event(i));
 let history={version:1,accountId,calendarId,writerDeviceId:deviceId,entries:{}};
 for(const e of events)history.entries[e.uid]={
  state:'pending',googleId:await Safety.eventId(accountId,calendarId,e.uid,webcrypto.subtle),
  requested:{summary:e.summary,location:e.location,start:e.start,end:e.end}};
 const idFor=uid=>history.entries[uid]?.googleId;
 const google=new Map(events.map(e=>{
  const id=idFor(e.uid);
  return [id,{id,summary:e.summary,location:e.location,
   start:{dateTime:e.start},end:{dateTime:e.end},
   extendedProperties:{private:{calendarBridge:'v1',calendarBridgeUid:e.uid}}}];
 }));
 let head='h0',appends=0,reads=0,gets=0;
 const store={
  async read(){reads++;return {state:'loaded',head:{fileId:head},history:copy(history)};},
  async append(expected,next){
   assert.equal(expected,head);
   appends++;
   if(mode==='drive-failed')throw Error('Drive unavailable');
   history=copy(next);head='h'+appends;
   if(mode==='lost-response')throw Error('Upload response lost');
   const final=copy(history);
   if(mode==='tamper')final.entries[events[0].uid].lastSynced.summary='Wrong';
   const verifiedState={state:'loaded',head:{fileId:head},history:final};
   return mode==='fallback'?{fileId:head}:{fileId:head,verifiedState};
  }
 };
 const reader={async getById(id){
  gets++;
  const g=google.get(id);
  return g?{state:'found',event:copy(g)}:{state:'not-found-unconfirmed',status:404};
 }};
 const committer=Commit.makeCommitter({accountId,calendarId,deviceId,store,journal:Journal,
  planner:Planner,reader,subtle:webcrypto.subtle,
  runExclusive:async(a,c,fn)=>{assert.equal(a,accountId);assert.equal(c,calendarId);return fn();}});
 return {events,committer,google,get head(){return head},get history(){return history},
  get appends(){return appends},get reads(){return reads},get gets(){return gets},
  mutate(fn){history=fn(copy(history));head='other';}};
}
(async()=>{
 const a=await rig('normal',10);
 const r=await a.committer.commit({uids:a.events.map(x=>x.uid),expectedHeadId:'h0'});
 assert.equal(r.state,'mapped-durable');
 assert.equal(r.mapped.length,10);
 assert.equal(a.appends,1,'ten mappings must consume exactly one Drive append');
 assert.equal(a.gets,10,'every event gets an authoritative Google GET');
 assert.equal(a.reads,1,'reuse already verified Drive state');
 assert.equal(Object.values(a.history.entries).filter(x=>x.state==='active').length,10);
 assert.equal(a.history.entries['shift-0'].lastSynced.summary,'ER shift 0');
 await assert.rejects(a.committer.commit({uids:['shift-0'],expectedHeadId:r.headId}),
  /Only persisted pending/);
 assert.equal(a.appends,1);
 const partial=await rig('normal',5);
 const pr=await partial.committer.commit({uids:['shift-0','shift-2'],expectedHeadId:'h0'});
 assert.equal(pr.mapped.length,2);
 assert.equal(partial.history.entries['shift-1'].state,'pending');
 assert.equal(partial.history.entries['shift-4'].state,'pending');
 assert.equal(partial.appends,1);
 const rest=await partial.committer.commit({
  uids:['shift-1','shift-3','shift-4'],expectedHeadId:pr.headId});
 assert.equal(rest.mapped.length,3);
 assert.equal(partial.appends,2);
 const missing=await rig('normal',3);
 missing.google.delete(missing.history.entries['shift-1'].googleId);
 await assert.rejects(missing.committer.commit({
  uids:['shift-0','shift-1','shift-2'],expectedHeadId:'h0'}),/not independently confirmed/);
 assert.equal(missing.appends,0,'partial Google verification must not write history');
 assert.equal(Object.values(missing.history.entries).filter(e=>e.state==='pending').length,3);
 const edited=await rig('normal',2);
 edited.google.get(edited.history.entries['shift-1'].googleId).summary='Changed in Google';
 await assert.rejects(edited.committer.commit({
  uids:['shift-0','shift-1'],expectedHeadId:'h0'}),/Google event was changed/);
 assert.equal(edited.appends,0);
 const stolen=await rig('normal',2);
 stolen.google.get(stolen.history.entries['shift-0'].googleId)
  .extendedProperties.private.calendarBridgeUid='wrong';
 await assert.rejects(stolen.committer.commit({
  uids:['shift-0'],expectedHeadId:'h0'}),/ownership marker/);
 assert.equal(stolen.appends,0);
 const wrong=await rig('normal',2);
 wrong.mutate(h=>h);
 await assert.rejects(wrong.committer.commit({
  uids:['shift-0'],expectedHeadId:'h0'}),/History changed/);
 assert.equal(wrong.gets,0);assert.equal(wrong.appends,0);
 const altered=await rig('normal',2);
 altered.mutate(h=>{h.entries['shift-0'].googleId='fake';return h;});
 await assert.rejects(altered.committer.commit({
  uids:['shift-0'],expectedHeadId:'other'}),/ID mismatch/);
 assert.equal(altered.gets,0);
 const failed=await rig('drive-failed',3);
 await assert.rejects(failed.committer.commit({
  uids:['shift-0','shift-1'],expectedHeadId:'h0'}),/Drive unavailable/);
 assert.equal(failed.history.entries['shift-0'].state,'pending');
 const lost=await rig('lost-response',2);
 await assert.rejects(lost.committer.commit({uids:['shift-0'],expectedHeadId:'h0'}),
  /response lost/);
 assert.equal(lost.history.entries['shift-0'].state,'active');
 await assert.rejects(lost.committer.commit({uids:['shift-0'],expectedHeadId:'h0'}),
  /History changed/);
 const fallback=await rig('fallback',2);
 await fallback.committer.commit({uids:['shift-0'],expectedHeadId:'h0'});
 assert.equal(fallback.reads,2);
 const tamper=await rig('tamper',2);
 await assert.rejects(tamper.committer.commit({uids:['shift-0'],expectedHeadId:'h0'}),
  /differs from verified/);
 const invalid=await rig();
 await assert.rejects(invalid.committer.commit({uids:['shift-0','shift-0'],
  expectedHeadId:'h0'}),/Unique pending/);
 await assert.rejects(invalid.committer.commit({uids:[],expectedHeadId:'h0'}),/Unique pending/);
 await assert.rejects(invalid.committer.commit({uids:Array.from({length:11},(_,i)=>'x'+i),
  expectedHeadId:'h0'}),/Unique pending/);
 assert.equal(invalid.appends,0);
 const source=fs.readFileSync('sync-bulk-commit.js','utf8');
 assert.doesNotMatch(source,/\bfetch\s*\(|chrome\.|insertOnce|patchOnce|method:\s*['"]POST/);
 console.log('Grouped commit: ten verified GETs to one snapshot, partial sets, fail-closed recovery, no Calendar writes passed');
})().catch(e=>{console.error(e);process.exitCode=1});
