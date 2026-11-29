'use strict';
const assert=require('node:assert/strict');
const fs=require('node:fs');
const Bulk=require('../sync-bulk-planner.js');
const Planner=require('../sync-planner.js');
const cid='account@example.com';
const start='2027-01-05T11:00:00.000Z',end='2027-01-05T19:00:00.000Z';
const e=(uid,summary='ER shift')=>({uid,summary,location:'Hershey',start,end});
const g=(id,src)=>({id,summary:src.summary,location:src.location,
 start:{dateTime:src.start},end:{dateTime:src.end},
 extendedProperties:{private:{calendarBridge:'v1'}}});
const mapped=(id,src)=>({state:'active',googleId:id,lastSynced:{
 summary:src.summary,location:src.location,start:src.start,end:src.end}});
const setup=(o={})=>({outlook:o.outlook||[e('one')],googleEvents:o.googleEvents||[],
 history:o.history||Planner.emptyHistory(cid),calendarId:cid,
 completeOutlook:true,completeGoogle:true});
{
 const result=Bulk.prepare(setup({outlook:[e('one'),e('two','Night shift')]}));
 assert.equal(result.ready,true);
 assert.equal(result.counts.add,2);
 assert.deepEqual(result.newEvents.map(x=>x.uid),['one','two']);
 assert.equal(result.counts.scannedOutlook,2);
 assert.equal(result.counts.scannedGoogle,0);
 assert.equal(result.newEvents[0].start,start);
}
{
 const saved=e('one'),cal=g('g1',saved);
 const history=Planner.emptyHistory(cid);
 history.entries.one=mapped('g1',saved);
 const result=Bulk.prepare(setup({
   outlook:[saved,e('two','Night shift')],googleEvents:[cal],history
 }));
 assert.equal(result.ready,true);
 assert.deepEqual(result.existing,['one']);
 assert.deepEqual(result.newEvents.map(x=>x.uid),['two']);
 assert.equal(result.counts.unchanged,1);
}
{
 const saved=e('one'),cal=g('g1',saved);
 const history=Planner.emptyHistory(cid);
 history.entries.one=mapped('g1',saved);
 history.entries.excluded={state:'excluded'};
 const result=Bulk.prepare(setup({
   outlook:[saved,e('excluded'),e('new','Night')],googleEvents:[cal],history
 }));
 assert.deepEqual(result.excluded,['excluded']);
 assert.deepEqual(result.newEvents.map(x=>x.uid),['new']);
}
{
 const saved=e('one'),history=Planner.emptyHistory(cid);
 history.entries.one=mapped('g1',saved);
 const edited=g('g1',{...saved,summary:'Manual Google correction'});
 const result=Bulk.prepare(setup({
   outlook:[saved,e('two','Night')],googleEvents:[edited],history
 }));
 assert.equal(result.ready,true);
 assert.deepEqual(result.conflicts,['one']);
 assert.deepEqual(result.newEvents.map(x=>x.uid),['two']);
}
{
 const saved=e('one'),history=Planner.emptyHistory(cid);
 history.entries.one=mapped('g1',saved);
 const result=Bulk.prepare(setup({
   outlook:[saved,e('two','Night')],history
 }));
 assert.deepEqual(result.missing,['one']);
 assert.deepEqual(result.newEvents.map(x=>x.uid),['two']);
}
{
 const cal=g('orphan',e('one'));
 const result=Bulk.prepare(setup({googleEvents:[cal]}));
 assert.equal(result.ready,false);
 assert.ok(result.blockers.includes('unapproved-adoption'));
 assert.ok(result.blockers.includes('unmapped-bridge-event'));
}
{
 const history=Planner.emptyHistory(cid);
 history.entries.old={state:'pending',googleId:'planned-id',requested:e('old')};
 const result=Bulk.prepare(setup({history}));
 assert.equal(result.ready,false);
 assert.deepEqual(result.pending,['old']);
 assert.ok(result.blockers.includes('pending-history'));
}
{
 const history=Planner.emptyHistory(cid);
 history.entries.old={state:'update-pending',googleId:'planned-id',
   requested:e('old'),before:e('old')};
 assert.ok(Bulk.prepare(setup({history})).blockers.includes('pending-history'));
}
{
 const duplicate=[e('one'),e('one')];
 assert.throws(()=>Bulk.prepare(setup({outlook:duplicate})),/Duplicate Outlook/);
 const ambiguous=Bulk.prepare(setup({
   outlook:[e('one'),e('two')],googleEvents:[{
    ...g('manual',e('three')),extendedProperties:{}
   }]
 }));
 assert.equal(ambiguous.ready,false);
 assert.ok(ambiguous.blockers.includes('ambiguous-identity'));
}
{
 const bad=setup();
 assert.throws(()=>Bulk.prepare({...bad,calendarId:'wrong'}),/history/);
 assert.throws(()=>Bulk.prepare({...bad,calendarId:'primary'}),/Resolved/);
 assert.throws(()=>Bulk.prepare({...bad,completeGoogle:false}),/Complete/);
 assert.throws(()=>Bulk.prepare({...bad,completeOutlook:false}),/Complete/);
 assert.throws(()=>Bulk.prepare({...bad,outlook:[{...e('one'),summary:''}]}),/Invalid source/);
 assert.throws(()=>Bulk.prepare({...bad,outlook:[{...e('one'),end:'2027-01-04'}]}),/Invalid event/);
 assert.throws(()=>Bulk.prepare({...bad,googleEvents:[{...g('g1',e('one')),recurrence:['RRULE:FREQ=DAILY']}]}),/recurring/);
}
{
 const cancelled={id:'exception',status:'cancelled',recurringEventId:'series',
   originalStartTime:{dateTime:start}};
 const result=Bulk.prepare(setup({googleEvents:[cancelled]}));
 assert.equal(result.counts.scannedGoogle,0);
 assert.deepEqual(result.newEvents.map(x=>x.uid),['one']);
}
{
 const src=fs.readFileSync('sync-bulk-planner.js','utf8');
 assert.doesNotMatch(src,/\bfetch\s*\(|chrome\.|insertOnce|append\s*\(/);
}
console.log('Bulk planner classification, pending/ambiguity blocking, validation, and read-only invariants passed');
