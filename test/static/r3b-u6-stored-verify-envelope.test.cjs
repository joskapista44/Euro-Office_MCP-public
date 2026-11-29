'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const cp=require('node:child_process');
const path=require('node:path');
const {storedVerifyEnvelope}=require('../../src/server/write-stored-verify.cjs');

test('R3b U6 envelope: both format receipts preserve order, scope, skipped and mismatch evidence',()=>{
  const e=storedVerifyEnvelope({preservation:{scope:'BOUNDED',notProven:['original']}});
  assert.deepEqual(e.unresolved('UNCERTAIN','read-incomplete',7,['skipped']),{
    status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'BOUNDED',
    notProven:['original','skipped'],overheadMs:7,failureReason:'read-incomplete'
  });
  assert.deepEqual(e.resolved('MISMATCH',8,['skipped'],['value:wrong','format:wrong']),{
    status:'MISMATCH',scope:'requested-post-state',preservationScope:'BOUNDED',
    notProven:['original','skipped','stored-poststate-mismatch:value:wrong','stored-poststate-mismatch:format:wrong'],
    overheadMs:8,failureReason:null
  });
  assert.deepEqual(e.resolved('VERIFIED',9,[]),{
    status:'VERIFIED',scope:'requested-post-state',preservationScope:'BOUNDED',
    notProven:['original'],overheadMs:9,failureReason:null
  });
});
test('R3b U6 envelope: absent preservation is null and never creates evidence',()=>{
  const e=storedVerifyEnvelope({});
  assert.deepEqual(e.unresolved('NOT_APPLICABLE','no-confirmed-save:none',0),{
    status:'NOT_APPLICABLE',scope:'requested-post-state',preservationScope:null,
    notProven:[],overheadMs:0,failureReason:'no-confirmed-save:none'
  });
});
test('R3b U6 envelope: isolated import loads neither format adapter nor WRITE handler',()=>{
  const code="require('./src/server/write-stored-verify.cjs');process.stdout.write(JSON.stringify(Object.keys(require.cache).filter(p=>p.includes('/src/')).map(p=>p.split('/src/')[1])));";
  const r=cp.spawnSync(process.execPath,['-e',code],{cwd:path.resolve(__dirname,'../..'),encoding:'utf8'});
  assert.equal(r.status,0,r.stderr);
  assert.deepEqual(JSON.parse(r.stdout),['server/write-stored-verify.cjs']);
});

test('R3b U6 envelope: exhaustive deterministic differential against pre-U6 receipt expressions',()=>{
  const scopes=[undefined,null,'FULL','BOUNDED'];
  const inherit=[undefined,[],['first'],['first','second']];
  const skipped=[[],['skipped'],['skipped','other']];
  const diffs=[[],['text:changed'],['text:changed','style:changed']];
  const statuses=['VERIFIED','MISMATCH'];
  let count=0;
  for(const scope of scopes)for(const prior of inherit)for(const skip of skipped)for(const diff of diffs)for(const status of statuses){
    const r={persistence:{state:'FORCESAVE_CONFIRMED'},preservation:{scope,notProven:prior}};
    const preservationScope=(r.preservation&&r.preservation.scope)||null;
    const inheritedNotProven=(r.preservation&&r.preservation.notProven)||[];
    const overheadMs=17;
    const expected=status==='MISMATCH'
      ? {status:'MISMATCH',scope:'requested-post-state',preservationScope,notProven:[...inheritedNotProven,...skip,...diff.map(x=>`stored-poststate-mismatch:${x}`)],overheadMs,failureReason:null}
      : {status:'VERIFIED',scope:'requested-post-state',preservationScope,notProven:[...inheritedNotProven,...skip],overheadMs,failureReason:null};
    const actual=storedVerifyEnvelope(r).resolved(status,overheadMs,skip,diff);
    // VERIFIED callers never supply diffs; enforce their actual call contract.
    if(status==='VERIFIED'&&diff.length)continue;
    assert.equal(JSON.stringify(actual),JSON.stringify(expected));
    count++;
  }
  assert.equal(count,192);
});
test('R3b U6 envelope: deterministic unresolved differential preserves field order',()=>{
  const statuses=['UNCERTAIN','NOT_APPLICABLE'];
  const reasons=['read-incomplete','open-failed','key-not-rotated','no-confirmed-save:none'];
  let count=0;
  for(const status of statuses)for(const reason of reasons)for(const prior of [[],['inherited']])for(const skip of [[],['skipped']]){
    const r={preservation:{scope:'FULL',notProven:prior}};
    const expected={status,scope:'requested-post-state',preservationScope:'FULL',notProven:[...prior,...skip],overheadMs:13,failureReason:reason};
    const actual=storedVerifyEnvelope(r).unresolved(status,reason,13,skip);
    assert.equal(JSON.stringify(actual),JSON.stringify(expected));
    count++;
  }
  assert.equal(count,32);
});
