'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const { storedVerifyEnvelope, withStoredVerifyRead } = require('../../src/server/write-stored-verify.cjs');
// R3b U8: the DOCX stored-content verifier lives in docx-write-verify.cjs (docx-write-tools.cjs re-exports it)
const source=fs.readFileSync(path.resolve(__dirname,'../../src/server/docx-write-verify.cjs'),'utf8');
const start=source.indexOf('async function runDocxStoredContentVerify(');
const end=source.indexOf('\n/**\n * GH #479 U6',start);
assert.ok(start>=0&&end>start,'production DOCX verifier source boundary');
const body=source.slice(start,end);
const build=(deps={})=>new Function(
  'expectedParagraphsFromSteps','awaitKeyRotation','validateReadRequest','readOnce','FORMATS','textRunDiffs','productParagraphOf','storedVerifyEnvelope','withStoredVerifyRead',
  body+';return runDocxStoredContentVerify;'
)(
  deps.expectedParagraphsFromSteps||(()=>({targets:[],notProven:[]})),
  deps.awaitKeyRotation||(()=>{throw Error('unexpected rotation');}),
  deps.validateReadRequest||(()=>{throw Error('unexpected read validation');}),
  deps.readOnce||(()=>{throw Error('unexpected read');}),
  deps.FORMATS||{docx:{}},
  deps.textRunDiffs||(()=>{throw Error('unexpected diff');}),
  deps.productParagraphOf||(()=>{throw Error('unexpected paragraph lookup');}),
  storedVerifyEnvelope,
  withStoredVerifyRead
);
const v={fileId:'101',task:{verifyStoredContent:true,steps:[]}};
const r={persistence:{state:'FORCESAVE_CONFIRMED'},preservation:{scope:'FULL',notProven:['inherited']}};
const expected={targets:[{text:'hello'}],notProven:['unverified-step']};
const base={v,r,preKey:'old',configSource:{},now:()=>5,gate:{tryEnter(){throw Error('unexpected gate');}},createDriver(){throw Error('unexpected driver');}};
const hooks=(overrides={})=>({
  expectedParagraphsFromSteps:()=>expected,
  awaitKeyRotation:async()=>({rotated:true}),
  validateReadRequest:()=>({ok:true}),
  readOnce:async()=>({ok:true,result:{units:[{text:'hello'}]}}),
  productParagraphOf:(units,text)=>{assert.equal(text,'hello');return units[0];},
  textRunDiffs:()=>[],
  ...overrides
});
const driver=(events,openResult={ok:true},closeError=false)=>({
  async open(args){events.push('open:'+args.operation);return openResult;},
  async close(){events.push('close');if(closeError)throw Error('close failed');}
});
const runtime=(events,openResult={ok:true},closeError=false)=>({
  ...base,
  gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
  createDriver(format){events.push('create:'+format);return driver(events,openResult,closeError);}
});

test('R3b U6 DOCX production verifier: VERIFIED read closes driver before releasing lease',async()=>{
  const events=[];
  const verify=build(hooks({
    awaitKeyRotation:async()=>{events.push('rotate');return {rotated:true};},
    validateReadRequest:(format,args)=>{events.push('validate:'+args.operation);assert.equal(format,'docx');return {ok:true};},
    readOnce:async()=>{events.push('read');return {ok:true,result:{units:[{text:'hello'}]}};},
    productParagraphOf:(units,text)=>{events.push('paragraph');return units[0];},
    textRunDiffs:()=>{events.push('diff');return [];}
  }));
  const out=await verify(runtime(events));
  assert.deepEqual(events,['rotate','enter','create:docx','track','open:READ','validate:read_formatting','read','close','release','paragraph','diff']);
  assert.deepEqual(out,{status:'VERIFIED',scope:'requested-post-state',preservationScope:'FULL',notProven:['inherited','unverified-step'],overheadMs:0,failureReason:null});
});
test('R3b U6 DOCX production verifier: MISMATCH carries ordered prefixed diffs',async()=>{
  const events=[];
  const verify=build(hooks({textRunDiffs:()=>['text:changed','bold:changed']}));
  const out=await verify(runtime(events));
  assert.deepEqual(out,{status:'MISMATCH',scope:'requested-post-state',preservationScope:'FULL',notProven:['inherited','unverified-step','stored-poststate-mismatch:text:changed','stored-poststate-mismatch:bold:changed'],overheadMs:0,failureReason:null});
  assert.deepEqual(events,['enter','create:docx','track','open:READ','close','release']);
});
test('R3b U6 DOCX production verifier: refused READ validation is UNCERTAIN with cleanup',async()=>{
  const events=[];
  const verify=build(hooks({validateReadRequest:()=>({ok:false})}));
  const out=await verify(runtime(events));
  assert.equal(out.status,'UNCERTAIN');
  assert.equal(out.failureReason,'read-incomplete');
  assert.deepEqual(events,['enter','create:docx','track','open:READ','close','release']);
});
test('R3b U6 DOCX production verifier: failed READ is UNCERTAIN with cleanup',async()=>{
  const events=[];
  const verify=build(hooks({readOnce:async()=>({ok:false})}));
  const out=await verify(runtime(events));
  assert.equal(out.status,'UNCERTAIN');
  assert.equal(out.failureReason,'read-incomplete');
  assert.deepEqual(events,['enter','create:docx','track','open:READ','close','release']);
});
test('R3b U6 DOCX production verifier: close failure is swallowed but lease is released',async()=>{
  const events=[];
  const verify=build(hooks());
  const out=await verify(runtime(events,{ok:true},true));
  assert.equal(out.status,'VERIFIED');
  assert.deepEqual(events,['enter','create:docx','track','open:READ','close','release']);
});
test('R3b U6 DOCX production verifier: READ exception propagates after cleanup',async()=>{
  const events=[];
  const verify=build(hooks({readOnce:async()=>{throw Error('read failed');}}));
  await assert.rejects(()=>verify(runtime(events)),/read failed/);
  assert.deepEqual(events,['enter','create:docx','track','open:READ','close','release']);
});
test('R3b U6 DOCX production verifier: failed open does not call close but releases lease',async()=>{
  const events=[];
  const verify=build(hooks());
  const out=await verify(runtime(events,{ok:false}));
  assert.equal(out.failureReason,'open-failed');
  assert.deepEqual(events,['enter','create:docx','track','open:READ','release']);
});

test('R3b U6 DOCX production verifier: gate exception propagates before driver creation',async()=>{
  const verify=build(hooks());
  await assert.rejects(()=>verify({...base,gate:{tryEnter(){throw Error('gate exploded');}}}),/gate exploded/);
});
test('R3b U6 DOCX production verifier: driver creation exception releases lease',async()=>{
  const events=[];
  const verify=build(hooks());
  await assert.rejects(()=>verify({...runtime(events),createDriver(){events.push('create');throw Error('driver creation failed');}}),/driver creation failed/);
  assert.deepEqual(events,['enter','create','release']);
});
test('R3b U6 DOCX production verifier: open exception releases lease without close',async()=>{
  const events=[];
  const verify=build(hooks());
  await assert.rejects(()=>verify({...runtime(events),createDriver(){return {async open(){events.push('open');throw Error('open threw');},async close(){events.push('close');}};}}),/open threw/);
  assert.deepEqual(events,['enter','track','open','release']);
});
test('R3b U6 DOCX production verifier: missing key rotation propagates without gate access',async()=>{
  const verify=build(hooks({awaitKeyRotation:async()=>{throw Error('rotation unavailable');}}));
  await assert.rejects(()=>verify(base),/rotation unavailable/);
});
