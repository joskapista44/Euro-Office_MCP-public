'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const { storedVerifyEnvelope, withStoredVerifyRead } = require('../../src/server/write-stored-verify.cjs');
const source=fs.readFileSync(path.resolve(__dirname,'../../src/server/write-tools.cjs'),'utf8');

// The XLSX verifier is intentionally private. Extract only its function declaration
// from the real production source; do not add a new public export to enable testing.
const start=source.indexOf('async function runStoredContentVerify(');
const end=source.indexOf('\n/**\n * createWriteExecution(',start);
assert.ok(start>=0&&end>start,'production XLSX stored verifier source boundary');
const functionSource=source.slice(start,end);
const build=(deps={})=>new Function(
  'expectedCellsFromSteps','awaitKeyRotation','validateReadRequest','readOnce','FORMATS','rangeCovering','productCells','cellDiffs','storedVerifyEnvelope','withStoredVerifyRead',
  functionSource+'; return runStoredContentVerify;'
)(
  deps.expectedCellsFromSteps||(()=>({bySheet:{},notProven:[]})),
  deps.awaitKeyRotation||(()=>{throw Error('unexpected key rotation');}),
  deps.validateReadRequest||(()=>{throw Error('unexpected read validation');}),
  deps.readOnce||(()=>{throw Error('unexpected read');}),
  deps.FORMATS||{xlsx:{}},
  deps.rangeCovering||(()=>{throw Error('unexpected range');}),
  deps.productCells||(()=>{throw Error('unexpected product cells');}),
  deps.cellDiffs||(()=>{throw Error('unexpected cell diff');}),
  storedVerifyEnvelope,
  withStoredVerifyRead
);
const task=(verify=true)=>({fileId:'100',task:{verifyStoredContent:verify,steps:[]}});
const receipt=state=>({persistence:{state},preservation:{scope:'BOUNDED',notProven:['prior-gap']}});
const unexpected=()=>{throw Error('unexpected I/O');};
const env={configSource:{getEditorConfig:unexpected},createDriver:unexpected,loadPlaywright:unexpected,gate:{tryEnter:unexpected},now:()=>20};

test('R3b U6 XLSX baseline: opt-out performs no I/O',async()=>{
  assert.equal(await build()({...env,v:task(false),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old'}),null);
});
test('R3b U6 XLSX baseline: no confirmed save yields NOT_APPLICABLE without I/O',async()=>{
  for(const state of ['FAILED','NONE',null]){
    const out=await build()({...env,v:task(),r:receipt(state),preKey:'old'});
    assert.deepEqual(out,{status:'NOT_APPLICABLE',scope:'requested-post-state',preservationScope:'BOUNDED',notProven:['prior-gap'],overheadMs:0,failureReason:'no-confirmed-save:'+(state||'none')});
  }
});
test('R3b U6 XLSX baseline: no expected cells yields UNCERTAIN with skipped reasons',async()=>{
  const verifier=build({expectedCellsFromSteps:()=>({bySheet:{},notProven:['chart-verify-not-implemented']})});
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old'});
  assert.deepEqual(out,{status:'UNCERTAIN',scope:'requested-post-state',preservationScope:'BOUNDED',notProven:['prior-gap','chart-verify-not-implemented'],overheadMs:0,failureReason:'read-incomplete'});
});
test('R3b U6 XLSX baseline: key-not-rotated never acquires a lease',async()=>{
  const verifier=build({expectedCellsFromSteps:()=>({bySheet:{Sheet1:{A1:{value:3}}},notProven:[]}),awaitKeyRotation:async()=>({rotated:false})});
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old'});
  assert.equal(out.status,'UNCERTAIN');
  assert.equal(out.failureReason,'key-not-rotated');
});
test('R3b U6 XLSX baseline: busy gate after rotation does not create a READ driver',async()=>{
  const verifier=build({expectedCellsFromSteps:()=>({bySheet:{Sheet1:{A1:{value:3}}},notProven:[]}),awaitKeyRotation:async()=>({rotated:true})});
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',gate:{tryEnter:()=>null}});
  assert.equal(out.status,'UNCERTAIN');
  assert.equal(out.failureReason,'open-failed');
});
test('R3b U6 XLSX baseline: failed READ open releases the independent lease',async()=>{
  const events=[];
  const verifier=build({expectedCellsFromSteps:()=>({bySheet:{Sheet1:{A1:{value:3}}},notProven:[]}),awaitKeyRotation:async()=>{events.push('rotate');return {rotated:true};}});
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
    createDriver(format){events.push('create:'+format);return {async open(args){events.push('open:'+args.operation);return {ok:false};}};}});
  assert.deepEqual(events,['rotate','enter','create:xlsx','track','open:READ','release']);
  assert.equal(out.status,'UNCERTAIN');
  assert.equal(out.failureReason,'open-failed');
});

test('R3b U6 XLSX baseline: multi-sheet reads preserve sheet order, close before release and return VERIFIED',async()=>{
  const events=[];
  const bySheet={First:{A1:{value:3}},Second:{B2:{value:5}}};
  const verifier=build({
    expectedCellsFromSteps:()=>({bySheet,notProven:['unverified-shape']}),
    awaitKeyRotation:async()=>{events.push('rotation');return {rotated:true};},
    rangeCovering:refs=>refs[0],
    validateReadRequest:(format,args)=>{events.push('validate:'+args.sheet);return {ok:true,format,args};},
    readOnce:async(format,driver,vr)=>{events.push('read:'+vr.args.sheet);return {ok:true,sheet:vr.args.sheet};},
    productCells:results=>{events.push('project');return {A1:{value:3},B2:{value:5}};},
    cellDiffs:(ref,expected,actual)=>{events.push('diff:'+ref);assert.deepEqual(actual,expected);return [];}
  });
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
    createDriver(format){events.push('create:'+format);return {async open(args){events.push('open:'+args.operation);return {ok:true};},async close(){events.push('close');}};}});
  assert.deepEqual(events,['rotation','enter','create:xlsx','track','open:READ','validate:First','read:First','validate:Second','read:Second','close','release','project','diff:A1','diff:B2']);
  assert.deepEqual(out,{status:'VERIFIED',scope:'requested-post-state',preservationScope:'BOUNDED',notProven:['prior-gap','unverified-shape'],overheadMs:0,failureReason:null});
});
test('R3b U6 XLSX baseline: mismatch prefixes each diff and preserves ordering',async()=>{
  const verifier=build({
    expectedCellsFromSteps:()=>({bySheet:{First:{A1:{value:3}}},notProven:[]}),
    awaitKeyRotation:async()=>({rotated:true}),
    rangeCovering:()=> 'A1',
    validateReadRequest:()=>({ok:true}),
    readOnce:async()=>({ok:true}),
    productCells:()=>({A1:{value:2}}),
    cellDiffs:()=>['value:expected-3-got-2']
  });
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    gate:{tryEnter(){return {track(){},release(){}};}},
    createDriver:()=>({async open(){return {ok:true};},async close(){}})});
  assert.deepEqual(out,{status:'MISMATCH',scope:'requested-post-state',preservationScope:'BOUNDED',notProven:['prior-gap','stored-poststate-mismatch:value:expected-3-got-2'],overheadMs:0,failureReason:null});
});
test('R3b U6 XLSX baseline: failed read remains UNCERTAIN, driver closes and lease releases',async()=>{
  const events=[];
  const verifier=build({
    expectedCellsFromSteps:()=>({bySheet:{First:{A1:{value:3}}},notProven:[]}),
    awaitKeyRotation:async()=>({rotated:true}),
    rangeCovering:()=> 'A1',
    validateReadRequest:()=>({ok:true}),
    readOnce:async()=>{events.push('read');return {ok:false};}
  });
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
    createDriver:()=>({async open(){events.push('open');return {ok:true};},async close(){events.push('close');}})});
  assert.deepEqual(events,['enter','track','open','read','close','release']);
  assert.equal(out.status,'UNCERTAIN');
  assert.equal(out.failureReason,'read-incomplete');
});
test('R3b U6 XLSX baseline: close rejection is swallowed and lease is still released',async()=>{
  const events=[];
  const verifier=build({
    expectedCellsFromSteps:()=>({bySheet:{First:{A1:{value:3}}},notProven:[]}),
    awaitKeyRotation:async()=>({rotated:true}),
    rangeCovering:()=> 'A1',
    validateReadRequest:()=>({ok:true}),
    readOnce:async()=>({ok:false})
  });
  const out=await verifier({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),preKey:'old',
    gate:{tryEnter(){return {track(){},release(){events.push('release');}};}},
    createDriver:()=>({async open(){return {ok:true};},async close(){events.push('close');throw Error('close failed');}})});
  assert.deepEqual(events,['close','release']);
  assert.equal(out.failureReason,'read-incomplete');
});

test('R3b U6 XLSX baseline: gate exception propagates before driver creation',async()=>{
  const verify=build({expectedCellsFromSteps:()=>({bySheet:{Sheet1:{A1:{value:3}}},notProven:[]}),awaitKeyRotation:async()=>({rotated:true})});
  await assert.rejects(()=>verify({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),gate:{tryEnter(){throw Error('gate exploded');}}}),/gate exploded/);
});
test('R3b U6 XLSX baseline: driver construction exception releases lease',async()=>{
  const events=[];
  const verify=build({expectedCellsFromSteps:()=>({bySheet:{Sheet1:{A1:{value:3}}},notProven:[]}),awaitKeyRotation:async()=>({rotated:true})});
  await assert.rejects(()=>verify({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),
    gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
    createDriver(){events.push('create');throw Error('driver failed');}}),/driver failed/);
  assert.deepEqual(events,['enter','create','release']);
});
test('R3b U6 XLSX baseline: READ exception closes driver and releases lease',async()=>{
  const events=[];
  const verify=build({expectedCellsFromSteps:()=>({bySheet:{Sheet1:{A1:{value:3}}},notProven:[]}),awaitKeyRotation:async()=>({rotated:true}),
    rangeCovering:()=> 'A1',validateReadRequest:()=>({ok:true}),readOnce:async()=>{events.push('read');throw Error('read threw');}});
  await assert.rejects(()=>verify({...env,v:task(),r:receipt('FORCESAVE_CONFIRMED'),
    gate:{tryEnter(){events.push('enter');return {track(){events.push('track');},release(){events.push('release');}};}},
    createDriver(){return {async open(){events.push('open');return {ok:true};},async close(){events.push('close');}};}}),/read threw/);
  assert.deepEqual(events,['enter','track','open','read','close','release']);
});
