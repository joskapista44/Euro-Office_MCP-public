'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const cp=require('node:child_process');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
const session=require('../../src/server/write-session.cjs');
const write=require('../../src/server/write-tools.cjs');

test('R3b U1: legacy WRITE exports are identical to shared session exports',()=>{
  for(const name of ['productWriteDriver','warmSessionOptions','awaitKeyRotation']){
    assert.strictEqual(write[name],session[name],name);
  }
});
test('R3b U1: shared session module imports neither WRITE implementation nor format adapter',()=>{
  const code="require('./src/server/write-session.cjs');process.stdout.write(JSON.stringify(Object.keys(require.cache).filter(p=>p.includes('/src/')).map(p=>p.split('/src/')[1])));";
  const r=cp.spawnSync(process.execPath,['-e',code],{cwd:root,encoding:'utf8'});
  assert.equal(r.status,0,r.stderr);
  const files=JSON.parse(r.stdout);
  assert.ok(files.includes('server/write-session.cjs'));
  assert.equal(files.some(p=>p.includes('adapters/xlsx/')||p.includes('adapters/docx/')),false);
  assert.equal(files.some(p=>p.endsWith('server/write-tools.cjs')||p.endsWith('server/docx-write-tools.cjs')),false);
});
test('R3b U1: key rotation polls until changed key, without fixed success delay',async()=>{
  let clock=0;let requests=0;
  const configSource={async getEditorConfig(){requests++;return {document:{key:requests===3?'new-key':'old-key'}};}};
  const out=await session.awaitKeyRotation(configSource,'100','old-key',{timeoutMs:500,pollMs:10,now:()=>clock,wait:async ms=>{clock+=ms;}});
  assert.deepEqual(out,{rotated:true,ms:20});
  assert.equal(requests,3);
});
test('R3b U1: unchanged key times out; config failures are not treated as rotation',async()=>{
  let clock=0;
  const out=await session.awaitKeyRotation({async getEditorConfig(){throw Error('unavailable');}},'100','old-key',{timeoutMs:20,pollMs:10,now:()=>clock,wait:async ms=>{clock+=ms;}});
  assert.deepEqual(out,{rotated:false,timedOut:true,ms:20});
});
test('R3b U1: driver proxy enforces WRITE operation while preserving method binding',async()=>{
  const driver={value:9,open(args){return args;},read(){return this.value;}};
  const proxy=session.productWriteDriver(driver);
  assert.deepEqual(proxy.open({fileId:'22',operation:'READ'}),{fileId:'22',operation:'WRITE'});
  assert.equal(proxy.read(),9);
});
