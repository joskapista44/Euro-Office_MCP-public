'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const cp=require('node:child_process');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
const tools=require('../../src/server/tools.cjs');
const runtimeX=require('../../src/server/xlsx-write-allowlist.cjs').XLSX_WRITE_ALLOWLIST;
const runtimeD=require('../../src/server/docx-write-allowlist.cjs').DOCX_WRITE_ALLOWLIST;

test('R3 runtime allowlists remain independent frozen arrays with default gate PASS',()=>{
  assert.ok(Object.isFrozen(runtimeX)&&Object.isFrozen(runtimeD));
  assert.notEqual(runtimeX,tools.ACCEPTED_XLSX_WRITE_ALLOWLIST);
  assert.notEqual(runtimeD,tools.ACCEPTED_DOCX_WRITE_ALLOWLIST);
  assert.deepEqual(tools.writeReleaseGate(),{ok:true,violations:[]});
  const write=require('../../src/server/write-tools.cjs');
  assert.strictEqual(write.XLSX_WRITE_ALLOWLIST,runtimeX);
  assert.strictEqual(write.DOCX_WRITE_ALLOWLIST,runtimeD);
});
test('R3 format-specific gates reject only their own mutated allowlist',()=>{
  assert.equal(tools.writeReleaseGate({format:'xlsx',xlsxAllowlist:runtimeX.slice(1)}).ok,false);
  assert.equal(tools.writeReleaseGate({format:'docx',docxAllowlist:runtimeD.slice(1)}).ok,false);
  assert.equal(tools.writeReleaseGate({format:'xlsx',docxAllowlist:[]}).ok,true);
  assert.equal(tools.writeReleaseGate({format:'docx',xlsxAllowlist:[]}).ok,true);
  assert.equal(tools.writeReleaseGate({xlsxAllowlist:runtimeX.slice(1)}).ok,false);
  assert.equal(tools.writeReleaseGate({docxAllowlist:runtimeD.slice(1)}).ok,false);
  assert.equal(tools.writeReleaseGate({format:'xlsx',xlsxAllowlist:[...runtimeX,runtimeX[0]]}).ok,false);
  assert.equal(tools.writeReleaseGate({format:'docx',docxAllowlist:[...runtimeD,runtimeD[0]]}).ok,false);
  assert.equal(tools.writeReleaseGate({format:'xlsx',xlsxAllowlist:[...runtimeX].reverse()}).ok,true);
});
test('R3 cold gate checks never load WRITE handler or opposite runtime allowlist',()=>{
  for(const [format,other] of [['xlsx','docx'],['docx','xlsx']]){
    const code=`const t=require('./src/server/tools.cjs');const g=t.writeReleaseGate({format:'${format}'});const c=Object.keys(require.cache);process.stdout.write(JSON.stringify({g,write:c.some(p=>p.endsWith('/src/server/write-tools.cjs')),other:c.some(p=>p.endsWith('/src/server/${other}-write-allowlist.cjs'))}));`;
    const r=cp.spawnSync(process.execPath,['-e',code],{cwd:root,encoding:'utf8'});
    assert.equal(r.status,0,r.stderr);
    const out=JSON.parse(r.stdout);
    assert.equal(out.g.ok,true);
    assert.equal(out.write,false);
    assert.equal(out.other,false);
  }
});

test('R3 gate preserves historical refusal strings and both-format default checks',()=>{
  const x=[...runtimeX,'__unexpected_xlsx_intent__'];
  const d=[...runtimeD,'__unexpected_docx_intent__'];
  const both=tools.writeReleaseGate({xlsxAllowlist:x,docxAllowlist:d});
  assert.equal(both.ok,false);
  assert.equal(both.violations.length,2);
  assert.match(both.violations[0],/^XLSX WRITE allowlist is not exactly the accepted six:/);
  assert.match(both.violations[1],/^DOCX WRITE allowlist is not exactly the accepted [0-9]+:/);
  assert.equal(tools.writeReleaseGate({format:'xlsx',xlsxAllowlist:x,docxAllowlist:d}).violations.length,1);
  assert.equal(tools.writeReleaseGate({format:'docx',xlsxAllowlist:x,docxAllowlist:d}).violations.length,1);
  const missingPrecondition=tools.writeReleaseGate({preconditions:{}});
  assert.equal(missingPrecondition.ok,false);
  assert.ok(missingPrecondition.violations.length>0);
});
test('R3 isolated runtime allowlist modules never import adapters, tools or the other format',()=>{
  for(const format of ['xlsx','docx']){
    const code=`require('./src/server/${format}-write-allowlist.cjs');process.stdout.write(JSON.stringify(Object.keys(require.cache).filter(p=>p.includes('/src/')).map(p=>p.split('/src/')[1])));`;
    const r=cp.spawnSync(process.execPath,['-e',code],{cwd:root,encoding:'utf8'});
    assert.equal(r.status,0,r.stderr);
    assert.deepEqual(JSON.parse(r.stdout),[`server/${format}-write-allowlist.cjs`]);
  }
});

test('R3 exposedTools and product status gate do not load the XLSX WRITE handler',()=>{
  const code=`const t=require('./src/server/tools.cjs');const exposure=t.exposureGate();const names=t.exposedTools();const c=Object.keys(require.cache);process.stdout.write(JSON.stringify({exposure:exposure.writeReleaseGate,toolCount:names.length,write:c.some(p=>p.endsWith('/src/server/write-tools.cjs')),xlsx:c.some(p=>p.endsWith('/src/server/xlsx-write-allowlist.cjs')),docx:c.some(p=>p.endsWith('/src/server/docx-write-allowlist.cjs'))}));`;
  const r=cp.spawnSync(process.execPath,['-e',code],{cwd:root,encoding:'utf8'});
  assert.equal(r.status,0,r.stderr);
  const out=JSON.parse(r.stdout);
  assert.equal(out.exposure,'PASS');
  assert.ok(out.toolCount>1);
  assert.equal(out.write,false);
  assert.equal(out.xlsx,true);
  assert.equal(out.docx,true);
});
