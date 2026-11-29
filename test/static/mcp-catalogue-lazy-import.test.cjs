'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const cp=require('node:child_process');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
test('tool exposure catalogue does not eagerly load format adapters',()=>{
  const script=`
    require('./src/server/tools.cjs');
    const loaded=Object.keys(require.cache).filter(x=>x.includes('/src/adapters/docx/')||x.includes('/src/adapters/xlsx/'));
    process.stdout.write(JSON.stringify(loaded));
  `;
  const r=cp.spawnSync(process.execPath,['-e',script],{cwd:root,encoding:'utf8'});
  assert.equal(r.status,0,r.stderr);
  assert.deepEqual(JSON.parse(r.stdout),[]);
});
test('capability inventory still resolves format adapters on demand',()=>{
  const script=`
    const t=require('./src/server/tools.cjs');
    const rows=t.capabilityInventory();
    process.stdout.write(JSON.stringify({count:rows.length,docx:rows.some(r=>r.FORMAT==='DOCX'),xlsx:rows.some(r=>r.FORMAT==='XLSX')}));
  `;
  const r=cp.spawnSync(process.execPath,['-e',script],{cwd:root,encoding:'utf8'});
  assert.equal(r.status,0,r.stderr);
  const x=JSON.parse(r.stdout);
  assert.ok(x.count>0);assert.ok(x.docx);assert.ok(x.xlsx);
});
