'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
const read=name=>fs.readFileSync(path.join(root,'src/server',name),'utf8');
const tools=read('tools.cjs');
const write=read('write-tools.cjs');
const xlsx=read('xlsx-write-allowlist.cjs');
const docx=read('docx-write-allowlist.cjs');

test('R3 runtime lists remain separate literal declarations, not aliases of accepted release lists',()=>{
  for(const [name,source] of [['XLSX_WRITE_ALLOWLIST',xlsx],['DOCX_WRITE_ALLOWLIST',docx]]){
    assert.match(source,new RegExp('const '+name+'\\s*=\\s*Object\\.freeze\\(\\['));
    assert.doesNotMatch(source,/require\s*\(\s*['"]\.\/tools\.cjs['"]\s*\)/);
    assert.doesNotMatch(source,/ACCEPTED_(?:DOCX|XLSX)_WRITE_ALLOWLIST/);
    assert.match(write,new RegExp('const \\{ '+name+' \\} = require\\(\\\'\\./'+name.split('_')[0].toLowerCase()+'-write-allowlist\\.cjs\\\'\\)'));
    assert.match(tools,new RegExp('const ACCEPTED_'+name+'\\s*=\\s*Object\\.freeze\\(\\['));
  }
});
test('R3 write release gate cannot import full WRITE implementation',()=>{
  const start=tools.indexOf('function writeReleaseGate(');
  const end=tools.indexOf('\n/** The product exposure gate',start);
  assert.ok(start>0&&end>start);
  const gate=tools.slice(start,end);
  assert.doesNotMatch(gate,/require\s*\(\s*['"]\.\/write-tools\.cjs['"]\s*\)/);
  assert.match(gate,/require\('\.\/xlsx-write-allowlist\.cjs'\)/);
  assert.match(gate,/require\('\.\/docx-write-allowlist\.cjs'\)/);
  assert.match(gate,/exact\(x, ACCEPTED_XLSX_WRITE_ALLOWLIST\)/);
  assert.match(gate,/exact\(dx, ACCEPTED_DOCX_WRITE_ALLOWLIST\)/);
});
