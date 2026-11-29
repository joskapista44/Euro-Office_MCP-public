'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { selectProfileTools, validProfile, restrictCreateTool } = require('../../src/server/profiles.cjs');
const { exposedTools } = require('../../src/server/tools.cjs');

test('default/full preserves exact released tool list and order', () => {
  const all = exposedTools();
  assert.deepEqual(selectProfileTools(all), all);
  assert.deepEqual(selectProfileTools(all, 'full'), all);
});
test('profile isolation: xlsx never sees docx or pdf; docx never sees xlsx', () => {
  const all = exposedTools();
  for (const profile of ['xlsx','docx','core']) {
    const chosen = selectProfileTools(all,profile);
    assert.ok(chosen.includes('product_status'));
    assert.equal(new Set(chosen).size,chosen.length);
    assert.ok(chosen.every(n=>all.includes(n)));
  }
  assert.ok(selectProfileTools(all,'xlsx').every(n=>n==='product_status'||n.startsWith('xlsx_')||n==='document_create'));
  assert.ok(selectProfileTools(all,'docx').every(n=>n==='product_status'||n.startsWith('docx_')||n.startsWith('pdf_')||n==='document_create'));
  assert.deepEqual(selectProfileTools(all,'core'),['product_status']);
});
test('unknown profile cannot silently broaden exposure', () => {
  assert.equal(validProfile('all'),false);
  assert.throws(()=>selectProfileTools(exposedTools(),'all'),/unsupported MCP profile/);
});

test('format-specific creation rejects wrong format before original handler', () => {
  let calls = 0;
  const original = { inputSchema: { type:'object', properties: { format: { type:'string',enum:['docx','xlsx','pptx'] }, content:{type:'object'} } }, handler: () => { calls++; return {ok:true}; } };
  const docx = restrictCreateTool(original,'docx');
  const xlsx = restrictCreateTool(original,'xlsx');
  assert.deepEqual(docx.inputSchema.properties.format.enum,['docx']);
  assert.deepEqual(xlsx.inputSchema.properties.format.enum,['xlsx']);
  assert.equal(docx.handler({format:'xlsx'}).code,'PROFILE_FORMAT_NOT_ALLOWED');
  assert.equal(xlsx.handler({format:'pptx'}).code,'PROFILE_FORMAT_NOT_ALLOWED');
  assert.equal(xlsx.handler({format:'xlsx',content:{paragraphs:[]}}).code,'PROFILE_FORMAT_NOT_ALLOWED');
  assert.equal(calls,0);
  assert.equal(docx.handler({format:'docx'}).ok,true);
  assert.equal(xlsx.handler({format:'xlsx'}).ok,true);
  assert.equal(calls,2);
});
