'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const root=path.resolve(__dirname,'../..');
// R2: the stored-package readers (docx-read.cjs) and the section projections (docx-read-projections.cjs) moved
// verbatim from read-tools.cjs; the guard reads both, so every assertion below keeps its original meaning.
const source=['src/server/docx-read.cjs','src/server/docx-read-projections.cjs'].map(p=>fs.readFileSync(path.join(root,p),'utf8')).join('\n');

test('R2 extracted DOCX projections retain all three stored page setup readers',()=>{
  for(const [name,sourceFile] of [
    ['storedPageBreaks','page-break-xml.cjs'],
    ['storedSectionDistances','section-distance-xml.cjs'],
    ['storedSectionPageNumbers','section-pgnum-xml.cjs'],
  ]){
    assert.ok(source.includes(`const { ${name} } = require('../adapters/docx/${sourceFile}')`),
      `${name} import missing; read_page_setup must not silently return UNOBSERVABLE`);
    assert.ok(source.includes(`${name}(`),`${name} must be called in the READ path`);
  }
  assert.ok(source.includes("require('./docx-section-projections.cjs')"));
});
test('R2 extraction retains stored package fetch and projection wiring',()=>{
  assert.match(source,/\bdistancesOf\(/);
  assert.match(source,/\bpageNumbersOf\(/);
  assert.match(source,/\bsectionPageNumbers\s*=/);
  assert.match(source,/\bsectionDistances\s*=/);
});
