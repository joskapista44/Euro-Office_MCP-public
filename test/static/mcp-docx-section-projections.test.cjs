'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const {distancesOf,pageNumbersOf}=require('../../src/server/docx-section-projections.cjs');

test('section projections: no stored evidence preserves empty fields',()=>{
  assert.deepEqual(distancesOf({sections:[{}]},0),{});
  assert.deepEqual(pageNumbersOf({sections:[{}]},0),{});
});
test('section projections: stored named failure remains verbatim',()=>{
  assert.deepEqual(distancesOf({sections:[{}],sectionDistances:'UNOBSERVABLE:stored'},0),
    {headerDistance:'UNOBSERVABLE:stored',footerDistance:'UNOBSERVABLE:stored'});
  assert.deepEqual(pageNumbersOf({sections:[{}],sectionPageNumbers:'UNOBSERVABLE:stored'},0),
    {pageNumberStart:'UNOBSERVABLE:stored',pageNumberFormat:'UNOBSERVABLE:stored'});
});
test('section projections: per-section exact mapping',()=>{
  const doc={sections:[{},{}],sectionDistances:[{headerDistance:11,footerDistance:22},{headerDistance:33,footerDistance:44}],
    sectionPageNumbers:[{start:1,format:'decimal'},{start:null,format:'upperRoman'}]};
  assert.deepEqual(distancesOf(doc,1),{headerDistance:33,footerDistance:44});
  assert.deepEqual(pageNumbersOf(doc,1),{pageNumberStart:null,pageNumberFormat:'upperRoman'});
});
test('section projections: count mismatch never guesses',()=>{
  const doc={sections:[{},{}],sectionDistances:[{headerDistance:11,footerDistance:22}],sectionPageNumbers:[]};
  assert.match(distancesOf(doc,0).headerDistance,/^UNOBSERVABLE:section-distances-stored-count-differs:/);
  assert.match(pageNumbersOf(doc,0).pageNumberFormat,/^UNOBSERVABLE:section-page-numbers-stored-count-differs:/);
});

test('read_page_setup retains stored section numbering parser import',()=>{
  const fs=require('node:fs');
  const path=require('node:path');
  // R2: readOnce's DOCX stored-package step moved verbatim from read-tools.cjs to docx-read.cjs
  const source=fs.readFileSync(path.resolve(__dirname,'../../src/server/docx-read.cjs'),'utf8');
  assert.match(source,/const \{ storedSectionPageNumbers \} = require\('\.\.\/adapters\/docx\/section-pgnum-xml\.cjs'\)/);
  assert.match(source,/storedSectionPageNumbers\(typeof xml === 'string'/);
});

test('positive stored XML page-number start reaches the READ section projection',()=>{
  const {storedSectionPageNumbers}=require('../../src/adapters/docx/section-pgnum-xml.cjs');
  const xml='<w:document><w:body><w:p><w:pPr><w:sectPr><w:pgNumType w:start="7" w:fmt="upperRoman"/></w:sectPr></w:pPr></w:p><w:sectPr><w:pgNumType w:start="23" w:fmt="decimal"/></w:sectPr></w:body></w:document>';
  const parsed=storedSectionPageNumbers(xml);
  assert.equal(parsed.sections.length,2);
  const doc={sections:[{},{}],sectionPageNumbers:parsed.sections};
  assert.deepEqual(pageNumbersOf(doc,0),{pageNumberStart:7,pageNumberFormat:'upperRoman'});
  assert.deepEqual(pageNumbersOf(doc,1),{pageNumberStart:23,pageNumberFormat:'decimal'});
});
