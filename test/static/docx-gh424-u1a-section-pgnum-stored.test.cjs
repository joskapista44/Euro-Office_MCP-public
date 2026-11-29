'use strict';

/**
 * GH #424 U1a (offline): the STORED `<w:pgNumType>` reader (section-pgnum-xml.cjs) on the EIGHT real capture packages of GH #424 U0b, and read_page_setup's additive per-section
 * `pageNumberStart` / `pageNumberFormat` / `startPageNumberIsEngineSentinel` (the DOCX_PROJECTIONS mapper). What the real editor prints is proven by the LIVE capture, not here.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { storedSectionPageNumbers } = require('../../src/adapters/docx/section-pgnum-xml.cjs');
const { DOCX_PROJECTIONS } = require('../../src/server/read-tools.cjs');

const fx = n => fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'gh424', `${n}.document.xml`), 'utf8');
const rows = n => storedSectionPageNumbers(fx(n)).sections.map(s => [s.start, s.format]);

test('reader: the eight capture packages (start null / 1 / 7 / 1 / 2 / null / 1 + lowerRoman / 5), document order = section order', () => {
  assert.deepEqual(rows('pn_default'), [[null, null]]);
  assert.deepEqual(rows('pn_restart'), [[null, null], [1, null]]);
  assert.deepEqual(rows('pn_start7'), [[7, null]]);
  assert.deepEqual(rows('pn_titlepg'), [[null, null], [1, null]]);
  assert.deepEqual(rows('pn_evenodd_restart'), [[null, null], [2, null]]);
  assert.deepEqual(rows('pn_complex_field'), [[null, null]]);
  assert.deepEqual(rows('pn_format'), [[null, null], [1, 'lowerRoman']]);
  assert.deepEqual(rows('pn_continue'), [[null, null], [5, null]]);
});

test('reader: a tracked sectPrChange (nested OLD pgNumType) is cut out and never counts; a self-closing sectPr is a section with nothing stated; chapStyle is read; an unreadable part is a named gap', () => {
  const tracked = '<w:document><w:body><w:p><w:pPr><w:sectPr><w:pgNumType w:start="3"/><w:sectPrChange w:id="1"><w:sectPr><w:pgNumType w:start="9" w:fmt="upperRoman"/></w:sectPr></w:sectPrChange></w:sectPr></w:pPr></w:p><w:sectPr/></w:body></w:document>';
  assert.deepEqual(storedSectionPageNumbers(tracked).sections, [{ start: 3, format: null, chapStyle: null }, { start: null, format: null, chapStyle: null }]);
  const onlyOld = '<w:document><w:body><w:sectPr><w:sectPrChange w:id="2"><w:sectPr><w:pgNumType w:start="9" w:fmt="upperRoman"/></w:sectPr></w:sectPrChange></w:sectPr></w:body></w:document>';
  assert.deepEqual(storedSectionPageNumbers(onlyOld).sections, [{ start: null, format: null, chapStyle: null }]); // the OLD properties live only inside the change: the section states nothing
  assert.equal(storedSectionPageNumbers('<w:document><w:body><w:sectPr><w:pgNumType w:chapStyle="1" w:start="x"/></w:sectPr></w:body></w:document>').sections[0].chapStyle, '1');
  assert.equal(storedSectionPageNumbers('<w:document><w:body><w:sectPr><w:pgNumType w:chapStyle="1" w:start="x"/></w:sectPr></w:body></w:document>').sections[0].start, null);
  assert.deepEqual(storedSectionPageNumbers(''), { sections: null, reason: 'document-xml-unreadable' });
  assert.deepEqual(storedSectionPageNumbers(null), { sections: null, reason: 'document-xml-unreadable' });
});

const sec = (i, sp) => ({ index: i, pageWidth: 12240, pageHeight: 15840, margins: {}, columnsCount: 1, columnsSpaces: [], startPageNumber: sp, type: 'nextPage' });
const read = doc => DOCX_PROJECTIONS.read_page_setup({ document: doc }).sections;

test('read_page_setup: the stored start / fmt per section, the live -1 named as the ENGINE sentinel (never a page number), the regular startPageNumber byte-unchanged', () => {
  const sp = storedSectionPageNumbers(fx('pn_format')).sections;
  const out = read({ sections: [sec(0, -1), sec(1, 1)], sectionPageNumbers: sp });
  assert.equal(out[0].startPageNumber, -1); assert.equal(out[0].startPageNumberIsEngineSentinel, true); assert.equal(out[0].pageNumberStart, null); assert.equal(out[0].pageNumberFormat, null);
  assert.equal(out[1].startPageNumber, 1); assert.equal(out[1].startPageNumberIsEngineSentinel, false); assert.equal(out[1].pageNumberStart, 1); assert.equal(out[1].pageNumberFormat, 'lowerRoman');
});

test('read_page_setup: a named gap when the stored read failed or the section count differs (never a guess); NEGATIVE: no stored read at all adds no stored fields', () => {
  const g = read({ sections: [sec(0, -1)], sectionPageNumbers: 'UNOBSERVABLE:section-page-numbers-stored-read-unavailable: x' });
  assert.match(g[0].pageNumberStart, /^UNOBSERVABLE:section-page-numbers-stored-read-unavailable/); assert.equal(g[0].pageNumberFormat, g[0].pageNumberStart);
  const c = read({ sections: [sec(0, 1), sec(1, 1)], sectionPageNumbers: [{ start: 1, format: null }] });
  assert.match(c[0].pageNumberStart, /^UNOBSERVABLE:section-page-numbers-stored-count-differs: stored 1, live 2/);
  const none = read({ sections: [sec(0, 1)] });
  assert.equal('pageNumberStart' in none[0], false); assert.equal('pageNumberFormat' in none[0], false);
});
