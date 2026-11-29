'use strict';

/**
 * GH #455 U2: the STORED-package reader of manual page breaks (`<w:br w:type="page"/>`), the measure of insert_page_break and of the read-side `pageBreaks` list.
 * Pure parser over word/document.xml -- no editor. The shapes below are the ones the u455u1 LIVE probe stored (T06: the break sits at the END of the run, `w:clear="all"`).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { storedPageBreaks } = require('../../src/adapters/docx/page-break-xml.cjs');

const body = inner => `<?xml version="1.0"?><w:document xmlns:w="w"><w:body>${inner}</w:body></w:document>`;
const P = (runs, ppr = '') => `<w:p>${ppr}${runs}</w:p>`;
const T = s => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const BR = '<w:br w:type="page" w:clear="all"/>';

test('a paragraph with no break: count 0, not endsWithBreak; text joined from every w:t', () => {
  const r = storedPageBreaks(body(P(T('Hello ') + T('world'))));
  assert.deepEqual(r.paragraphs, [{ text: 'Hello world', count: 0, endsWithBreak: false }]);
});

test('the LIVE-stored T06 shape: the break at the end of the text run -> count 1, endsWithBreak', () => {
  const r = storedPageBreaks(body(P(`<w:r><w:t xml:space="preserve">ZQ455 P2 target</w:t>${BR}</w:r><w:r></w:r>`)));
  assert.deepEqual(r.paragraphs, [{ text: 'ZQ455 P2 target', count: 1, endsWithBreak: true }]);
});

test('a break in the MIDDLE (text follows it): counted, but NOT endsWithBreak', () => {
  const r = storedPageBreaks(body(P(`<w:r><w:t>before</w:t>${BR}<w:t>after</w:t></w:r>`)));
  assert.deepEqual(r.paragraphs, [{ text: 'beforeafter', count: 1, endsWithBreak: false }]);
});

test('only type="page" counts: a column break, a plain line break and a lastRenderedPageBreak are NOT page breaks', () => {
  const r = storedPageBreaks(body(P(`<w:r><w:t>x</w:t><w:br w:type="column"/><w:br/><w:lastRenderedPageBreak/></w:r>`)));
  assert.equal(r.paragraphs[0].count, 0);
  assert.equal(r.paragraphs[0].endsWithBreak, false);
});

test('two breaks in one paragraph -> count 2; the paragraph pPr (w:pPr / w:pageBreakBefore) never confuses the paragraph scan', () => {
  const r = storedPageBreaks(body(P(`<w:r><w:t>a</w:t>${BR}${BR}</w:r>`, '<w:pPr><w:pageBreakBefore w:val="true"/></w:pPr>') + P(T('b'))));
  assert.deepEqual(r.paragraphs.map(x => [x.text, x.count]), [['a', 2], ['b', 0]]);
});

test('an empty trailing run / empty w:t after the break does not hide endsWithBreak; a self-closing w:p is an empty paragraph', () => {
  const r = storedPageBreaks(body(`<w:p/>` + P(`<w:r><w:t>x</w:t>${BR}</w:r><w:r><w:t></w:t></w:r>`)));
  assert.deepEqual(r.paragraphs, [{ text: '', count: 0, endsWithBreak: false }, { text: 'x', count: 1, endsWithBreak: true }]);
});

test('entities are unescaped in the text; paragraphs inside a text box are NOT body paragraphs and are skipped', () => {
  const r = storedPageBreaks(body(P(`<w:r><w:t>a &amp; b</w:t><mc:x><w:txbxContent>${P(T('boxed') + BR)}</w:txbxContent></mc:x></w:r>`)));
  assert.deepEqual(r.paragraphs, [{ text: 'a & b', count: 0, endsWithBreak: false }]);
});

test('a non-string / empty input is a NAMED gap, never an empty list', () => {
  assert.equal(typeof storedPageBreaks(null).gap, 'string');
  assert.equal(storedPageBreaks(null).paragraphs, null);
  assert.equal(storedPageBreaks('').paragraphs, null);
});
