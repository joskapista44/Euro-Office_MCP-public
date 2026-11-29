'use strict';

/**
 * R2 regression guard: read_page_setup's STORED page numbering (`<w:pgNumType w:start w:fmt>`) through the REAL READ handler
 * (createReadTool -> validateReadRequest -> readOnce -> stored-package read -> per-section projection).
 *
 * Why this file exists: during the R2b extraction the `storedSectionPageNumbers` import was dropped from the READ module while its call
 * site stayed. The resulting ReferenceError was swallowed by the stored-package try/catch, so every stored field of read_page_setup
 * (pageNumberStart / pageNumberFormat, headerDistance / footerDistance and pageBreaks) silently became a NAMED gap. No test asserted a
 * POSITIVE stored page number through the handler, so only the neighbouring fields' tests noticed. This test asserts the positive values
 * of all three stored readers in ONE read, the "not stated" null, the named gaps, and that no field ever carries a programming error.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createReadTool } = require('../../src/server/read-tools.cjs');
const { fakeBroker, FILE } = require('../fakes/read-editors.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');

const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const SEC = { pageWidth: 12240, pageHeight: 15840, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }, columnsCount: 1, columnsSpaces: [], startPageNumber: 1 };
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const sectXml = ({ header = 720, footer = 720, pgNum = '' } = {}) => `<w:sectPr>${pgNum}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="${header}" w:footer="${footer}" w:gutter="0"/></w:sectPr>`;
const docOf = (first, last) => `<w:document ${W}><w:body><w:p><w:r><w:t>Chapter one end</w:t><w:br w:type="page"/></w:r><w:pPr>${first}</w:pPr></w:p><w:p><w:r><w:t>x</w:t></w:r></w:p>${last}</w:body></w:document>`;
const pkgOf = xml => ({ ok: true, bytes: writeZipEntries(new Map([['word/document.xml', Buffer.from(xml)]])) });
const readTool = (liveSections, corePropertiesSource) => {
  const s = createStore([{ text: 'Body', props: { ...PLAIN } }], { doc: { sections: liveSections } });
  return createReadTool('docx', { configSource: fakeBroker('docx').source, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(s, {}), corePropertiesSource });
};
const read = (live, src) => readTool(live, src).handler({ fileId: FILE, operation: 'read_page_setup' });
const PROGRAMMING_ERROR = /is not defined|is not a function|Cannot read propert|undefined is not/;
const noProgrammingError = r => assert.doesNotMatch(JSON.stringify(r), PROGRAMMING_ERROR, 'a swallowed programming error must never surface as a read value or a gap reason');

test('read_page_setup through the READ handler: POSITIVE stored pageNumberStart / pageNumberFormat per section, with the stored distances and page breaks in the SAME read', async () => {
  const xml = docOf(
    sectXml({ header: 360, footer: 540, pgNum: '<w:pgNumType w:start="7" w:fmt="upperRoman"/>' }),
    sectXml({ header: 720, footer: 720, pgNum: '<w:pgNumType w:start="23" w:fmt="decimal"/>' }));
  const r = await read([{ ...SEC }, { ...SEC }], { readPackage: async () => pkgOf(xml) });
  assert.equal(r.ok, true, JSON.stringify(r));
  noProgrammingError(r);
  assert.deepEqual(r.result.sections.map(s => [s.pageNumberStart, s.pageNumberFormat]), [[7, 'upperRoman'], [23, 'decimal']]);
  assert.deepEqual(r.result.sections.map(s => [s.headerDistance, s.footerDistance]), [[360, 540], [720, 720]], 'the stored distances come from the same package read');
  assert.ok(Array.isArray(r.result.pageBreaks), `pageBreaks must be a measured list, got ${JSON.stringify(r.result.pageBreaks)}`);
  assert.equal(r.result.pageBreaks.length, 1);
});

test('read_page_setup: a section whose stored sectPr states NO pgNumType reads null/null (never a guessed default); start 0 is kept verbatim', async () => {
  const xml = docOf(sectXml({ pgNum: '<w:pgNumType w:start="0"/>' }), sectXml());
  const r = await read([{ ...SEC }, { ...SEC }], { readPackage: async () => pkgOf(xml) });
  assert.equal(r.ok, true, JSON.stringify(r));
  noProgrammingError(r);
  assert.deepEqual(r.result.sections.map(s => [s.pageNumberStart, s.pageNumberFormat]), [[0, null], [null, null]]);
});

test('read_page_setup: the missing-data branches stay NAMED gaps on both page-number fields (no source / unreadable package / stored-live count skew), and the section read is not refused', async () => {
  const none = await read([{ ...SEC }], null);
  assert.equal(none.ok, true); noProgrammingError(none);
  assert.match(none.result.sections[0].pageNumberStart, /^UNOBSERVABLE:section-page-numbers-stored-read-unavailable: no broker package source configured$/);
  assert.equal(none.result.sections[0].pageNumberFormat, none.result.sections[0].pageNumberStart);
  const denied = await read([{ ...SEC }], { readPackage: async () => ({ ok: false, detail: 'broker ACCESS_DENIED' }) });
  assert.equal(denied.ok, true); noProgrammingError(denied);
  assert.match(denied.result.sections[0].pageNumberStart, /^UNOBSERVABLE:section-page-numbers-stored-read-unavailable: broker ACCESS_DENIED$/);
  const skew = await read([{ ...SEC }, { ...SEC }], { readPackage: async () => pkgOf(`<w:document ${W}><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p>${sectXml({ pgNum: '<w:pgNumType w:start="3"/>' })}</w:body></w:document>`) });
  assert.equal(skew.ok, true); noProgrammingError(skew);
  assert.match(skew.result.sections[0].pageNumberFormat, /^UNOBSERVABLE:section-page-numbers-stored-count-differs: stored 1, live 2$/);
});
