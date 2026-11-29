'use strict';

/**
 * GH #430 (parent #370) U3: offline-only checks on test/live/docx-gh430-note-numbering-read.live.cjs
 * -- the file itself needs a real DS session + the real product binary and is NOT run here. This
 * exercises its pure, standalone-testable injection/extraction helpers directly (the SAME
 * discipline test/static/docx-gh412-note-numbering.test.cjs already uses for GH #412's own
 * injectNotePrXml), and the harness module's own loadability.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh430-note-numbering-read.live.cjs';
const skip = needsPrivate('test/live/docx-gh430-note-numbering-read.live.cjs', 'test/live/stored-content-gate.cjs', 'test/live/docx-rewrite.live.cjs', 'test/live/docx-range-probe.live.cjs', 'test/live/docx-rich-probe.live.cjs');

test('the harness module loads and exports its own fixture constants -- every value NON-DEFAULT and distinct, so a silent no-op injection cannot pass unnoticed (v3 review)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.P_ANCHOR1, 'string');
  assert.equal(typeof h.P_ANCHOR2, 'string');
  assert.notEqual(h.P_ANCHOR1, h.P_ANCHOR2);
  const ENGINE_DEFAULT_FOOTNOTE = { numFmt: 'decimal', numStart: '1', numRestart: 'continuous', pos: 'pageBottom' };
  const ENGINE_DEFAULT_ENDNOTE = { numFmt: 'decimal', numStart: '1', numRestart: 'continuous', pos: 'docEnd' };
  // none of the four fixture value-sets may equal the engine's own measured default (GH #412 v1) --
  // v2's DOC_FOOTNOTE WAS that default, which is exactly the bug this re-check guards against.
  for (const [name, v] of [['DOC_FOOTNOTE', h.DOC_FOOTNOTE], ['DOC_ENDNOTE', h.DOC_ENDNOTE]]) {
    assert.notDeepEqual(v, ENGINE_DEFAULT_FOOTNOTE, `${name} must not equal the engine's own default footnotePr`);
    assert.notDeepEqual(v, ENGINE_DEFAULT_ENDNOTE, `${name} must not equal the engine's own default endnotePr`);
  }
  assert.deepEqual(h.SECTION0_OVERRIDE, { numFmt: 'lowerRoman' });
  assert.deepEqual(h.SECTION1_OVERRIDE, { numStart: '7' });
  // the two sections override DIFFERENT fields -- otherwise a bug that only ever reads section 0's
  // row would still pass on section 1 by accident.
  assert.deepEqual(Object.keys(h.SECTION0_OVERRIDE), ['numFmt']);
  assert.deepEqual(Object.keys(h.SECTION1_OVERRIDE), ['numStart']);
  assert.notEqual(h.SECTION0_OVERRIDE.numFmt, h.DOC_FOOTNOTE.numFmt);
  assert.notEqual(h.SECTION1_OVERRIDE.numStart, h.DOC_FOOTNOTE.numStart);
});

test('INACCESSIBLE_FILE_ID defaults to a numeric-string placeholder (the fileId schema shape)', { skip }, () => {
  const h = require(HARNESS);
  assert.match(h.INACCESSIBLE_FILE_ID, /^[0-9]+$/);
});

test('injectNotePrInto: no pre-existing tag -> inserts right after the given open-tag match (schema order: footnotePr/endnotePr precede pgSz etc. per ECMA-376 CT_SectPr)', { skip }, () => {
  const h = require(HARNESS);
  const out = h.injectNotePrInto('<w:settings><w:defaultTabStop w:val="720"/></w:settings>', 'footnote', { numFmt: 'decimal', numStart: '1' }, /<w:settings\b[^>]*>/);
  assert.equal(out, '<w:settings><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/></w:footnotePr><w:defaultTabStop w:val="720"/></w:settings>');
});

test('injectNotePrInto: v3 fix -- an EXISTING tag (the engine\'s own default, GH #412 v1) is REPLACED, never duplicated next to it', { skip }, () => {
  const h = require(HARNESS);
  const withEngineDefault = '<w:settings><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="continuous"/><w:pos w:val="pageBottom"/></w:footnotePr></w:settings>';
  const out = h.injectNotePrInto(withEngineDefault, 'footnote', { numFmt: 'upperLetter', numStart: '5', numRestart: 'eachPage', pos: 'beneathText' }, /<w:settings\b[^>]*>/);
  assert.equal(out, '<w:settings><w:footnotePr><w:numFmt w:val="upperLetter"/><w:numStart w:val="5"/><w:numRestart w:val="eachPage"/><w:pos w:val="beneathText"/></w:footnotePr></w:settings>');
  // exactly ONE footnotePr tag -- a v2-style blind insert would have produced two
  assert.equal((out.match(/<w:footnotePr>/g) || []).length, 1);
});

test('injectNotePrInto: an existing SELF-CLOSING tag is also replaced (not just the open/close form)', { skip }, () => {
  const h = require(HARNESS);
  const out = h.injectNotePrInto('<w:settings><w:footnotePr/></w:settings>', 'footnote', { numFmt: 'lowerRoman' }, /<w:settings\b[^>]*>/);
  assert.equal(out, '<w:settings><w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr></w:settings>');
});

test('injectNotePrInto: throws a NAMED error if no existing tag AND no matching open-tag anchor is found (never a silent no-op)', { skip }, () => {
  const h = require(HARNESS);
  assert.throws(() => h.injectNotePrInto('<w:nothing/>', 'footnote', { numFmt: 'decimal' }, /<w:settings\b[^>]*>/), /no matching open tag/);
});

test('injectDocWideNotePr: delegates to injectNotePrInto anchored on <w:settings>, no pre-existing tag to clobber', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:settings><w:defaultTabStop w:val="720"/></w:settings>';
  const out = h.injectDocWideNotePr(xml, 'endnote', { numFmt: 'upperRoman' });
  assert.equal(out, '<w:settings><w:endnotePr><w:numFmt w:val="upperRoman"/></w:endnotePr><w:defaultTabStop w:val="720"/></w:settings>');
});

test('injectIntoSectionNotePr: targets the Nth sectPr (0-based, document order), leaves the others byte-identical', { skip }, () => {
  const h = require(HARNESS);
  const documentXml = '<w:body><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p/><w:sectPr/></w:body>';
  const out = h.injectIntoSectionNotePr(documentXml, 1, 'footnote', { numFmt: 'lowerRoman' });
  // section 0 (self-closing, untouched) is byte-identical
  assert.match(out, /<w:p><w:pPr><w:sectPr\/><\/w:pPr><\/w:p>/);
  // section 1 (the body-trailing one) now carries the injected footnotePr
  assert.match(out, /<w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman"\/><\/w:footnotePr><\/w:sectPr><\/w:body>/);
});

test('injectIntoSectionNotePr: TWO SEPARATE calls on the SAME document (one per section) each leave the OTHER section untouched', { skip }, () => {
  const h = require(HARNESS);
  const documentXml = '<w:body><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p/><w:sectPr/></w:body>';
  const afterS0 = h.injectIntoSectionNotePr(documentXml, 0, 'footnote', { numFmt: 'lowerRoman' });
  const afterBoth = h.injectIntoSectionNotePr(afterS0, 1, 'footnote', { numStart: '7' });
  assert.match(afterBoth, /<w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman"\/><\/w:footnotePr><\/w:sectPr><\/w:pPr>/);
  assert.match(afterBoth, /<w:sectPr><w:footnotePr><w:numStart w:val="7"\/><\/w:footnotePr><\/w:sectPr><\/w:body>/);
});

test('injectIntoSectionNotePr: an open/close sectPr gets the tag inserted right after its OWN opening tag (schema order, before pgSz)', { skip }, () => {
  const h = require(HARNESS);
  const documentXml = '<w:body><w:sectPr><w:pgSz w:w="12240"/></w:sectPr></w:body>';
  const out = h.injectIntoSectionNotePr(documentXml, 0, 'endnote', { pos: 'docEnd' });
  assert.equal(out, '<w:body><w:sectPr><w:endnotePr><w:pos w:val="docEnd"/></w:endnotePr><w:pgSz w:w="12240"/></w:sectPr></w:body>');
});

test('injectIntoSectionNotePr: an out-of-range section index throws a NAMED error, never a silent no-op', { skip }, () => {
  const h = require(HARNESS);
  const documentXml = '<w:body><w:sectPr/></w:body>'; // one section only
  assert.throws(() => h.injectIntoSectionNotePr(documentXml, 1, 'footnote', { numFmt: 'decimal' }), /no sectPr at index 1/);
});

test('sectPrBlocksIn / storedParasIn: the same structured extraction shape the harness uses for its own SETUP gate (sectPrBlocksIn is the SRC parser\'s own function, reused -- never a second implementation)', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.sectPrBlocksIn('<w:sectPr/><w:p/><w:sectPr><w:pgSz/></w:sectPr>'), ['<w:sectPr/>', '<w:sectPr><w:pgSz/></w:sectPr>']);
  assert.deepEqual(h.storedParasIn('<w:p><w:r><w:t>hello</w:t></w:r></w:p>'), ['hello']);
});
