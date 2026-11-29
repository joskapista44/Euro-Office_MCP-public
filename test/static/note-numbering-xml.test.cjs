'use strict';

/**
 * GH #430 (parent #370): offline unit tests for src/adapters/docx/note-numbering-xml.cjs -- the
 * pure XML parser behind read_note_numbering. No broker, no driver, no live DS.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { parseNoteNumbering, sectPrBlocksIn, notePrFieldsOf, resolveFields, stripRevisionMarkup } = require('../../src/adapters/docx/note-numbering-xml.cjs');

const ABSENT = { value: null, source: 'absent' };
const allAbsent = () => ({ numFmt: ABSENT, numStart: ABSENT, numRestart: ABSENT, pos: ABSENT });

test('parseNoteNumbering: a single-section document with no footnotePr/endnotePr anywhere -- every field absent', () => {
  const settingsXml = '<w:settings><w:defaultTabStop w:val="720"/></w:settings>';
  const documentXml = '<w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.deepEqual(sections, [{ sectionIndex: 0, footnote: allAbsent(), endnote: allAbsent() }]);
});

test('parseNoteNumbering: a document-wide footnotePr in settings.xml, no section override -- every section falls back to source:document', () => {
  const settingsXml = '<w:settings><w:footnotePr><w:pos w:val="pageBottom"/><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="continuous"/></w:footnotePr></w:settings>';
  const documentXml = '<w:body><w:p/><w:sectPr/></w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.deepEqual(sections, [{
    sectionIndex: 0,
    footnote: { numFmt: { value: 'decimal', source: 'document' }, numStart: { value: '1', source: 'document' }, numRestart: { value: 'continuous', source: 'document' }, pos: { value: 'pageBottom', source: 'document' } },
    endnote: allAbsent(),
  }]);
});

test('parseNoteNumbering: a pPr-embedded sectPr (section 0, closing a non-final section) carries its OWN footnotePr -- source:section, the document-wide value is NOT used for that field', () => {
  const settingsXml = '<w:settings><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:settings>';
  // two sections: section 0 ends at the pPr-embedded sectPr, section 1 is the body-trailing one
  const documentXml = '<w:body>'
    + '<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/></w:footnotePr></w:sectPr></w:pPr></w:p>'
    + '<w:p/>'
    + '<w:sectPr/>'
    + '</w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.equal(sections.length, 2);
  assert.deepEqual(sections[0].footnote.numFmt, { value: 'lowerRoman', source: 'section' });
  assert.deepEqual(sections[0].footnote.numStart, { value: '3', source: 'section' });
  // the section's own sectPr did not carry numRestart/pos -- falls back to the document (absent here, since settings.xml has none)
  assert.deepEqual(sections[0].footnote.numRestart, ABSENT);
  assert.deepEqual(sections[0].footnote.pos, ABSENT);
  // the SECOND (body-trailing) section has no sectPr-level override at all -- falls back to document
  assert.deepEqual(sections[1].footnote.numFmt, { value: 'decimal', source: 'document' });
});

test('parseNoteNumbering: per-field resolution -- a section overrides ONLY numFmt; numStart/numRestart/pos still come from the document', () => {
  const settingsXml = '<w:settings><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="continuous"/><w:pos w:val="pageBottom"/></w:footnotePr></w:settings>';
  const documentXml = '<w:body><w:p/><w:sectPr><w:footnotePr><w:numFmt w:val="upperRoman"/></w:footnotePr></w:sectPr></w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.deepEqual(sections[0].footnote, {
    numFmt: { value: 'upperRoman', source: 'section' },
    numStart: { value: '1', source: 'document' },
    numRestart: { value: 'continuous', source: 'document' },
    pos: { value: 'pageBottom', source: 'document' },
  });
});

test('parseNoteNumbering: footnote and endnote are resolved INDEPENDENTLY -- a section overriding only footnotePr leaves endnote on the document value', () => {
  const settingsXml = '<w:settings><w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr></w:settings>';
  const documentXml = '<w:body><w:p/><w:sectPr><w:footnotePr><w:numFmt w:val="lowerLetter"/></w:footnotePr></w:sectPr></w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.deepEqual(sections[0].footnote.numFmt, { value: 'lowerLetter', source: 'section' });
  assert.deepEqual(sections[0].endnote.numFmt, { value: 'decimal', source: 'document' });
});

test('parseNoteNumbering: a self-closing sectPr (no properties at all) counts as its own section, and is not confused with an open/close one', () => {
  const documentXml = '<w:body><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p/><w:sectPr/></w:body>';
  const sections = parseNoteNumbering('', documentXml);
  assert.equal(sections.length, 2);
  assert.deepEqual(sections[0].footnote, allAbsent());
  assert.deepEqual(sections[1].footnote, allAbsent());
});

test('parseNoteNumbering: zero sectPr blocks (malformed/truncated document.xml) -> an empty array, never a guess', () => {
  assert.deepEqual(parseNoteNumbering('<w:settings/>', '<w:body><w:p/></w:body>'), []);
});

test('sectPrBlocksIn: order is preserved, self-closing and open/close forms both counted', () => {
  const xml = '<w:sectPr/><w:p><w:sectPr><w:pgSz/></w:sectPr></w:p><w:sectPr/>';
  const blocks = sectPrBlocksIn(xml);
  assert.equal(blocks.length, 3);
  assert.equal(blocks[0], '<w:sectPr/>');
  assert.equal(blocks[1], '<w:sectPr><w:pgSz/></w:sectPr>');
});

test('notePrFieldsOf: w:numFmt/w:pos elsewhere in the SAME block (outside footnotePr/endnotePr) is never picked up -- sub-tag lookup is scoped to the matched block\'s own inner text', () => {
  // a pgSz sibling using w:w/w:h, nothing footnotePr-shaped nearby
  const block = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:sectPr>';
  assert.deepEqual(notePrFieldsOf(block, 'footnote'), { numFmt: 'decimal', numStart: null, numRestart: null, pos: null });
  assert.deepEqual(notePrFieldsOf(block, 'endnote'), { numFmt: null, numStart: null, numRestart: null, pos: null });
});

test('resolveFields: NEG control -- neither section nor document carries a value -> absent, never a guessed engine default', () => {
  const none = { numFmt: null, numStart: null, numRestart: null, pos: null };
  assert.deepEqual(resolveFields(none, none), allAbsent());
});

// ---- GH #430 v3 review: revision-tracking markup must not be mistaken for a real sectPr ----

test('sectPrBlocksIn: a w:pPrChange carrying a STALE, nested sectPr (a tracked section-break edit) is NOT counted as an extra section', () => {
  const documentXml = '<w:body>'
    + '<w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr></w:sectPr>'
    + '<w:pPrChange w:id="1" w:author="X"><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:sectPr></w:pPr></w:pPrChange>'
    + '</w:pPr></w:p>'
    + '<w:p/><w:sectPr/>'
    + '</w:body>';
  const sections = parseNoteNumbering('', documentXml);
  // exactly two sections (the pPrChange's own nested sectPr must NOT count as a third)
  assert.equal(sections.length, 2);
  // section 0's real (post-change) value is the OUTER one, lowerRoman -- never the stale decimal
  assert.deepEqual(sections[0].footnote.numFmt, { value: 'lowerRoman', source: 'section' });
});

test('sectPrBlocksIn: a w:sectPrChange child (a tracked section-PROPERTY edit, nested INSIDE the real sectPr) does not truncate the outer block or leak its stale value', () => {
  const documentXml = '<w:body>'
    + '<w:sectPr>'
    + '<w:sectPrChange w:id="2" w:author="X"><w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:sectPr></w:sectPrChange>'
    + '<w:footnotePr><w:numFmt w:val="upperRoman"/></w:footnotePr>'
    + '</w:sectPr>'
    + '</w:body>';
  const sections = parseNoteNumbering('', documentXml);
  assert.equal(sections.length, 1);
  // the REAL (current) footnotePr, positioned AFTER the sectPrChange child, must still be found --
  // a lazy, unstripped regex would terminate the outer match at the INNER </w:sectPr> and miss it.
  assert.deepEqual(sections[0].footnote.numFmt, { value: 'upperRoman', source: 'section' });
});

test('stripRevisionMarkup: removes both revision wrappers whole, leaves everything else byte-identical', () => {
  const xml = 'A<w:pPrChange><w:pPr><w:sectPr/></w:pPr></w:pPrChange>B<w:sectPrChange><w:sectPr/></w:sectPrChange>C';
  assert.equal(stripRevisionMarkup(xml), 'ABC');
});

test('stripRevisionMarkup: NEG control -- a document with neither wrapper is untouched', () => {
  const xml = '<w:body><w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:sectPr></w:body>';
  assert.equal(stripRevisionMarkup(xml), xml);
});

// ---- GH #481 U2d (LIVE finding, a code-read): the STORED XML this parser is handed after a
// set_note_numbering write + save + reopen -- verbatim fragments, both the wrong and the one
// correct observation, to confirm this parser reads them CORRECTLY either way. The write/save
// path delivers the wrong pos VALUE (a confirmed engine-side bug, not fixed here); this test
// proves the read side is not ALSO wrong -- a mismatched report would otherwise be
// indistinguishable from "the parser misread a correctly-written value". ----

test('parseNoteNumbering: the ACTUAL stored XML from a document-scope footnote write (requested pageBottom, the engine persisted beneathText instead) -- read back exactly as stored, in both sections, never corrected or guessed', () => {
  const settingsXml = '<w:settings><w:footnotePr><w:pos w:val="pageBottom" /><w:numFmt w:val="decimal" /><w:numStart w:val="1" /><w:numRestart w:val="continuous" /></w:footnotePr></w:settings>';
  const documentXml = '<w:body><w:p/><w:p><w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman" /><w:numRestart w:val="continuous" /><w:numStart w:val="3" /><w:pos w:val="beneathText" /></w:footnotePr></w:sectPr></w:pPr></w:p>'
    + '<w:p/><w:sectPr><w:footnotePr><w:numFmt w:val="lowerRoman" /><w:numRestart w:val="continuous" /><w:numStart w:val="3" /><w:pos w:val="beneathText" /></w:footnotePr></w:sectPr></w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.equal(sections.length, 2);
  for (const sec of sections) {
    assert.deepEqual(sec.footnote.pos, { value: 'beneathText', source: 'section' }, JSON.stringify(sec));
    assert.deepEqual(sec.footnote.numStart, { value: '3', source: 'section' });
  }
});

test('parseNoteNumbering: the ACTUAL stored XML from a section-scope endnote write (requested sectEnd, the engine persisted docEnd instead) -- read back exactly as stored, on the targeted section only', () => {
  const settingsXml = '<w:settings><w:endnotePr><w:pos w:val="docEnd" /><w:numFmt w:val="lowerRoman" /><w:numStart w:val="1" /><w:numRestart w:val="continuous" /></w:endnotePr></w:settings>';
  const documentXml = '<w:body><w:p/><w:p><w:pPr><w:sectPr/></w:pPr></w:p>'
    + '<w:p/><w:sectPr><w:endnotePr><w:numFmt w:val="lowerLetter" /><w:numRestart w:val="eachSect" /><w:numStart w:val="9" /><w:pos w:val="docEnd" /></w:endnotePr></w:sectPr></w:body>';
  const sections = parseNoteNumbering(settingsXml, documentXml);
  assert.equal(sections.length, 2);
  assert.deepEqual(sections[0].endnote.pos, { value: 'docEnd', source: 'document' }, 'the untargeted section still falls back to the document sample, unaffected');
  assert.deepEqual(sections[1].endnote, {
    numFmt: { value: 'lowerLetter', source: 'section' }, numStart: { value: '9', source: 'section' },
    numRestart: { value: 'eachSect', source: 'section' }, pos: { value: 'docEnd', source: 'section' },
  });
});

test('parseNoteNumbering: the control case -- a section-scope footnote write that DID persist the requested value (beneathText) reads back the SAME way as the two wrong cases above -- the parser does not and cannot distinguish "correct" from "wrong", it reports what is actually stored', () => {
  const documentXml = '<w:body><w:p/><w:sectPr><w:footnotePr><w:numFmt w:val="upperLetter" /><w:numStart w:val="5" /><w:numRestart w:val="eachPage" /><w:pos w:val="beneathText" /></w:footnotePr></w:sectPr></w:body>';
  const sections = parseNoteNumbering('', documentXml);
  assert.deepEqual(sections[0].footnote.pos, { value: 'beneathText', source: 'section' });
});
