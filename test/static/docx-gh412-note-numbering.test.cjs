'use strict';

/**
 * GH #412 (footnote/endnote numbering + separators) U2 v3: offline-only checks on
 * test/live/docx-gh412-note-numbering.live.cjs -- the file itself needs a real DS session and is
 * NOT run here. v2 (per a prior LIVE r1 review): v1's three numbering rounds measured the ENGINE's
 * OWN DEFAULT footnotePr, indistinguishable from "reset to default" -- v2 injects NON-default
 * values outside the engine (`injectNotePrXml`, pure JS, tested here) via the GENERIC, SHARED
 * `base.replaceZipEntry` (`docx-rewrite.live.cjs`, built for GH #410/#411, reused verbatim).
 * v3 (a pre-LIVE code review on the already-delivered v2 patch, THREE findings): (1) the v2
 * injector replaced the ENTIRE footnotePr/endnotePr block with only the four property children,
 * dropping any pre-existing `<w:footnote>`/`<w:endnote>` id-reference children (separator/
 * continuationSeparator customisation) -- `injectNotePrXml` now PRESERVES them, byte-for-byte, in
 * their original relative order, after the four properties; (2) the property order was
 * schema-invalid (`numFmt, numStart, numRestart, pos`) -- now `pos, numFmt, numStart, numRestart`
 * per CT_FtnDocProps/CT_EdnDocProps; (3) the same `copies.push`-after-`fileId`-lookup cleanup-leak
 * fix as GH #410/#411's own v3. PLUS two new DIAG helpers the review asked for: `rawNotePrTagOf`
 * (the raw tag text before/after injection) and `sectPrHasNotePrOverride` (does document.xml's own
 * sectPr carry a SECTION-level override that would take precedence over the document-wide value
 * this harness injects). ALSO carries the GH #408 reviewer's own lesson: every stored-text
 * presence check must be a STRUCTURED, per-element extractor, never a raw
 * `docXml.includes(wholeString)` on a multi-run/multi-element string.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { execFileSync } = require('node:child_process');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh412-note-numbering.live.cjs';
const skip = needsPrivate('test/live/docx-gh412-note-numbering.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

test('setupBody uses the CONFIRMED AddFootnote/AddEndnote + GetElement(0).AddText + MoveCursorToStart sequence, reused verbatim from GH #377', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /doc\.AddFootnote\(\)/);
  assert.match(body, /doc\.AddEndnote\(\)/);
  assert.match(body, /note\.GetElement\(0\)/);
  assert.match(body, /doc\.MoveCursorToStart\(\)/);
});

test('setupBody creates a second section via the CONFIRMED doc.CreateSection(anchor) + next-paragraph GetSection() sequence', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /doc\.CreateSection\(p1\)/);
  assert.match(body, /GetSection\(\)/);
});

test('setupBody never CALLS a footnote/endnote numbering or separator setter (CONFIRMED absent on BOTH ApiDocument and ApiSection, a prior LIVE r1 review DISCOVERY) -- a prose mention of the finding is fine, a call is not', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.doesNotMatch(body, /\.SetFootnoteNumFormat\(/);
  assert.doesNotMatch(body, /\.SetFootnoteNumberingFormat\(/);
  assert.doesNotMatch(body, /\.SetFootnoteRestart\(/);
  assert.doesNotMatch(body, /\.SetFootnoteSeparator\(/);
});

test('injectNotePrXml: sets NON-DEFAULT numFmt/numStart/numRestart/pos in SCHEMA ORDER (pos, numFmt, numStart, numRestart), replacing an existing block (open/close or self-closing) or inserting one if absent, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const values = { numFmt: h.FOOTNOTE_NUMFMT, numStart: h.FOOTNOTE_NUMSTART, numRestart: h.FOOTNOTE_NUMRESTART, pos: h.FOOTNOTE_POS };
  // absent -> inserted right after <w:settings ...>, in CT_FtnDocProps schema order (v3 fix #2:
  // the prior v2 wrote numFmt/numStart/numRestart/pos, which is schema-invalid order).
  const inserted = h.injectNotePrXml('<w:settings xmlns:w="ns"><w:trackChanges/></w:settings>', 'footnote', values);
  assert.equal(inserted, '<w:settings xmlns:w="ns"><w:footnotePr><w:pos w:val="beneathText"/><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachSect"/></w:footnotePr><w:trackChanges/></w:settings>');
  assert.deepEqual(h.storedNotePrIn(inserted, 'footnote'), { present: true, numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachSect', pos: 'beneathText' });
  // present (self-closing engine default) -> REPLACED, not duplicated.
  const replaced = h.injectNotePrXml('<w:settings><w:footnotePr/><w:trackChanges/></w:settings>', 'footnote', values);
  assert.equal((replaced.match(/<w:footnotePr/g) || []).length, 1, 'must not duplicate the block');
  assert.deepEqual(h.storedNotePrIn(replaced, 'footnote'), { present: true, numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachSect', pos: 'beneathText' });
  assert.match(replaced, /<w:trackChanges\/>/, 'a sibling element must survive the replacement');
  // present (open/close with children) -> REPLACED.
  const replacedOpenClose = h.injectNotePrXml('<w:settings><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:settings>', 'footnote', values);
  assert.deepEqual(h.storedNotePrIn(replacedOpenClose, 'footnote'), { present: true, numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachSect', pos: 'beneathText' });
  // NEG. KONTROLL: no <w:settings> open tag at all -> throws, named, never a silent no-op.
  assert.throws(() => h.injectNotePrXml('<w:other/>', 'footnote', values), /no <w:settings> open tag found/);
  // endnote uses its own tag.
  const endnoteInserted = h.injectNotePrXml('<w:settings></w:settings>', 'endnote', values);
  assert.match(endnoteInserted, /<w:endnotePr>/);
});

test('injectNotePrXml: v3 fix #1 -- PRESERVES existing <w:footnote>/<w:endnote> id-reference children (separator/continuationSeparator customisation), never drops them, in their original relative order, AFTER the four property sub-elements', { skip }, () => {
  const h = require(HARNESS);
  const values = { numFmt: h.FOOTNOTE_NUMFMT, numStart: h.FOOTNOTE_NUMSTART, numRestart: h.FOOTNOTE_NUMRESTART, pos: h.FOOTNOTE_POS };
  const withRefs = '<w:settings><w:footnotePr><w:numFmt w:val="decimal"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr></w:settings>';
  const out = h.injectNotePrXml(withRefs, 'footnote', values);
  assert.equal((out.match(/<w:footnote\b[^>]*\/>/g) || []).length, 2, 'both id-reference children must survive');
  assert.match(out, /<w:footnote w:id="-1"\/>/);
  assert.match(out, /<w:footnote w:id="0"\/>/);
  assert.equal(out, '<w:settings><w:footnotePr><w:pos w:val="beneathText"/><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachSect"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr></w:settings>');
  assert.deepEqual(h.storedNotePrIn(out, 'footnote'), { present: true, numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachSect', pos: 'beneathText' });

  // endnote uses its own child tag (<w:endnote>, not <w:footnote>) -- inside an endnotePr block, a
  // (schema-invalid) footnote-tagged child must NOT be preserved, only the matching endnote-tagged one.
  const endnoteMixed = '<w:settings><w:endnotePr><w:numFmt w:val="decimal"/><w:endnote w:id="-1"/><w:footnote w:id="0"/></w:endnotePr></w:settings>';
  const endnoteOut = h.injectNotePrXml(endnoteMixed, 'endnote', values);
  const endnoteBlock = endnoteOut.match(/<w:endnotePr>[\s\S]*?<\/w:endnotePr>/)[0];
  assert.match(endnoteBlock, /<w:endnote w:id="-1"\/>/, 'the matching endnote-tagged child must be preserved');
  assert.doesNotMatch(endnoteBlock, /<w:footnote\b/, 'a mismatched footnote-tagged child must NOT be preserved into an endnotePr block');
});

test('storedParasIn: extracts every paragraph own concatenated run text (never a raw multi-run substring search), POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r><w:r><w:t>c</w:t></w:r></w:p></w:body>';
  assert.deepEqual(h.storedParasIn(xml), ['a', 'bc']);
  assert.deepEqual(h.storedParasIn(''), []);
});

test('storedNoteContentIds: excludes the reserved separator/continuationSeparator ids (0/1), POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:footnote w:id="0"/><w:footnote w:id="1"/><w:footnote w:id="2"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:t>y</w:t></w:r></w:p></w:footnote>';
  assert.deepEqual(h.storedNoteContentIds(xml, 'footnote'), ['2', '3']);
  assert.deepEqual(h.storedNoteContentIds('', 'footnote'), []);
});

test('storedNoteContentText: joins every <w:t> inside ONE note block by id, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:footnote w:id="2"><w:p><w:r><w:t>hel</w:t></w:r><w:r><w:t>lo</w:t></w:r></w:p></w:footnote>';
  assert.equal(h.storedNoteContentText(xml, 'footnote', '2'), 'hello');
  assert.equal(h.storedNoteContentText(xml, 'footnote', '99'), null);
});

test('storedNotePrIn: extracts numFmt/numStart/numRestart/pos from the SAME footnotePr/endnotePr block only, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const settingsXml = '<w:settings>'
    + '<w:footnotePr><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/><w:numRestart w:val="eachSect"/></w:footnotePr>'
    + '<w:endnotePr><w:numFmt w:val="decimal"/><w:pos w:val="docEnd"/></w:endnotePr>'
    + '</w:settings>';
  assert.deepEqual(h.storedNotePrIn(settingsXml, 'footnote'), { present: true, numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachSect', pos: null });
  assert.deepEqual(h.storedNotePrIn(settingsXml, 'endnote'), { present: true, numFmt: 'decimal', numStart: null, numRestart: null, pos: 'docEnd' });
  // NEG. KONTROLL: no footnotePr/endnotePr at all -> present:false, never a throw.
  assert.deepEqual(h.storedNotePrIn('<w:settings></w:settings>', 'footnote'), { present: false });
  assert.deepEqual(h.storedNotePrIn('', 'footnote'), { present: false });
});

test('storedSeparatorTypesIn: detects the built-in separator/continuationSeparator notes by w:type, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.storedSeparatorTypesIn('<w:footnote w:id="0" w:type="separator"/><w:footnote w:id="1" w:type="continuationSeparator"/>'), { separator: true, continuationSeparator: true });
  assert.deepEqual(h.storedSeparatorTypesIn('<w:footnote w:id="2"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:footnote>'), { separator: false, continuationSeparator: false });
  assert.deepEqual(h.storedSeparatorTypesIn(''), { separator: false, continuationSeparator: false });
});

/**
 * roundOutcomeFailures() checks ok:false/found:false, receipt.code===REFUSED_SHAPE /
 * receipt.stage===PRE_DISPATCH, POZ+NEG on both axes independently -- the GH #403 reviewer's own
 * refinement, carried forward unchanged.
 */
test('roundOutcomeFailures flags ok:false/found:false AND receipt.code===REFUSED_SHAPE / receipt.stage===PRE_DISPATCH, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  const refusedReceipt = { code: 'REFUSED_SHAPE', stage: 'PRE_DISPATCH' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: refusedReceipt }), [refusedReceipt]);
  const cleanReceipt = { code: 'OK', stage: 'RUNTIME' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: cleanReceipt }), []);
  assert.deepEqual(h.roundOutcomeFailures({ receipt1: cleanReceipt, receipt2: refusedReceipt }), [refusedReceipt]);
});

test('addFootnoteStep / editFootnoteStep / deleteFootnoteStep / formatTextStep produce the CONFIRMED step shapes', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.addFootnoteStep('x', 'y'), { intent: 'add_footnote', selector: { text: 'x' }, text: 'y' });
  assert.deepEqual(h.editFootnoteStep('x', 'y'), { intent: 'edit_footnote', text: 'x', newText: 'y' });
  assert.deepEqual(h.deleteFootnoteStep('x'), { intent: 'delete_footnote', text: 'x' });
  assert.deepEqual(h.formatTextStep('x', { bold: true }), { intent: 'format_text', selector: { text: 'x' }, format: { bold: true } });
});

/**
 * The mandatory lesson, applied from the start here (per the card's own explicit re-statement):
 * every round step this harness sends to the product passes the product's OWN pre-dispatch
 * validation, offline, GREEN on the harness's own step-builders; RED control reproduces a plausible
 * wrong shape and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['add_footnote', [h.addFootnoteStep(h.P_ADD_TARGET, h.FN_ADDED_TEXT)]],
    ['edit_footnote', [h.editFootnoteStep(h.FN1_TEXT, h.FN1_NEW_TEXT)]],
    ['delete_footnote', [h.deleteFootnoteStep(h.FN2_TEXT)]],
    ['format_text', [h.formatTextStep(h.P_WITNESS, { bold: true })]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: add_footnote without a selector is refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  const r = await validationStage([{ intent: 'add_footnote', text: h.FN_ADDED_TEXT }]);
  assert.equal(r.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_ANCHOR1', 'P_ANCHOR2', 'P_ADD_TARGET', 'P_WITNESS', 'FN1_TEXT', 'FN1_NEW_TEXT',
    'FN2_TEXT', 'EN1_TEXT', 'FN_WITNESS_TEXT', 'EN_WITNESS_TEXT', 'FN_ADDED_TEXT'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});

test('the requested footnotePr values are NON-DEFAULT (the whole point of v2): none equal the ECMA-376 default (decimal/1/continuous/pageBottom)', { skip }, () => {
  const h = require(HARNESS);
  assert.notEqual(h.FOOTNOTE_NUMFMT, 'decimal');
  assert.notEqual(h.FOOTNOTE_NUMSTART, '1');
  assert.notEqual(h.FOOTNOTE_NUMRESTART, 'continuous');
  assert.notEqual(h.FOOTNOTE_POS, 'pageBottom');
});

test('base.replaceZipEntry + injectNotePrXml together: end-to-end on a REAL, freshly-built zip -- settings.xml gets the NON-default footnotePr, document.xml is byte-identical, every OTHER zip entry survives', { skip }, () => {
  const base = require('../live/docx-rewrite.live.cjs');
  const h = require(HARNESS);
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'gh412-test-'));
  try {
    const zipPath = path.join(dir, 'tiny.docx');
    const buildScript = `
import zipfile
with zipfile.ZipFile(${JSON.stringify(zipPath)}, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('word/settings.xml', '<?xml version="1.0"?><w:settings xmlns:w="ns"><w:footnotePr/><w:trackChanges/></w:settings>')
    z.writestr('word/document.xml', '<?xml version="1.0"?><w:document><w:body><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>')
`;
    const buildScriptPath = path.join(dir, 'build.py');
    fs.writeFileSync(buildScriptPath, buildScript);
    execFileSync('python3', ['-I', buildScriptPath]);

    const before = fs.readFileSync(zipPath);
    const readSettings = execFileSync('python3', ['-I', '-c', `
import zipfile
with zipfile.ZipFile(${JSON.stringify(zipPath)}) as z:
    print(z.read('word/settings.xml').decode())
`]).toString();
    const newSettings = h.injectNotePrXml(readSettings, 'footnote', { numFmt: h.FOOTNOTE_NUMFMT, numStart: h.FOOTNOTE_NUMSTART, numRestart: h.FOOTNOTE_NUMRESTART, pos: h.FOOTNOTE_POS });
    const after = base.replaceZipEntry(before, 'word/settings.xml', Buffer.from(newSettings, 'utf8'));
    const outPath = path.join(dir, 'out.docx');
    fs.writeFileSync(outPath, after);
    const readJson = execFileSync('python3', ['-I', '-c', `
import zipfile, json
with zipfile.ZipFile(${JSON.stringify(outPath)}) as z:
    print(json.dumps({'names': z.namelist(), 'settings': z.read('word/settings.xml').decode(), 'document': z.read('word/document.xml').decode()}))
`]).toString();
    const result = JSON.parse(readJson);
    assert.deepEqual(result.names.sort(), ['word/document.xml', 'word/settings.xml']);
    assert.deepEqual(h.storedNotePrIn(result.settings, 'footnote'), { present: true, numFmt: 'lowerRoman', numStart: '3', numRestart: 'eachSect', pos: 'beneathText' });
    assert.match(result.settings, /<w:trackChanges\/>/, 'the pre-existing sibling element must survive');
    assert.equal(result.document, '<?xml version="1.0"?><w:document><w:body><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>');
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('rawNotePrTagOf: v3 DIAG ask -- returns the raw, unparsed footnotePr/endnotePr tag text (open/close or self-closing), or null if absent, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.rawNotePrTagOf('<w:settings><w:footnotePr/></w:settings>', 'footnote'), '<w:footnotePr/>');
  const openClose = '<w:settings><w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr></w:settings>';
  assert.equal(h.rawNotePrTagOf(openClose, 'footnote'), '<w:footnotePr><w:numFmt w:val="decimal"/></w:footnotePr>');
  assert.equal(h.rawNotePrTagOf('<w:settings></w:settings>', 'footnote'), null);
  assert.equal(h.rawNotePrTagOf('<w:settings><w:endnotePr/></w:settings>', 'footnote'), null, 'must not cross-match the other kind\'s tag');
  assert.equal(h.rawNotePrTagOf('<w:settings><w:endnotePr/></w:settings>', 'endnote'), '<w:endnotePr/>');
});

test('sectPrHasNotePrOverride: v3 DIAG ask -- true only when a <w:sectPr> block itself carries a SECTION-level footnotePr/endnotePr override, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const withOverride = '<w:document><w:body><w:p/><w:sectPr><w:footnotePr><w:numFmt w:val="upperRoman"/></w:footnotePr><w:pgSz/></w:sectPr></w:body></w:document>';
  assert.equal(h.sectPrHasNotePrOverride(withOverride, 'footnote'), true);
  assert.equal(h.sectPrHasNotePrOverride(withOverride, 'endnote'), false, 'must not cross-match the other kind');
  const withoutOverride = '<w:document><w:body><w:p/><w:sectPr><w:pgSz/></w:sectPr></w:body></w:document>';
  assert.equal(h.sectPrHasNotePrOverride(withoutOverride, 'footnote'), false);
  assert.equal(h.sectPrHasNotePrOverride('', 'footnote'), false);
  // NEG. KONTROLL: a footnotePr OUTSIDE any sectPr block (i.e. the document-wide one, not a
  // section-level override) must not be mistaken for a section-level override.
  const documentWideOnly = '<w:document><w:body><w:p/><w:sectPr><w:pgSz/></w:sectPr></w:body></w:document><w:footnotePr/>';
  assert.equal(h.sectPrHasNotePrOverride(documentWideOnly, 'footnote'), false);
});
