'use strict';

/**
 * GH #229 (core run-formatting, PREPARATION; the release itself is an OWNER DECISION, alongside #228): format_text joining
 * the DOCX WRITE allowlist next to rewrite_paragraph, behind the SAME per-format gate. Design: docs/GH229-FORMAT-TEXT-PRODUCT-DECISION.md.
 * Selector reuses REWRITE_SELECTOR verbatim (whole-paragraph targeting for the parent); format accepts the seven
 * PRESERVED_PROPERTIES keys (src/adapters/docx/families/text.cjs:28) PLUS (GH #230, docs/GH230-FORMAT-TEXT-COLOR-HIGHLIGHT-
 * VERTALIGN-DECISION.md) color/highlight/vertAlign PLUS (GH #231, docs/GH231-FORMAT-TEXT-PARAGRAPH-PROPS-DECISION.md)
 * alignment/spaceBefore/spaceAfter/indentLeft/indentRight/indentFirstLine/shading PLUS (GH #232, docs/GH232-FORMAT-TEXT-TABS-BORDERS-
 * PAGINATION-DECISION.md) tabs/border{Top,Bottom,Left,Right}/keepNext/keepLines/pageBreakBefore/widowControl and (GH #231b, decision doc section 8) `lineSpacing`, once its READ round-trip defect (GH231 decision doc section 5) was fixed -- `style` stays
 * out.
 *
 * GH #229 SECOND SLICE (matchText / substring-range targeting, decision doc section 12): the parent's own OPTIONAL literal
 * substring, reusing the adapter's EXISTING ambiguity contract (families/formatting.cjs's `isRange`/`rangeState`/
 * `rangeTerminal`/`parentAddressable`, :260-373) unchanged -- never re-implemented in this schema. A non-empty string is the
 * only pre-dispatch check; substring-within-parent ambiguity and the parent's own document-wide text uniqueness are
 * EXECUTION-time fail-closed classifications, the same way whole-paragraph selector ambiguity already is.
 *
 * These tests describe the state AFTER the owner's GO; before it, the gate commit that makes them true is not merged (the
 * #228 proposal's "BEFORE" column, extended the same way for this intent). Offline only -- the product handler runs the REAL
 * docx adapter / executor / lifecycle on test/fakes/fake-docx-driver.cjs's `applyFormat`/`applyRangeFormat` (dispatch chosen
 * by `meta.matchText`'s presence, test/fakes/fake-docx-driver.cjs:1084); the LIVE acceptance is
 * test/live/gh229-format-text-product.live.cjs (not run by the author).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver, htmlOf } = require('../fakes/fake-docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const W = require('../../src/server/write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const FILE = '1303626';
const RICH = { bold: true, italic: true, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const WANTED = { bold: false, italic: false, underline: true, strike: true, fontFamily: 'Calibri', fontSize: 14, language: 'en-US' };
const TARGET = 'GH229 TARGET PARAGRAPH';
const OTHER = 'GH229 OTHER PARAGRAPH';
const TWIN = 'GH229 TWIN';
// GH #229 second slice (matchText / range targeting) fixtures:
const RANGE_HOST = 'GH229B prefix NEEDLE suffix'; // a unique parent whose own text occurs once; NEEDLE occurs once inside it
const DOUBLE_HOST = 'GH229B double NEEDLE and NEEDLE again'; // a unique parent, but NEEDLE occurs TWICE inside it
// MIXED_HOST's own text, pre-split into two runs with DIFFERENT starting formats, where the matchText
// substring 'NEE' + 'DLE' spans the run boundary -- the "mixed starting runs" case.
const MIXED_HOST_PREFIX = 'GH229B mixed before NEE';
const MIXED_HOST_SUFFIX = 'DLE after';
const MIXED_HOST = MIXED_HOST_PREFIX + MIXED_HOST_SUFFIX;
const MIXED_RUN_A = { ...RICH, bold: true, fontFamily: 'Arial' };
const MIXED_RUN_B = { ...RICH, bold: false, fontFamily: 'Courier New' };
// RANGE_TWIN's own text repeats TWICE in the document (like TWIN), but with DIFFERENT neighbors each
// time -- the selector (before/after context) can therefore resolve to ONE specific occurrence, unlike
// TWIN. This isolates `parentAddressable`'s document-wide, anchor-BLIND text check (families/
// formatting.cjs:344-353) from ordinary selector ambiguity.
const RANGE_TWIN = 'GH229B range twin NEEDLE host';
const doc = () => [
  { text: 'Heading', level: 1, props: { ...RICH, bold: false, italic: false } },
  { text: TARGET, props: RICH },
  { text: OTHER, props: RICH },
  { text: TWIN, props: { ...RICH, bold: false } },
  { text: TWIN, props: { ...RICH, bold: false } },
  { text: RANGE_HOST, props: RICH },
  { text: RANGE_TWIN, props: RICH },
  { text: DOUBLE_HOST, props: RICH },
  { text: RANGE_TWIN, props: RICH },
  { text: MIXED_HOST, runs: [{ text: MIXED_HOST_PREFIX, props: MIXED_RUN_A }, { text: MIXED_HOST_SUFFIX, props: MIXED_RUN_B }] },
  // trailing filler: selectorFrom's generated `after` context must be non-empty (SEL_TEXT minLength:1) --
  // without a paragraph following it, MIXED_HOST (the last block) would have no valid anchored selector.
  { text: 'GH229B closing filler', props: RICH },
];
const step = (selector, format = WANTED, extra = {}) => ({ intent: 'format_text', selector, format, ...extra });
const rangeStep = (selector, matchText, format = WANTED) => step(selector, format, { matchText });
const req = steps => ({ fileId: FILE, task: { steps } });

function selectorFrom(paragraphs, target) {
  const primary = normalizeInventory({ html: htmlOf(paragraphs), paragraphs });
  const b = primary.blocks.find(x => x.text === target);
  return { text: target, kind: b.kind, before: b.locator.context.before, after: b.locator.context.after };
}

function product() {
  const store = createStore(doc());
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });
  const writes = () => store.saves;
  return { store, tool, drivers, writes, opens: () => drivers.reduce((n, d) => n + d.calls.open, 0) };
}

/** read_formatting's own symmetry proof (src/server/read-tools.cjs:403-405, `formatOf`/`unitsOf`): rebuild the inventory
 * from the post-write live paragraphs and read the SAME `.format` field read_formatting's projection exposes. */
function readFormattingOf(paragraphs, text) {
  const inv = normalizeInventory({ html: htmlOf(paragraphs), paragraphs });
  return inv.blocks.find(b => b.text === text).format;
}

/** A range write (`applyRangeFormat`) never touches the paragraph-level `.format` field (only `paraKeys`,
 * always empty for this unit's seven text-only keys) -- it writes straight into `run.props`, with the SAME
 * half-points `fontSize*2` mirror `.props.fontSize` carries everywhere else in this driver (see the
 * SINGLE-PROPERTY write test's own comment). This undoes that ONE conversion so a run's stored `.props` can
 * be compared directly against the product-facing (points) `format` values this unit's schema uses. */
function pointsOf(runProps) {
  return { ...runProps, ...(runProps.fontSize !== undefined ? { fontSize: runProps.fontSize / 2 } : {}) };
}

// ---- the step schema (pre-dispatch) --------------------------------------------------------------------------------------

test('SCHEMA: every stable-selector form the resolver reads is accepted pre-dispatch, with a format step (text, heading+level, fingerprint, sectionHeading+paragraphOrdinal, before/after qualifiers, precondition)', () => {
  const forms = [
    { text: TARGET }, { text: TARGET, kind: 'paragraph', before: 'x', after: 'y' },
    { text: TARGET, headingPath: [{ level: 1, text: 'Heading' }] },
    { heading: 'Heading', level: 1 }, { fingerprint: 'abc123' },
    { sectionHeading: 'Heading', paragraphOrdinal: 2 }, { text: TARGET, precondition: { text: TARGET } },
  ];
  for (const sel of forms) {
    const v = D.validateDocxWriteRequest(req([step(sel)]));
    assert.equal(v.ok, true, `${JSON.stringify(sel)} -> ${v.code} ${v.reason}`);
  }
});

test("ADAPTER LIMITATION, NOT a schema gap: selector.contains:true is schema-valid (it's part of REWRITE_SELECTOR) but refused at plan-validation -- format_text's own plan() has not migrated substring-match-by-contains in M4 Wave 1 (src/adapters/docx/families/formatting.cjs:267); rewrite_paragraph has no such restriction", () => {
  const r = D.validateDocxWriteRequest(req([step({ text: TARGET, contains: true })]));
  assert.equal(r.code, 'REFUSED_SHAPE');
  assert.equal(r.dispatched, false);
  assert.match(r.reason, /not migrated in M4 Wave 1/);
});

test('SCHEMA: each of the seven run properties is individually accepted; physical locators and bookmark/tableCell/ref are NOT in the schema (UNKNOWN_FIELD)', () => {
  for (const [k, v] of Object.entries(WANTED)) {
    const r = D.validateDocxWriteRequest(req([step({ text: TARGET }, { [k]: v })]));
    assert.equal(r.ok, true, `${k} -> ${r.code} ${r.reason}`);
  }
  for (const k of ['index', 'position', 'offset', 'paragraphIndex', 'bookmark', 'tableCell', 'ref']) {
    const v = D.validateDocxWriteRequest(req([step({ text: TARGET, [k]: 1 })]));
    assert.equal(v.code, 'UNKNOWN_FIELD', k);
    assert.equal(v.dispatched, false, k);
  }
});

// ---- GH #229 second slice: matchText (substring/range targeting) --------------------------------------------------------

test('SCHEMA: matchText is now accepted pre-dispatch (a non-empty string); empty/whitespace-only/wrong-type is REFUSED_SHAPE', () => {
  const r = D.validateDocxWriteRequest(req([{ intent: 'format_text', selector: { text: TARGET }, format: WANTED, matchText: 'NEEDLE' }]));
  assert.equal(r.ok, true, `${r.code} ${r.reason}`);
  for (const bad of ['', '   ', 123, null]) {
    const v = D.validateDocxWriteRequest(req([{ intent: 'format_text', selector: { text: TARGET }, format: WANTED, matchText: bad }]));
    assert.equal(v.code, 'REFUSED_SHAPE', JSON.stringify(bad));
    assert.equal(v.dispatched, false, JSON.stringify(bad));
  }
});

test("SCHEMA: an unknown format field (style/borderBetween; color/highlight/vertAlign/alignment/spaceBefore/indentLeft/shading joined the schema in GH #230/#231, tabs/border*/pagination in GH #232, lineSpacing in GH #231b once its READ defect was fixed) is UNKNOWN_FIELD; an empty format or an unresolvable selector is REFUSED_SHAPE", () => {
  for (const k of ['style', 'borderBetween']) {
    const v = D.validateDocxWriteRequest(req([step({ text: TARGET }, { [k]: 'x' })]));
    assert.equal(v.code, 'UNKNOWN_FIELD', k);
  }
  assert.equal(D.validateDocxWriteRequest(req([step({ text: TARGET }, {})])).code, 'REFUSED_SHAPE', 'empty format names nothing to change');
  for (const sel of [{}, { kind: 'heading' }, { before: 'x' }, { precondition: { text: TARGET } }, { sectionHeading: 'Heading' }, { paragraphOrdinal: 1 }]) {
    const v = D.validateDocxWriteRequest(req([step(sel)]));
    assert.equal(v.code, 'REFUSED_SHAPE', JSON.stringify(sel));
  }
});

test('SCHEMA: malformed property values are refused pre-dispatch (wrong type, out-of-range fontSize, empty fontFamily/language, GH #324-follow-up: an invalid-looking language TAG, not just an empty/too-long one)', () => {
  const cases = [
    [{ bold: 'yes' }, 'REFUSED_SHAPE'], [{ italic: 1 }, 'REFUSED_SHAPE'],
    [{ fontFamily: '' }, 'REFUSED_SHAPE'], [{ fontFamily: 123 }, 'REFUSED_SHAPE'],
    [{ fontSize: 0 }, 'REFUSED_SHAPE'], [{ fontSize: -1 }, 'REFUSED_SHAPE'], [{ fontSize: 1639 }, 'REFUSED_SHAPE'], [{ fontSize: '14' }, 'REFUSED_SHAPE'],
    [{ language: '' }, 'REFUSED_SHAPE'], [{ language: 'x'.repeat(36) }, 'REFUSED_SHAPE'],
    // GH #324 follow-up: the SAME invalid examples gh264-docx-define-style.test.cjs already proves REFUSED_SHAPE
    // on the style field with -- the second subtag 'a' too short, an underscore instead of a hyphen, non-string.
    [{ language: 'not-a-lang-code' }, 'REFUSED_SHAPE'], [{ language: 'hu_HU' }, 'REFUSED_SHAPE'],
    [{ language: 'toolongprimarytag' }, 'REFUSED_SHAPE'], [{ language: 123 }, 'REFUSED_SHAPE'], [{ language: true }, 'REFUSED_SHAPE'],
  ];
  for (const [format, code] of cases) { const v = D.validateDocxWriteRequest(req([step({ text: TARGET }, format)])); assert.equal(v.code, code, `${JSON.stringify(format)} -> ${v.code} ${v.reason}`); }
  // the boundary values themselves are accepted
  assert.equal(D.validateDocxWriteRequest(req([step({ text: TARGET }, { fontSize: 1 })])).ok, true);
  assert.equal(D.validateDocxWriteRequest(req([step({ text: TARGET }, { fontSize: 1638 })])).ok, true);
  // and valid-shaped tags of every length this codebase already uses (GH #264's own list) are accepted
  for (const language of ['hu-HU', 'en', 'en-GB', 'zh-Hans-CN']) {
    const v = D.validateDocxWriteRequest(req([step({ text: TARGET }, { language })]));
    assert.equal(v.ok, true, `${language} -> ${v.code} ${v.reason}`);
  }
});

test('GH #324 follow-up, SECOND LAYER: the family\'s own normalizeWanted() refuses an invalid language tag directly -- not just the ajv schema in front of it', () => {
  const { normalizeWanted } = require('../../src/adapters/docx/families/formatting.cjs');
  for (const language of ['not-a-lang-code', 'hu_HU', 'x', 'toolongprimarytag']) {
    const r = normalizeWanted({ language });
    assert.equal(r.ok, false, JSON.stringify(language));
    assert.match(r.detail, /language/i, JSON.stringify(language));
  }
  for (const language of ['hu-HU', 'en', 'zh-Hans-CN']) {
    const r = normalizeWanted({ language });
    assert.equal(r.ok, true, JSON.stringify(language));
    assert.equal(r.wanted.language, language);
  }
});

test('GH #324 follow-up: format_text.language and define_style/modify_style text.language are validated by the SAME pattern -- one constant, not a hand-kept copy', () => {
  const { LANGUAGE_PATTERN } = require('../../src/adapters/docx/families/style-definition.cjs');
  // the ajv-shaped schema object isn't exported directly; probe it the same way the SCHEMA tests above do,
  // on a string that is exactly one character short of LANGUAGE_PATTERN's own longest-allowed subtag --
  // if format_text's pattern ever drifted from the style's, this boundary would move too.
  const primaryTooShort = 'a'; // LANGUAGE_PATTERN requires 2-3 letters for the primary subtag
  assert.equal(LANGUAGE_PATTERN.test(primaryTooShort), false);
  assert.equal(D.validateDocxWriteRequest(req([step({ text: TARGET }, { language: primaryTooShort })])).code, 'REFUSED_SHAPE');
  const primaryShortest = 'en'; // 2 letters, the pattern's own lower bound
  assert.equal(LANGUAGE_PATTERN.test(primaryShortest), true);
  assert.equal(D.validateDocxWriteRequest(req([step({ text: TARGET }, { language: primaryShortest })])).ok, true);
});

// GH #483 U4 (part 2): `noProof` is schema-accepted (D.validateDocxWriteRequest never rejects it,
// unlike language above -- there is no value-level shape to validate, the field itself is always
// refused) but STOPS at PRE_DISPATCH, before the fake driver is ever opened: the document server's
// converter drops every existing noProof mark on every save (U2c LIVE #ref + #ref), so a write
// here would never be a genuine, lasting primitive regardless of what the engine call does.
test('GH #483 U4: noProof in format_text stops PRE_DISPATCH with the specific named reason, the fake driver is NEVER opened', async () => {
  // validateDocxWriteRequest runs the family's own plan()/normalizeWanted() as part of PRE_DISPATCH
  // classification (not only the ajv type check) -- it ALREADY catches this, before a full
  // handler() call is even made; both surface the SAME named reason.
  const v = D.validateDocxWriteRequest(req([step({ text: TARGET }, { noProof: true })]));
  assert.equal(v.ok, false);
  assert.match(v.reason, /noproof-not-preserved-by-engine/);
  const p = product();
  const r = await p.tool.handler(req([step({ text: TARGET }, { noProof: true })]));
  assert.equal(r.ok, false);
  assert.equal(r.stage, 'PRE_DISPATCH');
  assert.equal(r.dispatched, false);
  assert.match(r.reason, /noproof-not-preserved-by-engine/);
  assert.equal(p.opens(), 0, 'the fake driver session is never opened for a refused-before-dispatch step');
});

test('GH #483 U4: noProof combined with an otherwise-valid field refuses the WHOLE step -- the valid field is never partially applied either', async () => {
  const p = product();
  const r = await p.tool.handler(req([step({ text: TARGET }, { ...WANTED, noProof: true })]));
  assert.equal(r.ok, false);
  assert.match(r.reason, /noproof-not-preserved-by-engine/);
  const after = p.store.durable;
  const target = after.find(x => x.text === TARGET);
  for (const [k, v] of Object.entries(RICH)) assert.deepEqual(target.props[k], v, `${k} unchanged -- no partial apply`);
});

// ---- the product handler, end to end on the fake transport -----------------------------------------------------------

test('EXACT TARGETING + PRESERVATION: one unique paragraph gets the new formatting; read_formatting symmetry proves it; the rest of the document is untouched', async () => {
  const p = product();
  const r = await p.tool.handler(req([step(selectorFrom(doc(), TARGET))]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.tool, 'docx_execute_task');
  assert.deepEqual(r.operations.map(o => o.status), ['APPLIED']);
  assert.equal(r.noOp, false);
  assert.equal(p.writes() >= 1, true);
  const after = p.store.durable;
  const target = after.find(x => x.text === TARGET);
  assert.ok(target, 'the target paragraph survives (format_text never renames text)');
  // `.format` (not `.props`) is the points-convention, read_formatting-symmetric field -- `.props.fontSize` carries the
  // driver's internal half-points mirror (test/fakes/fake-docx-driver.cjs's own SetFontSize convention) and is not part
  // of this product's public contract.
  for (const [k, v] of Object.entries(WANTED)) assert.deepEqual(target.format[k], v, `format.${k} applied`);
  // read_formatting's own symmetry proof (src/server/read-tools.cjs:403-405, `formatOf`/`unitsOf`): the inventory
  // projection built from the SAME live paragraphs reads the identical field.
  const read = readFormattingOf(after, TARGET);
  for (const [k, v] of Object.entries(WANTED)) assert.deepEqual(read[k], v, `read_formatting.format.${k} proves the write`);
  const other = after.find(x => x.text === OTHER);
  for (const [k, v] of Object.entries(RICH)) assert.deepEqual(other.props[k], v, `untouched paragraph's ${k} preserved`);
  assert.deepEqual(after.filter(x => x.text === TWIN).length, 2, 'the twin paragraphs are untouched');
  assert.equal(after.length, doc().length, 'no paragraph added or removed');
});

// GH #483 U4 (part 3): a successful write's own receipt carries a warning when the document's
// STORED state (read BEFORE this write's own execution, via corePropertiesSource) had noProof
// marks -- the document server's converter is LIVE-confirmed (U2c #ref + #ref) to drop ALL of
// them on EVERY save, independent of what this write touches, so the warning fires on an
// UNRELATED, perfectly valid write, never flips ok/code, and is purely additive.
function minimalStoredZip(name, data) {
  const nameBuf = Buffer.from(name, 'utf8');
  const local = Buffer.alloc(30);
  local.writeUInt32LE(0x04034b50, 0);
  local.writeUInt16LE(0, 8);
  local.writeUInt32LE(data.length, 18);
  local.writeUInt32LE(data.length, 22);
  local.writeUInt16LE(nameBuf.length, 26);
  const localEntry = Buffer.concat([local, nameBuf, data]);
  const central = Buffer.alloc(46);
  central.writeUInt32LE(0x02014b50, 0);
  central.writeUInt16LE(0, 10);
  central.writeUInt32LE(data.length, 20);
  central.writeUInt16LE(nameBuf.length, 28);
  central.writeUInt32LE(0, 42);
  const centralEntry = Buffer.concat([central, nameBuf]);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(1, 10);
  eocd.writeUInt32LE(centralEntry.length, 12);
  eocd.writeUInt32LE(localEntry.length, 16);
  return Buffer.concat([localEntry, centralEntry, eocd]);
}

test('GH #483 U4: a successful, UNRELATED write gets a noproof-marks-dropped-on-save warning when the stored package had noProof marks', async () => {
  const store = createStore(doc());
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const documentXml = '<w:document><w:body><w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>x</w:t></w:r></w:p><w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>y</w:t></w:r></w:p></w:body></w:document>';
  const cpsCalls = [];
  const corePropertiesSource = { readPackage: async fileId => { cpsCalls.push(fileId); return { ok: true, bytes: minimalStoredZip('word/document.xml', Buffer.from(documentXml, 'utf8')) }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver, corePropertiesSource });
  const r = await tool.handler(req([step({ text: TARGET })]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.warnings, ['noproof-marks-dropped-on-save:2']);
  // GH #485 U2b: countDocxPrewriteCensus merges the noProof census (GH #483 U4) and the
  // external-image census (GH #485 U2) into ONE corePropertiesSource.readPackage call -- this
  // fixture has no word/_rels/document.xml.rels part at all, so the second census adds no warning,
  // but the fetch itself is back to exactly one call.
  assert.deepEqual(cpsCalls, [FILE]);
});

test('GH #483 U4: no warning when the stored package has no noProof marks at all', async () => {
  const store = createStore(doc());
  const createDriver = () => createFakeDocxDriver(store, { saveObserver: true });
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const corePropertiesSource = { readPackage: async () => ({ ok: true, bytes: minimalStoredZip('word/document.xml', Buffer.from('<w:document><w:body><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:body></w:document>', 'utf8')) }) };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver, corePropertiesSource });
  const r = await tool.handler(req([step({ text: TARGET })]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.warnings, undefined);
});

test('GH #483 U4: no corePropertiesSource configured -- the write is unaffected, no warning, no crash (backward-compatible default)', async () => {
  const p = product(); // product() builds D.createDocxWriteTool WITHOUT corePropertiesSource
  const r = await p.tool.handler(req([step(selectorFrom(doc(), TARGET))]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.warnings, undefined);
});

test('RETRY: the SAME task again is SATISFIED / noOp with ZERO new writes (idempotent, restart-safe)', async () => {
  const p = product();
  const task = req([step(selectorFrom(doc(), TARGET))]);
  const first = await p.tool.handler(task);
  assert.equal(first.ok, true, JSON.stringify(first));
  const savesAfterFirst = p.writes();
  const retry = await p.tool.handler(task);
  assert.equal(retry.ok, true, JSON.stringify(retry));
  assert.equal(retry.noOp, true);
  assert.deepEqual(retry.operations.map(o => o.status), ['SATISFIED']);
  assert.equal(p.writes(), savesAfterFirst, 'no write on the retry');
});

test('AMBIGUOUS TARGET fails closed: two paragraphs with the same text -> the task is refused, ZERO writes, the document is unchanged (the shared selector resolver, not a per-intent behavior)', async () => {
  const p = product();
  const before = JSON.stringify(p.store.durable);
  const r = await p.tool.handler(req([step({ text: TWIN })]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(JSON.stringify(p.store.durable), before);
  assert.equal(p.writes(), 0);
  assert.equal((r.operations || []).some(o => o.status === 'APPLIED'), false);
});

test('MISSING TARGET fails closed: a text that is nowhere in the document -> refused, ZERO writes', async () => {
  const p = product();
  const before = JSON.stringify(p.store.durable);
  const r = await p.tool.handler(req([step({ text: 'GH229 NOT IN THE DOCUMENT' })]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(JSON.stringify(p.store.durable), before);
  assert.equal(p.writes(), 0);
});

test('PRECONDITION mismatch fails closed: the resolved target text differs from selector.precondition.text -> refused, ZERO writes', async () => {
  const p = product();
  const r = await p.tool.handler(req([step({ ...selectorFrom(doc(), TARGET), precondition: { text: 'something else' } })]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(p.writes(), 0);
  const target = p.store.durable.find(x => x.text === TARGET);
  assert.deepEqual(target.props, RICH, 'the precondition-mismatched paragraph keeps its original formatting');
});

test('PRE-DISPATCH refusals never open a session: a refused task opens zero drivers', async () => {
  const p = product();
  const notReleased = [...D.docxRoutedIntents()].find(i => !W.DOCX_WRITE_ALLOWLIST.includes(i));
  if (notReleased === undefined) return; // every routed DOCX intent is released in the final union (GH #267 B joined); the release trimming makes this check live again
  const r = await p.tool.handler(req([{ intent: notReleased, selector: { text: TARGET } }]));
  assert.equal(r.code, 'REFUSED_NOT_ALLOWLISTED');
  assert.equal(r.dispatched, false);
  assert.equal(p.opens(), 0);
});

test('SINGLE-PROPERTY write: changing only one of the seven leaves the other six exactly as they were', async () => {
  const p = product();
  const r = await p.tool.handler(req([step(selectorFrom(doc(), TARGET), { fontSize: 36 })]));
  assert.equal(r.ok, true, JSON.stringify(r));
  const target = p.store.durable.find(x => x.text === TARGET);
  assert.equal(target.format.fontSize, 36);
  for (const k of ['bold', 'italic', 'underline', 'strike', 'fontFamily', 'language']) assert.deepEqual(target.format[k], RICH[k], `${k} untouched by a fontSize-only write`);
});

// ---- GH #229 second slice: matchText (substring/range targeting), end to end on the fake transport ---------------------

test('RANGE APPLIED + PRESERVATION: a unique substring inside a unique parent gets the new formatting; the rest of the SAME paragraph and every other paragraph are untouched', async () => {
  const p = product();
  const r = await p.tool.handler(req([rangeStep(selectorFrom(doc(), RANGE_HOST), 'NEEDLE')]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.operations.map(o => o.status), ['APPLIED']);
  assert.equal(p.writes() >= 1, true);
  const after = p.store.durable;
  const target = after.find(x => x.text === RANGE_HOST);
  assert.ok(Array.isArray(target.runs), 'the range write produces an explicit run split');
  const needle = target.runs.find(x => x.text === 'NEEDLE');
  assert.ok(needle, 'the matched substring is its own run');
  const needlePts = pointsOf(needle.props);
  for (const [k, v] of Object.entries(WANTED)) assert.deepEqual(needlePts[k], v, `format.${k} applied inside the range`);
  const idx = RANGE_HOST.indexOf('NEEDLE');
  const prefix = target.runs.find(x => x.text === RANGE_HOST.slice(0, idx));
  const suffix = target.runs.find(x => x.text === RANGE_HOST.slice(idx + 'NEEDLE'.length));
  assert.ok(prefix && suffix, 'the untouched prefix/suffix survive as their own runs');
  assert.deepEqual(prefix.props, RICH, 'prefix (outside the range) keeps its original formatting');
  assert.deepEqual(suffix.props, RICH, 'suffix (outside the range) keeps its original formatting');
  for (const text of [TARGET, OTHER]) { const other = after.find(x => x.text === text); for (const [k, v] of Object.entries(RICH)) assert.deepEqual(other.props[k], v, `untouched paragraph ${text}'s ${k} preserved`); }
  assert.equal(after.length, doc().length, 'no paragraph added or removed');
});

test('RANGE on MIXED starting runs: a matchText spanning a run boundary with DIFFERENT starting formats still ends up uniform inside the range, and each side keeps its OWN original (different) formatting outside it', async () => {
  const p = product();
  const r = await p.tool.handler(req([rangeStep(selectorFrom(doc(), MIXED_HOST), 'NEEDLE')]));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.operations.map(o => o.status), ['APPLIED']);
  const target = p.store.durable.find(x => x.text === MIXED_HOST);
  const needle = target.runs.find(x => x.text === 'NEEDLE');
  assert.ok(needle, 'the matched substring (spanning the original run boundary) is its own, now-uniform run');
  const needlePts = pointsOf(needle.props);
  for (const [k, v] of Object.entries(WANTED)) assert.deepEqual(needlePts[k], v, `format.${k} applied uniformly across the former boundary`);
  const idx = MIXED_HOST.indexOf('NEEDLE');
  const before = target.runs.find(x => x.text === MIXED_HOST.slice(0, idx));
  const afterRun = target.runs.find(x => x.text === MIXED_HOST.slice(idx + 'NEEDLE'.length));
  assert.ok(before && afterRun, 'both sides of the range survive as their own runs');
  assert.deepEqual(before.props, MIXED_RUN_A, 'the side that started as run A keeps its OWN original formatting, not run B\'s');
  assert.deepEqual(afterRun.props, MIXED_RUN_B, 'the side that started as run B keeps its OWN original formatting, not run A\'s');
});

test('AMBIGUOUS SUBSTRING WITHIN THE PARAGRAPH fails closed: matchText occurring twice inside an otherwise-unique parent -> refused, ZERO writes, unchanged', async () => {
  const p = product();
  const before = JSON.stringify(p.store.durable);
  const r = await p.tool.handler(req([rangeStep(selectorFrom(doc(), DOUBLE_HOST), 'NEEDLE')]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(JSON.stringify(p.store.durable), before);
  assert.equal(p.writes(), 0);
  assert.equal((r.operations || []).some(o => o.status === 'APPLIED'), false);
});

// ec1ddc40 U2 (the card's own DECISION, point 2): the invariant's own CONDITION is now "text-match
// attach" (not "duplicate text" by itself) -- a duplicate raw text with a document-wide PROVABLE
// position attaches and writes correctly; a duplicate raw text WITHOUT a provable position still
// refuses exactly as before. Two tests, below, replace the single one that used to assert the
// condition was "duplicate text" unconditionally.

// ec1ddc40 U2 v2 (the card's own REVIEW of U2 v1, narrowing the write side in THIS round):
// U2 v1 made classify() stop refusing a duplicate-raw-text, position-provable target
// pre-dispatch -- but the WRITE CHAIN past classify() (rangeTerminal()/parentAddressable(),
// formatting.cjs's verifyPrimitive()'s own bare-text AFTER-state re-resolution) is STILL purely
// text-based and knows nothing about attachMode -- so the operation either landed on an UNPROVEN
// occurrence (track mode) or came back DISPATCHED_OUTCOME_UNKNOWN after already mutating
// (measured in U2 v1's own first test here) -- WORSE than the old, clean, zero-dispatch refusal.
// v2 adds a DEDICATED, named classify()-level gate (formattableTextOccurrences(), formatting.cjs)
// that fires WHENEVER the resolved target's own text is not document-wide unique among
// FORMATTABLE_KINDS blocks -- INDEPENDENTLY of attachMode, for BOTH whole-paragraph and range --
// restoring the exact pre-U2 OBSERVABLE guarantee (0 dispatch, store untouched) with a MORE
// ACCURATE reason than the old 'format-state-unreadable' (which no longer applies here, since
// .format IS now populated by position -- this is a NEW refusal reason for a NEW situation, not
// a reused old one). Binding the write chain itself to position (U3, later, separate) is what
// will eventually let this specific case actually write.
test("(ii) DUPLICATE RAW TEXT, POSITION-MODE PROVEN (document-wide, no list/empty-paragraph break) -- v2: STILL 0 dispatch, store untouched (the SAME observable guarantee as the true pre-U2 baseline), but via a NEW, dedicated, named classify()-level gate -- 'format-target-text-not-unique-write-unverifiable' -- rather than the old 'format-state-unreadable' (which no longer applies: .format IS now populated, by position)", async () => {
  const sel = selectorFrom(doc(), RANGE_TWIN); // anchored to ONE specific occurrence (its own before/after context) --
  // resolveStableTarget (resolver.cjs) DOES pick exactly this one via the anchor; the NEW gate
  // below fires regardless of the anchor, because it checks document-wide text uniqueness, not
  // selector resolution.
  const q = product();
  const inv = normalizeInventory({ html: htmlOf(doc()), paragraphs: doc() });
  assert.equal(inv.attachMode, 'positional', 'this fixture has no list/empty-paragraph break, so position-mode must be proven document-wide -- the READ side (inventory.cjs) still resolves it, only the WRITE side is newly gated');
  assert.equal(inv.attachModeReason, null);
  const before = JSON.stringify(q.store.durable);
  const r = await q.tool.handler(req([step(sel)]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.operations[0].status, 'FAILED', 'classify() refuses PRE-DISPATCH again -- the SAME stage as the true baseline, zero dispatch attempt');
  assert.match(r.reason || '', /format-target-text-not-unique-write-unverifiable/, 'the NEW, dedicated reason -- NOT the old format-state-unreadable (which no longer applies: .format is populated), and NOT the uncertain VERIFY_CANNOT_PROVE_TERMINAL_STATE U2 v1 measured');
  assert.equal(JSON.stringify(q.store.durable), before, 'ZERO writes -- the exact pre-U2 observable guarantee, restored');
});

// ec1ddc40 U2 v2 BOUNDARY (updated from v1): a RANGE (matchText) format_text on the SAME
// anchor-resolved occurrence ALSO still refuses -- but as of v2, NOT via rangeTerminal()/
// parentAddressable() (formatting.cjs, :260-373, this test file's own header comment): the NEW,
// dedicated classify()-level gate above runs FIRST (before the `isRange(op)` branch), for BOTH
// whole-paragraph and range alike, so it refuses this case before parentAddressable is ever
// reached. parentAddressable() remains a SEPARATE, untouched, document-wide text-uniqueness
// check in its own right -- it is simply no longer the FIRST (or, for THIS fixture, the reachable)
// reason a range op on a duplicate-text target refuses.
test("(ii-b) BOUNDARY: the SAME anchor-resolved occurrence's RANGE (matchText) format_text also refuses, via the SAME v2 gate as the whole-paragraph case (not parentAddressable, which is never reached here)", async () => {
  const sel = selectorFrom(doc(), RANGE_TWIN);
  const p = product();
  const before = JSON.stringify(p.store.durable);
  const r = await p.tool.handler(req([rangeStep(sel, 'NEEDLE')]));
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.match(r.reason || '', /format-target-text-not-unique-write-unverifiable/);
  assert.equal(JSON.stringify(p.store.durable), before);
  assert.equal(p.writes(), 0);
});

test("(i) DUPLICATE RAW TEXT, POSITION-MODE NOT PROVABLE (an empty-text list item breaks the document-wide length match) -- UNCHANGED fail-closed 'format-state-unreadable', for BOTH whole-paragraph and range format_text, EVEN WHEN THE SELECTOR ITSELF RESOLVES VIA AN ANCHOR: this is the ORIGINAL invariant, now scoped to attachMode:'text-match' rather than to 'duplicate text' unconditionally", async () => {
  const U2I_TARGET = 'GH229B U2i unique target';
  const U2I_DUP = 'GH229B U2i range twin NEEDLE host';
  // the lone empty-text list item is a GENUINE top-level paragraph in this fixture's own raw
  // array (the fake driver maps every entry 1:1, never skipping an empty one the way the real
  // engine's own top-level walk does, docx-driver.cjs:610-613) -- but positionalUnits() (product
  // code) excludes it, the SAME way it would exclude a real engine's own skipped empty paragraph.
  // That one-entry asymmetry alone is enough to break the document-wide length match.
  const docI = () => [
    { text: U2I_TARGET, props: RICH },
    { text: U2I_DUP, props: RICH },
    { text: U2I_DUP, props: RICH },
    { text: '', list: { type: 'bullet', numId: 990, level: 0 } },
    { text: 'GH229B U2i closing filler', props: RICH },
  ];
  const inv = normalizeInventory({ html: htmlOf(docI()), paragraphs: docI() });
  assert.equal(inv.attachMode, 'text-match', 'the empty list item makes positionalUnits().length !== paragraphs.length');
  assert.equal(inv.attachModeReason, 'length-mismatch');

  const store = createStore(docI());
  const createDriver = () => createFakeDocxDriver(store, { saveObserver: true });
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });

  const sel = selectorFrom(docI(), U2I_DUP); // anchored to ONE specific occurrence -- the resolver
  // DOES pick it via the anchor; the refusal below is still NOT a selector-resolution ambiguity.
  const wholeParagraphResult = await tool.handler({ fileId: FILE, task: { steps: [step(sel)] } });
  assert.equal(wholeParagraphResult.ok, false, JSON.stringify(wholeParagraphResult));
  assert.match(wholeParagraphResult.reason || '', /format-state-unreadable/, 'same reason as the range case below -- this is NOT range-specific');
  const before = JSON.stringify(store.durable);
  const r = await tool.handler({ fileId: FILE, task: { steps: [rangeStep(sel, 'NEEDLE')] } });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.match(r.reason || '', /format-state-unreadable/);
  assert.equal(JSON.stringify(store.durable), before);
  assert.equal(store.saves, 0);
  assert.equal((r.operations || []).some(o => o.status === 'APPLIED'), false);
});

test('RANGE RETRY: the SAME range task again is SATISFIED / noOp with ZERO new writes', async () => {
  const p = product();
  const task = req([rangeStep(selectorFrom(doc(), RANGE_HOST), 'NEEDLE')]);
  const first = await p.tool.handler(task);
  assert.equal(first.ok, true, JSON.stringify(first));
  const savesAfterFirst = p.writes();
  const retry = await p.tool.handler(task);
  assert.equal(retry.ok, true, JSON.stringify(retry));
  assert.equal(retry.noOp, true);
  assert.deepEqual(retry.operations.map(o => o.status), ['SATISFIED']);
  assert.equal(p.writes(), savesAfterFirst, 'no write on the retry');
});
