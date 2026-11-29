'use strict';

/**
 * GH #417 U4 (offline): the SPAN branch of format_table_cell_text is RELEASED on a RUN-level cell read. Three things are covered:
 *   1. the driver's per-run read (docx-driver.cjs paragraphRuns -> runsJson -> inflateParaRunsJson), run through PROPERTY_QUERY in a vm -- the same discipline as
 *      docx-driver-cell-format-read-vm.test.cjs -- including the TRANSPORT rule (a JSON string, no object array in the raw result) and every NAMED unobservable shape;
 *   2. the inventory projection carries `runs` (raw text) next to the normalised paragraph text;
 *   3. the family's span proof (spanState / classify / verifyPrimitive / wholeTaskChecks): the span characters hold every requested property, EVERY character outside the span keeps its
 *      whole run format, the span's NOT requested properties are unchanged -- with a RED for each leg (a no-op, a whole-paragraph write, a partial span, a changed other property, text drift,
 *      every unobservable shape).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { PROPERTY_QUERY, inflateParaRunsJson } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const tct = require('../../src/adapters/docx/families/table-cell-text-format.cjs');

// ---- 1. the driver read ------------------------------------------------------------------------------------

const textPr = f => ({ GetBold: () => f.bold, GetItalic: () => f.italic, GetUnderline: () => f.underline, GetStrikeout: () => f.strike, GetFontFamily: () => f.fontFamily, GetFontSize: () => f.fontSizeHalf });
const runObj = (text, f) => ({ GetClassType: () => 'run', GetText: () => text, GetRange: () => ({ GetTextPr: () => textPr(f) }) });
function fakeApi(children) {
  const para = {
    GetClassType: () => 'paragraph', GetElementsCount: () => children.length, GetElement: i => children[i],
    GetText: () => children.map(c => (c.GetClassType() === 'run' ? c.GetText() : '')).join(''), GetRange: () => ({ GetTextPr: () => textPr({ bold: undefined, fontSizeHalf: 22 }) }), GetStyle: () => null, GetParaPr: () => null,
  };
  const content = { GetElementsCount: () => 1, GetElement: () => para, GetText: () => para.GetText() };
  const cell = { GetContent: () => content };
  const table = { GetClassType: () => 'table', GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => 1, GetCell: () => cell }), Table: {}, ToJSON: () => JSON.stringify({ tblPr: { tblBorders: {}, tblCellMar: {} } }) };
  const doc = { GetElementsCount: () => 1, GetElement: () => table, GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null, GetAllTables: () => [table], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [] };
  return { GetDocument: () => doc };
}
const runRaw = Api => new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()(Api);
const runQuery = Api => { const r = runRaw(Api); if (r && r.document) inflateParaRunsJson(r.document); return r; };
const paraOf = r => r.document.tables[0].rows[0][0].paraFormats[0];
const F = (o = {}) => ({ bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSizeHalf: 22, ...o });

test('driver: the child runs of a cell paragraph are read per run -- text + bold / italic / underline / strike / fontFamily / fontSize (half-points -> points); the editor\'s empty run is skipped', () => {
  const api = fakeApi([runObj('', F()), runObj('a ', F()), runObj('word', F({ bold: true, fontFamily: 'Courier New', fontSizeHalf: 28 })), runObj(' here', F())]);
  const runs = paraOf(runQuery(api)).runs;
  assert.deepEqual(runs.map(r => r.text), ['a ', 'word', ' here']);
  assert.deepEqual(runs[1].format, { bold: true, italic: false, underline: false, strike: false, fontFamily: 'Courier New', fontSize: 14 });
  assert.deepEqual(runs[0].format, { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 11 });
});
test('driver TRANSPORT: the RAW page result carries the runs ONLY as a JSON string (runsJson) -- no object array inside paraFormats (the GH #317 / gnpq2 wipe class); the inflated paragraph has `runs` and no runsJson', () => {
  const raw = runRaw(fakeApi([runObj('x', F())]));
  const pf = raw.document.tables[0].rows[0][0].paraFormats[0];
  assert.equal(typeof pf.runsJson, 'string'); assert.equal(pf.runs, undefined);
  assert.equal(Array.isArray(JSON.parse(pf.runsJson)), true);
  const inflated = paraOf(runQuery(fakeApi([runObj('x', F())])));
  assert.equal('runsJson' in inflated, false); assert.equal(Array.isArray(inflated.runs), true);
});
test('driver NAMED unobservable: a non-run child -> UNOBSERVABLE:non-run-child:<class>; more than 60 children -> too-many-children; a throwing read -> run-read:<message> -- never a partial list', () => {
  const link = { GetClassType: () => 'hyperlink', GetText: () => 'l' };
  assert.equal(paraOf(runQuery(fakeApi([runObj('a', F()), link]))).runs, 'UNOBSERVABLE:non-run-child:hyperlink');
  assert.equal(paraOf(runQuery(fakeApi(Array.from({ length: 61 }, () => runObj('a', F()))))).runs, 'UNOBSERVABLE:too-many-children:61');
  // a run whose FONT-SIZE getter throws: only paragraphRuns reads it (the paragraph-level read touches the paragraph range and the run's family), so the whole cell read survives
  const bad = runObj('b', F()); bad.GetRange = () => ({ GetTextPr: () => ({ ...textPr(F()), GetFontSize: () => { throw new Error('boom'); } }) });
  assert.match(paraOf(runQuery(fakeApi([runObj('a', F()), bad]))).runs, /^UNOBSERVABLE:run-read: boom/);
});
test('driver: a getter that returns undefined (a mixed / unset property) is OMITTED from the run format, never invented; an unparseable runsJson is NAMED', () => {
  const runs = paraOf(runQuery(fakeApi([runObj('a', { bold: undefined, italic: true, underline: undefined, strike: undefined, fontFamily: undefined, fontSizeHalf: undefined })]))).runs;
  assert.deepEqual(runs[0].format, { italic: true });
  const doc = { tables: [{ rows: [[{ paraFormats: [{ text: 'a', runsJson: '{oops' }, { text: 'b' }] }]] }] };
  inflateParaRunsJson(doc);
  assert.match(doc.tables[0].rows[0][0].paraFormats[0].runs, /^UNOBSERVABLE:runs-json: /); assert.equal('runsJson' in doc.tables[0].rows[0][0].paraFormats[0], false);
  assert.equal('runs' in doc.tables[0].rows[0][0].paraFormats[1], false);
});

// ---- 2. the inventory projection ---------------------------------------------------------------------------

const BARE = () => ({ borders: { top: null, bottom: null, left: null, right: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 11 };
const TARGET = 'CT span target';

/** a paragraph from [{ text, f? }] runs; `f` is merged over PLAIN; the paragraph-level format is PLAIN (a mixed paragraph reads no definite boolean) unless every run agrees */
const P = (...parts) => {
  const runs = parts.map(([text, f]) => ({ text, format: { ...PLAIN, ...(f || {}) } }));
  return { text: runs.map(r => r.text).join(''), format: { ...PLAIN }, runs };
};
const cellText = paras => paras.map(p => p.text).join(' ');
function obsOf(paras, { sibling = null } = {}) {
  const target = { text: sibling ? cellText([...paras, sibling]) : cellText(paras), paragraphs: paras.length + (sibling ? 1 : 0), simple: true, format: {}, paraFormats: sibling ? [...paras, sibling] : paras, cellFormat: BARE() };
  const other = { text: 'CT other', paragraphs: 1, simple: true, format: {}, paraFormats: [{ text: 'CT other', format: { ...PLAIN }, runs: [{ text: 'CT other', format: { ...PLAIN } }] }], cellFormat: BARE() };
  return { primary: normalizeInventory({ html: '<table><tr><td>CT other</td><td>x</td></tr></table>', document: { tables: [{ rows: [[other, target]], gridCalc: null, format: {} }], tableStyles: [] } }) };
}
const opOf = (contains, format = { bold: true }, anchor = null) => tct.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text: anchor || 'x' } }, format, contains }, 0).operation;
// the target cell's text is its paragraphs joined -- build the op against THAT text
const opFor = (paras, contains, format) => { const ob = obsOf(paras); return { ...opOf(contains, format, cellText(paras)), anchorText: cellText(paras) }; void ob; };
const B = { bold: true };

test('inventory: paraFormats[i].runs is carried with the RAW run text (the paragraph text stays normalised); a named UNOBSERVABLE string passes through; an absent list stays absent', () => {
  const p = obsOf([P(['a  b', B])]).primary.document.tables[0].rows[0][1].paraFormats[0];
  assert.equal(p.text, 'a b', 'the paragraph text is normalised (existing behaviour)');
  assert.equal(p.runs[0].text, 'a  b', 'the run text is raw');
  const str = obsOf([{ text: 'a', format: {}, runs: 'UNOBSERVABLE:non-run-child:hyperlink' }]).primary.document.tables[0].rows[0][1].paraFormats[0];
  assert.equal(str.runs, 'UNOBSERVABLE:non-run-child:hyperlink');
  const none = obsOf([{ text: 'a', format: {} }]).primary.document.tables[0].rows[0][1].paraFormats[0];
  assert.equal('runs' in none, false);
});

// ---- 3. the span proof -------------------------------------------------------------------------------------

test('spanState: the span is located in the RUN text -- start / middle / end / across two runs; holds only when EVERY span character reads every requested property', () => {
  const op = opFor([P(['a word here'])], 'word');
  const at = (paras, contains) => tct.spanState(paras.map(p => ({ ...p })), { ...op, contains });
  const mid = at([P(['a '], ['word', B], [' here'])], 'word'); assert.deepEqual([mid.ok, mid.start, mid.end, mid.holds], [true, 2, 6, true]);
  const start = at([P(['word', B], [' here'])], 'word'); assert.deepEqual([start.start, start.end, start.holds], [0, 4, true]);
  const end = at([P(['a '], ['word', B])], 'word'); assert.deepEqual([end.start, end.end, end.holds], [2, 6, true]);
  const across = at([P(['a wo', B], ['rd', B], [' here'])], 'word'); assert.equal(across.holds, true, 'a span over two runs: both hold it');
  const half = at([P(['a wo', B], ['rd'], [' here'])], 'word'); assert.equal(half.holds, false, 'one of the two runs does not hold it');
});
test('classify SPAN: runs not holding -> APPLY; every span run holding -> SATISFIED; the span absent / twice -> FAIL_CLOSED named (as before)', () => {
  const op = opFor([P(['a word here'])], 'word');
  const cl = paras => tct.classify(obsOf(paras).primary, { ...op, anchorText: cellText(paras) });
  assert.equal(cl([P(['a word here'])]).state, 'APPLY');
  assert.equal(cl([P(['a '], ['word', B], [' here'])]).state, 'SATISFIED');
  assert.equal(cl([P(['nothing'])]).evidence.reason, 'table-cell-text-not-found');
  assert.equal(cl([P(['word word'])]).evidence.reason, 'table-cell-text-ambiguous');
});
test('classify RED unobservable: no run list / a named UNOBSERVABLE string / run text that does not spell the paragraph / an over-long paragraph -> FAIL_CLOSED span-runs-unobservable-<why>, BEFORE any write', () => {
  const op = opFor([P(['a word here'])], 'word');
  const reason = paras => tct.classify(obsOf(paras).primary, { ...op, anchorText: cellText(paras) }).evidence.reason;
  assert.equal(reason([{ text: 'a word here', format: { ...PLAIN } }]), 'span-runs-unobservable-no-run-list');
  assert.equal(reason([{ text: 'a word here', format: {}, runs: 'UNOBSERVABLE:non-run-child:hyperlink' }]), 'span-runs-unobservable-non-run-child-hyperlink');
  assert.equal(reason([{ text: 'a word here', format: {}, runs: 'UNOBSERVABLE:too-many-children:61' }]), 'span-runs-unobservable-too-many-children-61');
  assert.equal(reason([{ text: 'a word here', format: {}, runs: [{ text: 'a wor', format: { ...PLAIN } }, { text: ' here', format: { ...PLAIN } }] }]), 'span-runs-unobservable-run-text-differs-from-paragraph-text');
  const long = 'x'.repeat(20001);
  assert.equal(reason([P([`${long} word`])]).startsWith('span-runs-unobservable-paragraph-too-long'), true);
});
test('verifyPrimitive SPAN ok: the span runs hold the format, everything outside is byte-identical, the span\'s other properties are unchanged; the evidence names the run proof', () => {
  const paras0 = [P(['a word here'])];
  const op = opFor(paras0, 'word');
  const v = tct.verifyPrimitive({ ...op, anchorText: cellText(paras0) }, obsOf(paras0), obsOf([P(['a '], ['word', B], [' here'])]));
  assert.equal(v.ok, true); assert.deepEqual([v.evidence.spanHolds, v.evidence.spanHeldBefore, v.evidence.outsideUnchanged, v.evidence.spanOtherPropertiesUnchanged], [true, false, true, true]);
  assert.deepEqual(v.evidence.hostRunsAfter.map(r => r.text), ['a ', 'word', ' here']);
});
test('verifyPrimitive SPAN RED (one per leg): a no-op | the WHOLE paragraph written instead of the span | a PARTIAL span | another property of the span changed | text drift | the span vanished', () => {
  const paras0 = [P(['a word here'])];
  const op = { ...opFor(paras0, 'word'), anchorText: cellText(paras0) };
  const before = obsOf(paras0);
  const v = after => tct.verifyPrimitive(op, before, obsOf(after));
  assert.equal(v([P(['a word here'])]).ok, false, 'no-op: the span does not hold the format');
  assert.equal(v([P(['a word here', B])]).ok, false, 'the whole paragraph bold: the span holds it but the OUTSIDE changed');
  assert.equal(v([P(['a wo', B], ['rd here'])]).ok, false, 'partial span');
  assert.equal(v([P(['a '], ['word', { bold: true, italic: true }], [' here'])]).ok, false, 'the span\'s italic (not requested) changed');
  assert.equal(v([P(['a '], ['word', B], [' here', { underline: true }])]).ok, false, 'the outside tail changed an unrelated property');
  assert.equal(v([P(['a '], ['WORD', B], [' here'])]).ok, false, 'text drift');
  assert.equal(v([P(['a  here'])]).ok, false, 'the span vanished');
  const held = obsOf([P(['a '], ['word', B], [' here'])]);
  assert.equal(tct.verifyPrimitive(op, held, held).ok, false, 'the span already held the format BEFORE: the write changed nothing, a verify must not credit it (classify answers SATISFIED instead)');
});
test('verifyPrimitive SPAN RED unobservable: an after-read without runs / with a named unobservable string FAILS (never passes on an unproven span); a before-read likewise', () => {
  const paras0 = [P(['a word here'])];
  const op = { ...opFor(paras0, 'word'), anchorText: cellText(paras0) };
  const good = obsOf([P(['a '], ['word', B], [' here'])]);
  const noRuns = obsOf([{ text: 'a word here', format: { ...PLAIN } }]);
  const named = obsOf([{ text: 'a word here', format: {}, runs: 'UNOBSERVABLE:run-read: boom' }]);
  const r1 = tct.verifyPrimitive(op, obsOf(paras0), noRuns); assert.equal(r1.ok, false); assert.match(r1.evidence.reason, /^after-span-runs-unobservable-no-run-list/);
  const r2 = tct.verifyPrimitive(op, obsOf(paras0), named); assert.equal(r2.ok, false); assert.match(r2.evidence.reason, /^after-span-runs-unobservable-run-read-boom/);
  const r3 = tct.verifyPrimitive(op, noRuns, good); assert.equal(r3.ok, false); assert.match(r3.evidence.reason, /^before-span-runs-unobservable/);
});
test('a requested property subset: fontSize only -- the span holds it, the outside and the span\'s bold are unchanged -> ok; the span\'s bold flipping -> not ok', () => {
  const FS = { fontSize: 14 };
  const paras0 = [P(['a '], ['word', B], [' here'])];
  const op = { ...opFor(paras0, 'word', FS), anchorText: cellText(paras0) };
  const ok = tct.verifyPrimitive(op, obsOf(paras0), obsOf([P(['a '], ['word', { bold: true, fontSize: 14 }], [' here'])]));
  assert.equal(ok.ok, true);
  const flipped = tct.verifyPrimitive(op, obsOf(paras0), obsOf([P(['a '], ['word', { bold: false, fontSize: 14 }], [' here'])]));
  assert.equal(flipped.ok, false, 'bold was not requested but flipped inside the span');
});
test('wholeTaskChecks SPAN (run level): the final cell\'s span runs hold the format -> ok; the unformatted span -> not ok; a missing runs list -> not ok (named by the read)', () => {
  const paras0 = [P(['a word here'])];
  const op = { ...opFor(paras0, 'word'), anchorText: cellText(paras0) };
  assert.equal(tct.wholeTaskChecks(op, obsOf([P(['a '], ['word', B], [' here'])]))[0].ok, true);
  assert.equal(tct.wholeTaskChecks(op, obsOf(paras0))[0].ok, false);
  assert.equal(tct.wholeTaskChecks(op, obsOf([{ text: 'a word here', format: {} }]))[0].ok, false);
});
test('verifyPreservation SPAN: the sibling paragraph of the host keeps its format -- the host paragraph\'s own mixed read is not compared; a changed sibling -> not ok', () => {
  const host0 = P(['a word']); const sib = { text: 'sibling', format: { ...PLAIN }, runs: [{ text: 'sibling', format: { ...PLAIN } }] };
  const op = { ...opFor([host0, sib], 'word'), anchorText: cellText([host0, sib]) };
  const before = obsOf([host0], { sibling: sib });
  const hostAfter = P(['a '], ['word', B]);
  assert.equal(tct.verifyPreservation(op, before, obsOf([hostAfter], { sibling: sib })).ok, true);
  const sibBold = { ...sib, format: { ...PLAIN, bold: true }, runs: [{ text: 'sibling', format: { ...PLAIN, bold: true } }] };
  assert.equal(tct.verifyPreservation(op, before, obsOf([hostAfter], { sibling: sibBold })).ok, false);
});

// ---- 4. rounds 2-5: the span is WRITTEN through a calibrated paragraph.GetRange; the named no-write reasons; the exception name -----------------------------------------------

const SETTER_NAMES = ['SetBold', 'SetItalic', 'SetUnderline', 'SetStrikeout', 'SetFontFamily', 'SetFontSize'];
/**
 * An editor that models what the LIVE own-copy matrix measured (GH #417 U4 round 4): ONE table / ONE cell / ONE paragraph `text`. A range from paragraph.Search carries only its FIRST setter (the others
 * are ignored, silently); a range from paragraph.GetRange(s, e) carries EVERY setter, and the engine's GetRange is 1-based with an exclusive end (range text = text.slice(s - 1, e - 1), `rangeShift` mis-
 * calibrates it on purpose); paragraph.GetRange() without arguments is the whole paragraph.
 */
function fakeEditor(text, { missing = [], noSearch = false, cellCount = 1, tableCount = 1, rangeShift = 0, rangeSuffix = '', searchCount = null, throwOn = null } = {}) {
  const log = [];
  const mkRange = (at, len, kind) => {
    const r = { GetText: () => text.slice(at, at + len) + (kind === 'range' ? rangeSuffix : '') };
    // round 9 (LIVE, round 8): ONE range.SetTextPr(tp) carries EVERY property; ApiTextPr.SetFontSize is in HALF-POINTS (the test just records the raw value it was handed)
    if (!missing.includes('SetTextPr')) r.SetTextPr = tp => { if (throwOn === 'SetTextPr') throw new Error('boom '.repeat(60)); log.push([at, 'SetTextPr', tp.calls.slice(), kind]); };
    return r;
  };
  const createTextPr = () => { const tp = { calls: [] }; for (const m of SETTER_NAMES) if (!missing.includes(m)) tp[m] = v => { if (throwOn === m) throw new Error('boom '.repeat(60)); tp.calls.push([m, v]); }; return tp; };
  const para = { GetClassType: () => 'paragraph', GetText: () => text, GetRange: (s, e) => (s === undefined ? mkRange(0, text.length, 'range') : mkRange(s - 1 + rangeShift, e - s, 'range')) };
  if (!noSearch) para.Search = needle => { const out = []; let k = 0; while ((k = text.indexOf(needle, k)) !== -1) { out.push(mkRange(k, needle.length, 'search')); k += needle.length; } return searchCount === null ? out : Array.from({ length: searchCount }, () => out[0] || mkRange(0, needle.length, 'search')); };
  const cell = () => ({ GetContent: () => ({ GetElementsCount: () => 1, GetElement: () => para, GetText: () => text }) });
  const cells = Array.from({ length: cellCount }, cell);
  const tables = Array.from({ length: tableCount }, () => ({ GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => cells.length, GetCell: i => cells[i] }) }));
  return { Api: { GetDocument: () => ({ GetAllTables: () => tables }), ...(missing.includes('CreateTextPr') ? {} : { CreateTextPr: createTextPr }) }, log };
}
const bodyFor = (text, contains, format = { fontSize: 16, strike: true }, over = {}) => {
  const op = tct.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text } }, format, contains }, 0).operation;
  return tct.lower(op, { tableAnchor: over.tableAnchor === undefined ? null : over.tableAnchor, anchorText: op.anchorText, contains: op.contains, occurrences: op.contains === null ? null : (over.occurrences === undefined ? 1 : over.occurrences), format: op.format }).body;
};
const runBody = (body, ed) => vm.runInNewContext(`(function(){${body}})()`, ed);
const TEXT = 'a plain head and ENDWORD';

const reasonOf = ret => (ret && typeof ret === 'object' ? ret.reason : ret);
test('round 5/8 GREEN (the LIVE failure): the span at the END with the order fontSize THEN strike -- BOTH setters land, on a GetRange range at the span\'s text index, WHATEVER the engine\'s offset is (round 8: located at run time)', () => {
  for (const rangeShift of [-1, 0, 1, 2]) {
    const ed = fakeEditor(TEXT, { rangeShift });
    assert.equal(runBody(bodyFor(TEXT, 'ENDWORD'), ed), undefined, `engine offset ${rangeShift}`);
    assert.equal(ed.log.length, 1, `ONE SetTextPr, engine offset ${rangeShift}`); assert.equal(ed.log[0][1], 'SetTextPr');
    assert.deepEqual(ed.log[0][2], [['SetFontSize', 32], ['SetStrikeout', true]], 'both properties ride in the one ApiTextPr; fontSize in HALF-POINTS (16 pt -> 32)');
    assert.equal(ed.log.every(x => x[3] === 'range' && x[0] === TEXT.indexOf('ENDWORD')), true, 'written through GetRange, at the text index of the span');
  }
});
test('round 5/8 GREEN: the span in the MIDDLE with all six setters -- every one lands; a span at the START too (index 0, the candidate offset -1 is skipped, not asked)', () => {
  const t = 'before MIDWORD after';
  const ed = fakeEditor(t); runBody(bodyFor(t, 'MIDWORD', { bold: true, italic: true, underline: true, strike: true, fontFamily: 'Courier New', fontSize: 14 }), ed);
  assert.equal(ed.log.length, 1); assert.deepEqual(ed.log[0][2], [['SetBold', true], ['SetItalic', true], ['SetUnderline', true], ['SetStrikeout', true], ['SetFontFamily', 'Courier New'], ['SetFontSize', 28]]);
  for (const rangeShift of [0, 1]) { const t0 = 'STARTWORD tail'; const e0 = fakeEditor(t0, { rangeShift }); runBody(bodyFor(t0, 'STARTWORD', { bold: true, strike: true }), e0); assert.deepEqual(e0.log.map(x => [x[0], x[1], x[2].map(c => c[0])]), [[0, 'SetTextPr', ['SetBold', 'SetStrikeout']]], `offset ${rangeShift}`); }
});
test('round 8 RED (the exact-text gate is UNCHANGED): an engine offset outside the (round 11) start window -1..R+2, a range padded with a terminator / space / letter -> { reason: span-range-not-located, detail } and NOTHING written; the detail names the text index and every candidate\'s measured text', () => {
  for (const over of [{ rangeShift: 9 }, { rangeShift: -5 }, { rangeSuffix: '\r\n' }, { rangeSuffix: ' ' }, { rangeSuffix: 'X' }]) {
    const ed = fakeEditor(TEXT, over);
    const ret = runBody(bodyFor(TEXT, 'ENDWORD'), ed);
    assert.equal(ret.reason, 'span-range-not-located', JSON.stringify(over)); assert.equal(ed.log.length, 0, `nothing written for ${JSON.stringify(over)}`);
    assert.match(ret.detail, /^at=\d+ R=\d+ cands=\d+ tried=-1:/, 'the measured candidates ride in the detail (round 10: per start offset, every end offset)'); assert.ok(tct.NO_WRITE_REASONS.includes(ret.reason));
  }
});
test('round 8 RED: TWO candidate offsets that both read exactly the span (an overlapping pattern) -> span-range-ambiguous, nothing written -- the body never picks one', () => {
  const t = 'banana'; const ed = fakeEditor(t, { rangeShift: 1 });
  const ret = runBody(bodyFor(t, 'ana'), ed);
  assert.equal(ret.reason, 'span-range-ambiguous'); assert.match(ret.detail, /^at=1 exact=0\/0,2\/0.* union="anana"/); assert.equal(ed.log.length, 0);
});
test('round 5/8 RED: the occurrence count must be EXACTLY the planned one in BOTH the Search count and the paragraph text -- a drifted count writes NOTHING (span-range-count-mismatch)', () => {
  const two = 'ENDWORD and ENDWORD'; const e1 = fakeEditor(two);
  assert.equal(runBody(bodyFor(two, 'ENDWORD'), e1), 'span-range-count-mismatch'); assert.equal(e1.log.length, 0);
  const e2 = fakeEditor(TEXT, { searchCount: 2 });
  assert.equal(runBody(bodyFor(TEXT, 'ENDWORD'), e2), 'span-range-count-mismatch', 'Search disagrees with the text'); assert.equal(e2.log.length, 0);
});
test('named no-write reasons: every guard before the first write returns its NAME (a string, or { reason, detail }), nothing is written, and every name is in the family\'s NO_WRITE_REASONS', () => {
  const cases = [
    ['cell-not-single', fakeEditor(TEXT, { cellCount: 2 }), bodyFor(TEXT, 'ENDWORD')],
    ['table-anchor-not-single', fakeEditor(TEXT), bodyFor(TEXT, 'ENDWORD', undefined, { tableAnchor: 'no such anchor' })],
    ['span-search-unavailable', fakeEditor(TEXT, { noSearch: true }), bodyFor(TEXT, 'ENDWORD')],
    ['setter-missing', fakeEditor(TEXT, { missing: ['SetStrikeout'] }), bodyFor(TEXT, 'ENDWORD')],
    ['setter-missing', fakeEditor(TEXT, { missing: ['SetTextPr'] }), bodyFor(TEXT, 'ENDWORD')],
    ['setter-missing', fakeEditor(TEXT, { missing: ['CreateTextPr'] }), bodyFor(TEXT, 'ENDWORD')],
    ['span-range-not-located', fakeEditor(TEXT, { rangeShift: 9 }), bodyFor(TEXT, 'ENDWORD')],
    ['span-range-count-mismatch', fakeEditor(TEXT, { searchCount: 3 }), bodyFor(TEXT, 'ENDWORD')],
  ];
  for (const [reason, ed, body] of cases) { const ret = runBody(body, ed); assert.equal(reasonOf(ret), reason); assert.equal(ed.log.length, 0, reason); assert.ok(tct.NO_WRITE_REASONS.includes(reasonOf(ret)), reason); }
  assert.deepEqual([...tct.NO_WRITE_REASONS].sort(), ['cell-not-single', 'no-paragraph', 'range-missing', 'setter-missing', 'span-range-ambiguous', 'span-range-count-mismatch', 'span-range-not-located', 'span-range-search-too-wide', 'span-search-unavailable', 'table-anchor-not-single']);
  const wholeEd = fakeEditor(TEXT, { cellCount: 2 });
  assert.equal(runBody(bodyFor(TEXT, undefined, { bold: true }), wholeEd), 'cell-not-single');
});
test('WHOLE branch unchanged: every setter on the paragraph\'s own range (GetRange() without arguments)', () => {
  const ed = fakeEditor(TEXT); assert.equal(runBody(bodyFor(TEXT, undefined, { bold: true, fontSize: 14 }), ed), undefined);
  assert.deepEqual(ed.log.map(x => [x[0], x[1], x[3]]), [[0, 'SetTextPr', 'range']]); assert.deepEqual(ed.log[0][2], [['SetBold', true], ['SetFontSize', 28]], 'WHOLE goes through the same ONE-SetTextPr path, 14 pt -> 28 half-points');
});
test('plumbing: the adapter hands the family list to the executor (noWriteReasonsFor) and the driver lifts it (the dispatch map names tableCellTextFormat:tableCellTextFormat)', () => {
  const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
  const op = tct.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text: TEXT } }, format: { bold: true }, contains: 'ENDWORD' }, 0).operation;
  assert.deepEqual([...docxAdapter.noWriteReasonsFor(op)], [...tct.NO_WRITE_REASONS]);
  const src = require('node:fs').readFileSync(require.resolve('../../src/drivers/eurooffice/docx-driver.cjs'), 'utf8');
  assert.match(src, /\['tableCellTextFormat:tableCellTextFormat', TABLE_CELL_TEXT_FORMAT_NO_WRITE_REASONS\]/);
});
test('round 3: an exception inside the body is returned as `exception:<message>` (120 chars max), is NOT a no-write reason (a setter may already have run), and a clean write still returns nothing', () => {
  const ed = fakeEditor('before MIDWORD after', { throwOn: 'SetTextPr' });
  const ret = runBody(bodyFor('before MIDWORD after', 'MIDWORD', { strike: true, fontSize: 16 }), ed);
  assert.match(ret, /^exception:boom /); assert.ok(ret.length <= 'exception:'.length + 120);
  assert.equal(tct.NO_WRITE_REASONS.some(x => String(ret).startsWith(x)), false, 'an exception is not a certain no-write');
  // a throw out of SetTextPr itself may follow a partial write inside the engine -- exactly why the exception is not a no-write reason
  assert.equal(runBody(bodyFor('before MIDWORD after', 'MIDWORD', { strike: true }), fakeEditor('before MIDWORD after')), undefined);
});

// ---- 6. round 6: the REAL core predicate that turns a named no-write reason into the receipt's CERTAIN failure ------------------------------------------------------

const { classifyDispatchAttempt } = require('../../src/core/execution/uncertainty.cjs');
const { VERDICT } = require('../../src/core/verification/layers.cjs');
/** the verification envelope the executor hands classifyDispatchAttempt (orchestrate.cjs: `{ verdict, evidence: { ok, evidence: <the family's own verifyPrimitive evidence>, operationId } }`) */
const l1Of = v => ({ verdict: v.ok ? VERDICT.PASS : VERDICT.FAIL, evidence: { ok: v.ok, evidence: v.evidence, operationId: 's0' } });
const classify = (reason, v, extra = {}) => classifyDispatchAttempt({ generationBefore: 1, generationAfter: 2, dispatchResult: { ok: true, dispatched: true, reason, error: null }, verification: l1Of(v), noWriteReasons: tct.NO_WRITE_REASONS, ...extra });

test('round 6 (LIVE, round 5): a NAMED no-write reason reaches the receipt as a CERTAIN failure ONLY when the family\'s L1 evidence also says `unchanged` -- the family now sets it (SPAN: the run lists; WHOLE: the paragraph formats)', () => {
  const paras0 = [P(['a word here'])];
  const op = { ...opFor(paras0, 'word'), anchorText: cellText(paras0) };
  const same = tct.verifyPrimitive(op, obsOf(paras0), obsOf(paras0));
  assert.equal(same.ok, false); assert.equal(same.evidence.unchanged, true, 'a read that shows nothing moved says so');
  const c = classify('span-range-not-located', same);
  assert.equal(c.certainty, 'CERTAIN_NONE'); assert.equal(c.noWriteReason, 'span-range-not-located');
  // the WHOLE branch too
  const wholeOp = tct.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text: cellText(paras0) } }, format: { bold: true } }, 0).operation;
  const wSame = tct.verifyPrimitive(wholeOp, obsOf(paras0), obsOf(paras0));
  assert.equal(wSame.evidence.unchanged, true); assert.equal(classify('cell-not-single', wSame).noWriteReason, 'cell-not-single');
});
test('round 6 RED: without `unchanged` the named reason is NOT certain (the round-5 state: an anonymous VERIFY_CANNOT_PROVE_TERMINAL_STATE); a write that DID move the cell is not a no-write, whatever the reason says; an unlisted reason (exception:) never is', () => {
  const paras0 = [P(['a word here'])];
  const op = { ...opFor(paras0, 'word'), anchorText: cellText(paras0) };
  const same = tct.verifyPrimitive(op, obsOf(paras0), obsOf(paras0));
  const stripped = { ok: same.ok, evidence: { ...same.evidence, unchanged: undefined } };
  const noFlag = classify('span-range-not-located', stripped);
  assert.equal(noFlag.certainty, 'UNCERTAIN'); assert.equal(noFlag.uncertainty.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE'); assert.equal(noFlag.uncertainty.dispatchEvidence.reason, 'span-range-not-located', 'the reason is in the dispatch evidence even then -- but not in the receipt');
  const moved = tct.verifyPrimitive(op, obsOf(paras0), obsOf([P(['a '], ['word', { bold: true, italic: true }], [' here'])]));
  assert.equal(moved.evidence.unchanged, false); assert.equal(classify('span-range-not-located', moved).certainty, 'UNCERTAIN');
  assert.equal(classify('exception:boom', same).certainty, 'UNCERTAIN');
  assert.equal(classify('span-range-not-located', { ok: false, evidence: { reason: 'after-span-runs-unobservable-no-run-list' } }).certainty, 'UNCERTAIN', 'an L1 that could not even read -> never certain');
});

// ---- 7. round 8: the list is a PLAIN array of exact names; a measured value rides in { reason, detail } and the driver lifts it ------------------------------------------------

const { liftNoWriteReason } = require('../../src/drivers/eurooffice/docx-driver.cjs');
test('round 8: NO_WRITE_REASONS is a PLAIN frozen Array of exact names -- no subclass, no prefix matching (round 7\'s NoWriteReasonList is gone): includes() means what it means on every other array', () => {
  const L = tct.NO_WRITE_REASONS;
  assert.equal(Array.isArray(L), true); assert.equal(Object.isFrozen(L), true); assert.equal(Object.getPrototypeOf(L), Array.prototype, 'a plain Array, not a subclass');
  assert.equal(L.includes('span-range-not-located'), true);
  for (const no of ['span-range-not-located:"x"@3', 'exception:boom', 'span-range', ':x', '', 'nope', undefined, null, 42]) assert.equal(L.includes(no), false, String(no));
});
test('round 8 driver lift (liftNoWriteReason, the function dispatch() now uses): a string reason as before; { reason, detail } -> the reason is asked of the list and the detail (300 chars max) is carried beside it; an unlisted / non-object / reason-less result is not listed; a list-less family lifts nothing', () => {
  const L = tct.NO_WRITE_REASONS;
  assert.deepEqual(liftNoWriteReason(L, 'cell-not-single'), { reason: 'cell-not-single', detail: null, listed: true });
  assert.deepEqual(liftNoWriteReason(L, { reason: 'span-range-not-located', detail: 'at=7 tried=-1:"x"' }), { reason: 'span-range-not-located', detail: 'at=7 tried=-1:"x"', listed: true });
  assert.equal(liftNoWriteReason(L, { reason: 'span-range-not-located', detail: 'd'.repeat(500) }).detail.length, 300);
  assert.equal(liftNoWriteReason(L, 'exception:boom').listed, false);
  assert.equal(liftNoWriteReason(L, { reason: 'made-up', detail: 'x' }).listed, false);
  for (const odd of [undefined, null, 42, { detail: 'x' }, { reason: 7 }, ['cell-not-single']]) assert.deepEqual(liftNoWriteReason(L, odd), { reason: null, detail: null, listed: false }, JSON.stringify(odd));
  assert.deepEqual(liftNoWriteReason(null, 'cell-not-single'), { reason: null, detail: null, listed: false });
  assert.equal(liftNoWriteReason(L, { reason: 'span-range-not-located', detail: '' }).detail, null);
});
test('round 8 (the REAL predicate): the exact-named reason + `unchanged` is a CERTAIN no-write whose noWriteReason is the exact NAME; the measured detail stays in the dispatch result (`reasonDetail`) -- on the uncertain path it is in the receipt\'s dispatchEvidence, on the certain path the round 9 core line carries it into the register evidence (see the round 9 tests below)', () => {
  const paras0 = [P(['a word here'])];
  const op = { ...opFor(paras0, 'word'), anchorText: cellText(paras0) };
  const same = tct.verifyPrimitive(op, obsOf(paras0), obsOf(paras0));
  const dispatchResult = { ok: true, dispatched: true, reason: 'span-range-not-located', reasonDetail: 'at=2 tried=-1:" wor"|0:"word"', error: null };
  const c = classifyDispatchAttempt({ generationBefore: 1, generationAfter: 2, dispatchResult, verification: l1Of(same), noWriteReasons: tct.NO_WRITE_REASONS });
  assert.equal(c.certainty, 'CERTAIN_NONE'); assert.equal(c.noWriteReason, 'span-range-not-located');
  const moved = tct.verifyPrimitive(op, obsOf(paras0), obsOf([P(['a '], ['word', { bold: true, italic: true }], [' here'])]));
  const u = classifyDispatchAttempt({ generationBefore: 1, generationAfter: 2, dispatchResult, verification: l1Of(moved), noWriteReasons: tct.NO_WRITE_REASONS });
  assert.equal(u.certainty, 'UNCERTAIN'); assert.equal(u.uncertainty.dispatchEvidence.reasonDetail, dispatchResult.reasonDetail, 'on the uncertain path the detail reaches the receipt\'s dispatchEvidence');
});

// ---- 8. round 9: the measured detail reaches the receipt on the CERTAIN no-write path (core line approved by the dispatcher, additive) ------------------------------------------------

test('round 9 (core, additive): executor.cjs folds the dispatch\'s `reasonDetail` into the CERTAIN no-write register evidence -- ONLY inside the noWriteReason branch, ONLY when it is a non-empty string (source-level: the executor has no fake-adapter harness for this branch)', () => {
  const src = require('node:fs').readFileSync(require.resolve('../../src/core/execution/executor.cjs'), 'utf8');
  const at = src.indexOf("reason: c.noWriteReason, mutationCertainty: 'CERTAIN'");
  assert.ok(at > 0); const line = src.slice(src.lastIndexOf('\n', at), src.indexOf('\n', at));
  assert.match(line, /typeof a\.dispatchResult\.reasonDetail === 'string' && a\.dispatchResult\.reasonDetail !== ''/); assert.match(line, /\{ reasonDetail: a\.dispatchResult\.reasonDetail \}/);
  assert.equal((src.match(/reasonDetail/g) || []).length, 4, 'exactly the one fold line (two guard reads + key + value) -- no other family\'s evidence is touched');
});
test('round 9 (write-tools failureOf): a CERTAIN no-write entry that carries `reasonDetail` puts it in the receipt failure as `detail`; without it NO `detail` key appears; an empty / non-string one is ignored', () => {
  const { failureOf } = require('../../src/server/write-tools.cjs');
  const mk = ev => ({ status: 'FAILED', evidence: { ok: false, evidence: { unchanged: true }, operationId: 's0', reason: 'span-range-not-located', mutationCertainty: 'CERTAIN', ...ev }, uncertainty: null });
  const f = failureOf(mk({ reasonDetail: 'at=2 tried=-1:" wor"|0:"word"' }), { l1: 'FAIL', l3: null });
  assert.deepEqual(f, { stage: 'DISPATCH', reason: 'span-range-not-located', mutationCertainty: 'CERTAIN', detail: 'at=2 tried=-1:" wor"|0:"word"' });
  for (const none of [{}, { reasonDetail: '' }, { reasonDetail: 7 }, { reasonDetail: null }]) assert.equal('detail' in failureOf(mk(none), { l1: 'FAIL', l3: null }), false, JSON.stringify(none));
});

// ---- 9. round 10: the range is located on TWO dimensions (start AND end offset) -- a run start is ONE cursor position that carries no character ------------------------------------------------

/**
 * An editor that models the LIVE round-9 reading: the paragraph is a list of RUNS; the cursor positions are 0-based cells, and EVERY run start is one extra cell that carries no character (so a span that crosses a
 * run boundary needs a different start and end offset). GetRange(s, e) reads the characters of cells [s, e); `shift` moves the whole mapping (the engine's own, fluctuating offset).
 */
function runCursorEditor(runs, { shift = 0 } = {}) {
  const log = [];
  const cells = []; for (const r of runs) { cells.push(null); for (const ch of r) cells.push(ch); }
  const text = runs.join('');
  const mkRange = (s, e) => ({ GetText: () => cells.slice(Math.max(0, s), Math.max(0, e)).filter(c => c !== null).join(''), SetTextPr: tp => log.push([s, e, tp.calls.slice()]) });
  const tpOf = () => { const tp = { calls: [] }; for (const m of SETTER_NAMES) tp[m] = v => tp.calls.push([m, v]); return tp; };
  const para = { GetClassType: () => 'paragraph', GetText: () => text, GetElementsCount: () => runs.length, GetRange: (s, e) => (s === undefined ? mkRange(0, cells.length) : mkRange(s + shift, e + shift)),
    Search: needle => { const out = []; let k = 0; while ((k = text.indexOf(needle, k)) !== -1) { out.push({}); k += needle.length; } return out; } };
  const cell = { GetContent: () => ({ GetElementsCount: () => 1, GetElement: () => para, GetText: () => text }) };
  const table = { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => 1, GetCell: () => cell }) };
  return { Api: { GetDocument: () => ({ GetAllTables: () => [table] }), CreateTextPr: tpOf }, log, cells };
}
const writtenText = (ed, i = 0) => ed.cells.slice(ed.log[i][0], ed.log[i][1]).filter(c => c !== null).join('');
const TWO = ['plain head ', 'BOLDMID', ' plain tail'];
const THREE = ['head ', 'BOLDRUN', ' mid ', 'ITALRUN', ' tail'];

test('round 10 GREEN: a span across ONE run boundary (the LIVE round-9 case, BOLDMID plain) is located and written -- the write range reads EXACTLY the span, whatever the engine shift', () => {
  for (const shift of [-1, 0, 1, 2]) {
    const ed = runCursorEditor(TWO, { shift }); const t = TWO.join('');
    assert.equal(runBody(bodyFor(t, 'BOLDMID plain', { italic: true }), ed), undefined, `shift ${shift}`);
    assert.equal(ed.log.length, 1, `one SetTextPr, shift ${shift}`); assert.equal(writtenText(ed), 'BOLDMID plain', `the written range reads exactly the span (shift ${shift})`);
  }
});
test('round 10 GREEN: a span across TWO run boundaries (plain | bold | italic, the new span-threerun shape) and a span that is one whole run (BOLDRUN) -- located; one write each', () => {
  const t3 = THREE.join('');
  for (const [runs, span] of [[THREE, 'BOLDRUN mid ITALRUN'], [THREE, 'BOLDRUN'], [THREE, 'mid ITALRUN tail'], [TWO, 'BOLDMID']]) {
    for (const shift of [0, 1]) {
      const ed = runCursorEditor(runs, { shift });
      assert.equal(runBody(bodyFor(runs.join(''), span, { underline: true }), ed), undefined, `${span} shift ${shift}`);
      assert.equal(ed.log.length, 1); assert.equal(writtenText(ed), span, `${span} shift ${shift}`);
    }
  }
});
test('round 10 RED (the round-9 shape): a SHARED start/end offset (end offset 0 only) cannot read the span that crosses a run boundary -> the pre-round-10 body answers span-range-not-located and writes nothing; the round-10 body writes', () => {
  const t = TWO.join(''); const body = bodyFor(t, 'BOLDMID plain', { italic: true });
  const ed = runCursorEditor(TWO, { shift: 0 });
  // emulate the round-9 locator over the same model: only (ks, ks) shared offsets -1..2
  const p = ed.Api.GetDocument().GetAllTables()[0].GetRow().GetCell().GetContent().GetElement();
  const at = t.indexOf('BOLDMID plain'); const round9 = [-1, 0, 1, 2].filter(k => at + k >= 0).filter(k => p.GetRange(at + k, at + 'BOLDMID plain'.length + k).GetText() === 'BOLDMID plain');
  assert.deepEqual(round9, [], 'the shared-offset search finds NOTHING on a two-run span (the LIVE not-located)');
  assert.equal(runBody(body, ed), undefined, 'the two-dimensional search does');
});
test('round 10 RED: the exact-text gate is unchanged -- a text that is NOT in the paragraph range (padded / shifted out of reach) stays span-range-not-located and NOTHING is written', () => {
  const t = TWO.join('');
  for (const shift of [5, -8]) { const ed = runCursorEditor(TWO, { shift }); const ret = runBody(bodyFor(t, 'BOLDMID plain', { italic: true }), ed); assert.equal(reasonOf(ret), 'span-range-not-located', `shift ${shift}`); assert.equal(ed.log.length, 0); }
});
test('round 10: the SAME occurrence found through several empty-boundary offsets is NOT ambiguous (union reads the span); two DIFFERENT occurrences (banana / ana) still are -- across a run boundary too', () => {
  const ok = runCursorEditor(TWO); assert.equal(runBody(bodyFor(TWO.join(''), 'BOLDMID plain', { bold: true }), ok), undefined);
  const amb = runCursorEditor(['banana'], { shift: 1 }); const ret = runBody(bodyFor('banana', 'ana', { bold: true }), amb);
  assert.equal(reasonOf(ret), 'span-range-ambiguous'); assert.equal(amb.log.length, 0);
});
test('round 10: a paragraph without GetElementsCount still works (R falls back to 2) and the not-located detail names R and every start offset row', () => {
  const ed = fakeEditor(TEXT, { rangeShift: 9 }); const ret = runBody(bodyFor(TEXT, 'ENDWORD'), ed);
  assert.equal(reasonOf(ret), 'span-range-not-located'); assert.match(ret.detail, /^at=\d+ R=2 cands=\d+ tried=-1:.*\|0:.*\|1:.*\|2:/);
});

// ---- 10. round 11: the START window is run-count dependent too (a span that begins after several run starts); the candidate count is bounded ------------------------------------------------

const LATE = ['plain ', 'BOLDX', ' mid ', 'ITALX', ' more ', 'TARGET', ' end'];
test('round 11 GREEN (the LIVE round-10 gap): a span that starts after 4+ run starts (TARGET in the 6th run, "plain BOLD plain ITAL plain TARGET") and "mid ITALRUN tail" (the round-10 named not-located) are located and written -- the written range reads exactly the span', () => {
  const cases = [[LATE, 'TARGET'], [LATE, 'more TARGET end'], [THREE, 'mid ITALRUN tail'], [THREE, 'ITALRUN tail'], [TWO, 'plain tail']];
  for (const [runs, span] of cases) for (const shift of [0, 1]) {
    const ed = runCursorEditor(runs, { shift });
    assert.equal(reasonOf(runBody(bodyFor(runs.join(''), span, { underline: true }), ed)), undefined, `${span} shift ${shift}`);
    assert.equal(ed.log.length, 1, `${span} shift ${shift}`); assert.equal(writtenText(ed), span, `${span} shift ${shift}`);
  }
});
test('round 11 RED (the round-10 window): the pre-round-11 start window -1..2 cannot read the late span (TARGET starts at cursor offset 6 from its text index) -> the same model finds nothing in -1..2, the round-11 body writes', () => {
  const t = LATE.join(''); const ed = runCursorEditor(LATE); const p = ed.Api.GetDocument().GetAllTables()[0].GetRow().GetCell().GetContent().GetElement();
  const at = t.indexOf('TARGET');
  const found = [-1, 0, 1, 2].filter(k => [0, 1, 2, 3, 4, 5, 6, 7, 8, 9].some(d => p.GetRange(at + k, at + 'TARGET'.length + k + d).GetText() === 'TARGET'));
  assert.deepEqual(found, [], 'nothing in the old start window');
  assert.equal(reasonOf(runBody(bodyFor(t, 'TARGET', { bold: true }), ed)), undefined); assert.equal(writtenText(ed), 'TARGET');
});
test('round 11: the exact-text gate and the overlap rule are unchanged on the widened window -- a text that is in NO window stays not-located (0 writes); banana / ana stays ambiguous; a repeated word is the count-mismatch guard, not a guess', () => {
  const none = runCursorEditor(LATE, { shift: -30 }); assert.equal(reasonOf(runBody(bodyFor(LATE.join(''), 'TARGET', { bold: true }), none)), 'span-range-not-located'); assert.equal(none.log.length, 0);
  const amb = runCursorEditor(['banana'], { shift: 1 }); assert.equal(reasonOf(runBody(bodyFor('banana', 'ana', { bold: true }), amb)), 'span-range-ambiguous'); assert.equal(amb.log.length, 0);
});
test('round 11: the candidate count is COUNTED before any GetRange call; above 200 the search does not run -- the NAMED no-write reason span-range-search-too-wide with the count in the detail, and NOTHING is written / read', () => {
  const many = Array.from({ length: 12 }, (_, i) => (i === 11 ? 'TARGET' : `r${i} `));
  const ed = runCursorEditor(many); let rangeCalls = 0; const p = ed.Api.GetDocument().GetAllTables()[0].GetRow().GetCell().GetContent().GetElement(); const orig = p.GetRange; p.GetRange = (s, e) => { rangeCalls += 1; return orig(s, e); };
  const ret = runBody(bodyFor(many.join(''), 'TARGET', { bold: true }), ed);
  assert.equal(reasonOf(ret), 'span-range-search-too-wide'); assert.match(ret.detail, /^at=\d+ R=14 cands=\d+ limit=200$/); assert.ok(Number(/cands=(\d+)/.exec(ret.detail)[1]) > 200);
  assert.equal(rangeCalls, 0, 'not a single candidate was tried'); assert.equal(ed.log.length, 0); assert.ok(tct.NO_WRITE_REASONS.includes('span-range-search-too-wide'));
  const ok = runCursorEditor(LATE); assert.equal(reasonOf(runBody(bodyFor(LATE.join(''), 'TARGET', { bold: true }), ok)), undefined, 'a 7-run paragraph is inside the limit');
});
