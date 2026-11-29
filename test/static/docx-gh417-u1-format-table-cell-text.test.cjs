'use strict';

/**
 * GH #417 U1 (offline): the `table-cell-text-format` family (src/adapters/docx/families/table-cell-text-format.cjs), intent `format_table_cell_text`.
 * plan / classify / resolve / verify against fabricated `normalizeInventory` observations (a table whose cells carry the per-PARAGRAPH `paraFormats` the driver reads -- the only
 * character-format read a cell has, which is why a SPAN is named unobservable), and the generated command body run in a vm against a minimal fake editor.
 * LIVE evidence this design rests on: GH #417 U1 technique probe (prod 6d027f00): paragraph.GetRange().Set* on every paragraph of a cell and paragraph.Search + range.Set* on a span land in the stored runs.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const tct = require('../../src/adapters/docx/families/table-cell-text-format.cjs');
// GH #417 U4: the SPAN branch is RELEASED (the cell read is run-level, paraFormats[i].runs); there is no switch any more -- the span proof has its own file (docx-gh417-u4-*)

const BARE = () => ({ borders: { top: null, bottom: null, left: null, right: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
const TARGET = 'CT target'; const OTHER = 'CT other'; const OTHER2 = 'CT other2';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 11 };
const HOLDS = { bold: true, italic: true, underline: true, strike: true, fontFamily: 'Courier New', fontSize: 14 };

/** one table, 1 row x 3 cells: OTHER | TARGET | OTHER2; `paras` = the TARGET cell's [{ text, format }] (default one plain paragraph); `over` = per-cell overrides. */
function obsOf({ targetParas = null, otherParas = null, targetCellFormat = null, tableFormat = {}, extraTable = null } = {}) {
  const mk = (text, paras, cf) => ({ text, paragraphs: paras ? paras.length : 1, simple: true, format: {}, paraFormats: paras || [{ text, format: { ...PLAIN } }], cellFormat: cf || BARE() });
  const tables = [{ rows: [[mk(OTHER, otherParas), mk(TARGET, targetParas, targetCellFormat), mk(OTHER2)]], gridCalc: null, format: tableFormat }];
  let html = `<table><tr><td>${OTHER}</td><td>${TARGET}</td><td>${OTHER2}</td></tr></table>`;
  if (extraTable) { tables.push({ rows: [[extraTable]], gridCalc: null, format: {} }); html += '<table><tr><td>tbl2</td></tr></table>'; }
  return { primary: normalizeInventory({ html, document: { tables, tableStyles: [] } }) };
}
const stepOf = (over = {}, sel = { tableCell: { text: TARGET } }) => ({ intent: 'format_table_cell_text', selector: sel, format: { bold: true }, ...over });
const planOf = (over, sel) => tct.plan(stepOf(over, sel), 0);
const opOf = over => planOf(over).operation;
// a paragraph with ONE run that carries the same format (the shape the run-level driver read gives an unsplit paragraph); the span-specific shapes are in docx-gh417-u4-*
const para = (text, format) => ({ text, format: { ...PLAIN, ...format }, runs: [{ text, format: { ...PLAIN, ...format } }] });

// ---- the release -----------------------------------------------------------------------------------

test('RELEASE (GH #417 U4): a `contains` step plans like any other -- there is NO switch, no export that toggles it, and no environment variable or config key (the source names none)', () => {
  assert.equal(planOf({ contains: 'word' }).ok, true);
  assert.equal(planOf({}).ok, true);
  for (const gone of ['setSpanEnabled', 'isSpanEnabled', 'SPAN_REFUSED', 'SPAN_UNOBSERVABLE']) assert.equal(gone in tct, false, `${gone} must be gone`);
  assert.equal(planOf({ contains: '' }).ok, false); assert.match(planOf({ contains: '' }).detail, /contains must be a non-empty string/);
  const src = require('node:fs').readFileSync(require.resolve('../../src/adapters/docx/families/table-cell-text-format.cjs'), 'utf8');
  assert.equal(/process\.env/.test(src), false);
  assert.equal(/not-verifiable/.test(src), false, 'the old refusal is gone from the code');
});

// ---- plan -----------------------------------------------------------------------------------------

test('plan: a cell selector + a format of the six released properties (+ contains)', () => {
  const p = planOf({ format: { bold: true, italic: false, underline: true, strike: true, fontFamily: 'Courier New', fontSize: 12.5 }, contains: 'word' }, { tableCell: { text: TARGET, tableAnchor: OTHER } });
  assert.equal(p.ok, true, p.detail);
  assert.equal(p.operation.preservationMode, 'PRIMITIVE_INTEGRAL'); assert.equal(p.operation.anchorText, TARGET); assert.equal(p.operation.tableAnchor, OTHER); assert.equal(p.operation.contains, 'word');
  assert.deepEqual({ ...p.operation.format }, { bold: true, italic: false, underline: true, strike: true, fontFamily: 'Courier New', fontSize: 12.5 });
  assert.equal(planOf().operation.contains, null);
});
test('plan RED: no selector / a bare { text } / no format / an empty format / an unknown or unreleased property -> refused, named', () => {
  assert.equal(tct.plan({ intent: 'format_table_cell_text', format: { bold: true } }, 0).ok, false);
  assert.equal(planOf({}, { text: TARGET }).ok, false, 'a bare { text } selector is not the cell form');
  assert.equal(planOf({ format: undefined }).ok, false); assert.equal(planOf({ format: {} }).ok, false); assert.equal(planOf({ format: 'bold' }).ok, false);
  // GH #417 U5: alignment is a RELEASED key now (docx-gh417-u5-format-table-cell-text-alignment.test.cjs); the rest stay unsupported
  // GH #466 U1-G6: the format_text paragraph spacing / indent fields are RELEASED keys now (docx-gh466-u1g6-paragraph-props.test.cjs); keepNext stays unsupported
  for (const k of ['color', 'highlight', 'style', 'keepNext']) { const r = planOf({ format: { [k]: 'x' } }); assert.equal(r.ok, false, k); assert.match(r.detail, /field-unsupported/); }
  assert.match(planOf({ borders: {} }).detail, /field-unsupported/);                       // an unknown STEP key
  assert.equal(tct.plan({ intent: 'format_table_cell', selector: { tableCell: { text: TARGET } }, format: { bold: true } }, 0).ok, false, 'a different intent');
});
test('plan RED: each property is typed -- booleans, a non-empty family, a size in 1..400 points in steps of 0.5; contains a non-empty single-line string', () => {
  for (const bad of [{ bold: 'yes' }, { italic: 1 }, { underline: null }, { strike: 'true' }, { fontFamily: '' }, { fontFamily: 5 }, { fontFamily: 'x'.repeat(65) }, { fontSize: 0.5 }, { fontSize: 401 }, { fontSize: 12.3 }, { fontSize: '12' }, { fontSize: NaN }]) assert.equal(planOf({ format: bad }).ok, false, JSON.stringify(bad));
  for (const ok of [{ fontSize: 1 }, { fontSize: 400 }, { fontSize: 10.5 }, { bold: false }]) assert.equal(planOf({ format: ok }).ok, true, JSON.stringify(ok));
  for (const bad of ['', 5, 'a\nb', 'a\tb']) assert.equal(planOf({ contains: bad }).ok, false, JSON.stringify(bad));
});

// ---- classify / resolve ----------------------------------------------------------------------------

test('classify WHOLE: a cell whose paragraphs do not hold every property -> APPLY; every paragraph holds them all -> SATISFIED (also a family name differing in case)', () => {
  const op = opOf({ format: { bold: true, fontFamily: 'Courier New' } });
  assert.equal(tct.classify(obsOf().primary, op).state, 'APPLY');
  assert.equal(tct.classify(obsOf({ targetParas: [para(TARGET, HOLDS)] }).primary, op).state, 'SATISFIED');
  assert.equal(tct.classify(obsOf({ targetParas: [para(TARGET, { bold: true, fontFamily: 'courier new' })] }).primary, op).state, 'SATISFIED');
});
test('classify WHOLE: a multi-paragraph cell is SATISFIED only when EVERY paragraph holds the format; an unreadable / missing property is NOT a match', () => {
  const op = opOf({ format: { bold: true } });
  assert.equal(tct.classify(obsOf({ targetParas: [para('one', { bold: true }), para('two', { bold: false })] }).primary, op).state, 'APPLY');
  assert.equal(tct.classify(obsOf({ targetParas: [para('one', { bold: true }), para('two', { bold: true })] }).primary, op).state, 'SATISFIED');
  assert.equal(tct.classify(obsOf({ targetParas: [{ text: TARGET, format: {} }] }).primary, op).state, 'APPLY', 'no bold in the read at all');
  assert.equal(tct.classify(obsOf({ targetParas: [para(TARGET, { bold: 'UNOBSERVABLE:x' })] }).primary, op).state, 'APPLY');
});
test('classify SPAN (run level): a span whose runs do not hold the format -> APPLY with the run-level proof named; a span whose runs ALL hold it -> SATISFIED (provable now)', () => {
  const op = opOf({ contains: 'word' });
  const c = tct.classify(obsOf({ targetParas: [para('a word here', {})] }).primary, op);
  assert.equal(c.state, 'APPLY'); assert.equal(c.evidence.spanProof, 'run-level-live-read');
  const done = tct.classify(obsOf({ targetParas: [para('a word here', { bold: true })] }).primary, op);
  assert.equal(done.state, 'SATISFIED'); assert.match(done.evidence.proof, /runs-cover-the-span/);
});
test('classify RED: the span absent / present twice (also across paragraphs) / the cell missing or ambiguous / no paragraph formats -> FAIL_CLOSED, named', () => {
  const op = opOf({ contains: 'word' });
  assert.equal(tct.classify(obsOf({ targetParas: [para('nothing', {})] }).primary, op).evidence.reason, 'table-cell-text-not-found');
  assert.equal(tct.classify(obsOf({ targetParas: [para('word word', {})] }).primary, op).evidence.reason, 'table-cell-text-ambiguous');
  assert.equal(tct.classify(obsOf({ targetParas: [para('a word', {}), para('another word', {})] }).primary, op).evidence.reason, 'table-cell-text-ambiguous');
  assert.equal(tct.classify(obsOf().primary, { ...opOf(), anchorText: 'no such cell' }).evidence.reason, 'table-cell-not-found');
  const dup = normalizeInventory({ html: '<table><tr><td>dup</td><td>dup</td></tr></table>', document: { tables: [{ rows: [[{ text: 'dup', paragraphs: 1, simple: true, format: {}, paraFormats: [{ text: 'dup', format: {} }], cellFormat: BARE() }, { text: 'dup', paragraphs: 1, simple: true, format: {}, paraFormats: [{ text: 'dup', format: {} }], cellFormat: BARE() }]], gridCalc: null, format: {} }], tableStyles: [] } });
  assert.equal(tct.classify(dup, { ...opOf(), anchorText: 'dup' }).evidence.reason, 'table-cell-ambiguous');
  const noPara = normalizeInventory({ html: `<table><tr><td>${TARGET}</td></tr></table>`, document: { tables: [{ rows: [[{ text: TARGET, paragraphs: 1, simple: true, format: {}, cellFormat: BARE() }]], gridCalc: null, format: {} }], tableStyles: [] } });
  assert.match(tct.classify(noPara, opOf()).evidence.reason, /table-cell-paragraph-formats-unread/);
});
test('classify: a baseline-less recovery of an already formatted cell is FAIL_CLOSED (never a blind SATISFIED)', () => {
  const { UNRESOLVED } = require('../../src/adapters/docx/families/text.cjs');
  assert.equal(tct.classify(obsOf({ targetParas: [para(TARGET, { bold: true })] }).primary, { ...opOf(), recovery: UNRESOLVED }).evidence.reason, 'preservation-baseline-unavailable');
});
test('resolve / preDispatchCheck: the resolved target names the cell + span; a mismatching target is refused before dispatch', () => {
  const op = opOf({ contains: 'word' });
  const r = tct.resolve(obsOf({ targetParas: [para('a word', {})] }).primary, op.selector, { operation: op });
  assert.equal(r.ok, true); assert.equal(r.target.kind, 'table_cell_text_format'); assert.equal(r.target.contains, 'word'); assert.equal(r.target.occurrences, 1);
  assert.equal(tct.preDispatchCheck(op, r.target).ok, true);
  assert.equal(tct.preDispatchCheck(op, { ...r.target, contains: 'other' }).ok, false);
  assert.equal(tct.preDispatchCheck(op, null).dispatched, false);
  const bad = tct.resolve(obsOf().primary, op.selector, { operation: op });
  assert.equal(bad.ok, false); assert.equal(bad.ambiguity, 'TABLE_CELL_TEXT_NOT_FOUND');
});

// ---- verify ----------------------------------------------------------------------------------------

test('verifyPrimitive WHOLE: not-held before, held on EVERY paragraph after -> ok; a no-op / one paragraph left plain / changed text -> not ok', () => {
  const op = opOf({ format: { bold: true } });
  const before = obsOf({ targetParas: [para('one', {}), para('two', {})] });
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [para('one', { bold: true }), para('two', { bold: true })] })).ok, true);
  assert.equal(tct.verifyPrimitive(op, before, before).ok, false, 'a no-op');
  const held = obsOf({ targetParas: [para('one', { bold: true }), para('two', { bold: true })] });
  assert.equal(tct.verifyPrimitive(op, held, held).ok, false, 'a no-op on a cell that ALREADY held the format is not a write (classify would have said SATISFIED)');
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [para('one', { bold: true }), para('two', {})] })).ok, false);
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [para('one', { bold: true }), para('TWO', { bold: true })] })).ok, false, 'the text changed');
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [para('one', { bold: true })] })).ok, false, 'a paragraph lost');
});
test('verifyPrimitive SPAN (run level): the span runs now hold the format and did not before, the rest unchanged -> ok; a no-op / changed text / a vanished span -> not ok (the full RED set is docx-gh417-u4-*)', () => {
  const op = opOf({ contains: 'word' });
  const before = obsOf({ targetParas: [para('a word here', {})] });
  const split = (bold) => ({ text: 'a word here', format: { ...PLAIN }, runs: [{ text: 'a ', format: { ...PLAIN } }, { text: 'word', format: { ...PLAIN, bold } }, { text: ' here', format: { ...PLAIN } }] });
  const ok = tct.verifyPrimitive(op, before, obsOf({ targetParas: [split(true)] }));
  assert.equal(ok.ok, true); assert.equal(ok.evidence.spanProof, 'run-level-live-read');
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [split(false)] })).ok, false, 'a no-op write');
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [para('a WORD here', {})] })).ok, false);
  assert.equal(tct.verifyPrimitive(op, before, obsOf({ targetParas: [para('a here', {})] })).ok, false, 'the span vanished');
});
test('verifyPreservation: another cell\'s paragraph format / text, the target cell\'s own cell properties, the table-level format, another table moving -> not ok; an untouched rest -> ok', () => {
  const op = opOf({ format: { bold: true } });
  const before = obsOf();
  const after = obsOf({ targetParas: [para(TARGET, { bold: true })] });
  assert.equal(tct.verifyPreservation(op, before, after).ok, true);
  assert.equal(tct.verifyPreservation(op, before, obsOf({ targetParas: [para(TARGET, { bold: true })], otherParas: [para(OTHER, { bold: true })] })).ok, false, 'a NEIGHBOUR cell got the format');
  assert.equal(tct.verifyPreservation(op, before, obsOf({ targetParas: [para(TARGET, { bold: true })], targetCellFormat: { ...BARE(), shading: { val: 'clear', fill: { auto: false, r: 1, g: 2, b: 3 } } } })).ok, false, 'the target cell\'s tcPr changed');
  assert.equal(tct.verifyPreservation(op, before, obsOf({ targetParas: [para(TARGET, { bold: true })], tableFormat: { style: 'Other' } })).ok, false, 'the table-level format changed');
  const t2 = f => ({ text: 'tbl2', paragraphs: 1, simple: true, format: {}, paraFormats: [{ text: 'tbl2', format: f }], cellFormat: BARE() });
  assert.equal(tct.verifyPreservation(op, obsOf({ extraTable: t2({ bold: false }) }), obsOf({ targetParas: [para(TARGET, { bold: true })], extraTable: t2({ bold: true }) })).ok, false, 'ANOTHER table changed');
  assert.equal(tct.verifyPreservation(op, obsOf({ extraTable: t2({ bold: false }) }), obsOf({ targetParas: [para(TARGET, { bold: true })], extraTable: t2({ bold: false }) })).ok, true);
});
test('verifyPreservation SPAN: a SIBLING paragraph of the span host changing its format -> not ok; the host paragraph itself may read different', () => {
  const op = opOf({ contains: 'word' });
  const before = obsOf({ targetParas: [para('a word', {}), para('sibling', {})] });
  assert.equal(tct.verifyPreservation(op, before, obsOf({ targetParas: [para('a word', { bold: true }), para('sibling', {})] })).ok, true);
  assert.equal(tct.verifyPreservation(op, before, obsOf({ targetParas: [para('a word', {}), para('sibling', { bold: true })] })).ok, false);
});
test('wholeTaskChecks: WHOLE needs the format held; SPAN needs the span runs to hold it (run level); a missing cell is not ok', () => {
  assert.equal(tct.wholeTaskChecks(opOf(), obsOf({ targetParas: [para(TARGET, { bold: true })] }))[0].ok, true);
  assert.equal(tct.wholeTaskChecks(opOf(), obsOf())[0].ok, false);
  assert.equal(tct.wholeTaskChecks(opOf({ contains: 'word' }), obsOf({ targetParas: [para('a word', { bold: true })] }))[0].ok, true);
  assert.equal(tct.wholeTaskChecks(opOf({ contains: 'word' }), obsOf({ targetParas: [para('a word', {})] }))[0].ok, false);
  assert.equal(tct.wholeTaskChecks({ ...opOf(), anchorText: 'nope' }, obsOf())[0].ok, false);
  assert.equal(tct.producedText(), null);
});

// ---- the command body in a vm ----------------------------------------------------------------------

function fakeEditor(cellsSpec, { log = [], missing = [] } = {}) {
  // cellsSpec: [{ table, text(cell text), paragraphs: [{ text }] }]
  // GH #417 U4 round 9: ONE range.SetTextPr(Api.CreateTextPr() + the requested ApiTextPr setters) per range; ApiTextPr.SetFontSize is in HALF-POINTS
  const range = (pi, text) => ({ GetText: () => text, SetTextPr: tp => log.push([pi, 'SetTextPr', tp.calls.slice()]) });
  const createTextPr = () => { const tp = { calls: [] }; for (const m of ['SetBold', 'SetItalic', 'SetUnderline', 'SetStrikeout', 'SetFontFamily', 'SetFontSize']) if (!missing.includes(m)) tp[m] = v => tp.calls.push([m, v]); return tp; };
  // GH #417 U4 round 5: a range from paragraph.Search carries NO setter here (the live engine honours only the FIRST setter on it); the span is written through paragraph.GetRange(at + 1, at + length + 1)
  const paraOf = (ci, i, p) => ({ GetClassType: () => 'paragraph', GetText: () => p.text,
    GetRange: (s, e) => (s === undefined ? range(`${ci}.${i}`, p.text) : range(`${ci}.${i}@${s - 1}`, p.text.slice(s - 1, e - 1))),
    Search: (needle) => { const out = []; let k = 0; while ((k = p.text.indexOf(needle, k)) !== -1) { out.push({ GetText: () => needle }); k += needle.length; } return out; } });
  const cell = (c, ci) => ({ GetContent: () => ({ GetElementsCount: () => c.paragraphs.length, GetElement: i => paraOf(ci, i, c.paragraphs[i]), GetText: () => c.paragraphs.map(p => p.text).join('\n') }) });
  const tables = [...new Set(cellsSpec.map(c => c.table))].map(t => {
    const cs = cellsSpec.map((c, ci) => ({ c, ci })).filter(x => x.c.table === t).map(x => cell(x.c, x.ci));
    return { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => cs.length, GetCell: i => cs[i] }) };
  });
  return { Api: { GetDocument: () => ({ GetAllTables: () => tables }), CreateTextPr: createTextPr }, log };
}
const bodyOf = over => tct.lower(opOf(over), { tableAnchor: opOf(over).tableAnchor, anchorText: opOf(over).anchorText, contains: opOf(over).contains, occurrences: opOf(over).contains === null ? null : 1, format: opOf(over).format }).body;
const runBody = (body, ed) => vm.runInNewContext(`(function(){${body}})()`, ed);
const CELLS = [{ table: 0, paragraphs: [{ text: OTHER }] }, { table: 0, paragraphs: [{ text: 'one word' }, { text: 'two' }] }, { table: 0, paragraphs: [{ text: OTHER2 }] }];
const TGT = 'one word two';   // the cell text norm() of the two paragraphs

test('command WHOLE: every paragraph of the (one) cell with that text gets every requested setter, nothing else', () => {
  const ed = fakeEditor(CELLS);
  runBody(bodyOf({ selector: { tableCell: { text: TGT } }, format: { bold: true, fontSize: 14 } }).replace(JSON.stringify(TARGET), JSON.stringify(TGT)), ed);
  assert.deepEqual(ed.log, [['1.0', 'SetTextPr', [['SetBold', true], ['SetFontSize', 28]]], ['1.1', 'SetTextPr', [['SetBold', true], ['SetFontSize', 28]]]]);
});
test('command SPAN: only the ONE occurrence range is written; a live count that differs from the planned one writes NOTHING', () => {
  const body = bodyOf({ contains: 'word', format: { bold: true } }).replace(JSON.stringify(TARGET), JSON.stringify(TGT));
  const ed = fakeEditor(CELLS); runBody(body, ed);
  assert.deepEqual(ed.log, [['1.0@4', 'SetTextPr', [['SetBold', true]]]]);
  const two = fakeEditor([CELLS[0], { table: 0, paragraphs: [{ text: 'word word' }, { text: 'two' }] }, CELLS[2]]);
  runBody(body.replace(JSON.stringify(TGT), JSON.stringify('word word two')), two); assert.deepEqual(two.log, [], 'the drift guard: 2 live hits vs 1 planned');
});
test('command RED: no / several cells with that text, a tableAnchor naming no / two tables, a missing setter -> NOTHING is written (atomic-or-nothing)', () => {
  const sel = { tableCell: { text: TGT } };
  const none = fakeEditor(CELLS); runBody(bodyOf({ format: { bold: true } }), none); assert.deepEqual(none.log, [], 'no cell with that text');
  const dupSpec = [...CELLS, { table: 0, paragraphs: [{ text: 'one word' }, { text: 'two' }] }];
  const dup = fakeEditor(dupSpec); runBody(bodyOf({ selector: sel, format: { bold: true } }).replace(JSON.stringify(TARGET), JSON.stringify(TGT)), dup); assert.deepEqual(dup.log, [], 'two cells with the text');
  const noSetter = fakeEditor(CELLS, { missing: ['SetFontSize'] }); runBody(bodyOf({ selector: sel, format: { bold: true, fontSize: 14 } }).replace(JSON.stringify(TARGET), JSON.stringify(TGT)), noSetter); assert.deepEqual(noSetter.log, [], 'a missing setter writes nothing -- not even the bold');
  const anchored = tct.lower({ ...opOf(), anchorText: TGT, tableAnchor: 'no such anchor', contains: null, format: { bold: true } }, { tableAnchor: 'no such anchor', anchorText: TGT, contains: null, occurrences: null, format: { bold: true } }).body;
  const an = fakeEditor(CELLS); runBody(anchored, an); assert.deepEqual(an.log, [], 'an anchor that names no table');
  assert.doesNotThrow(() => new vm.Script(`(function(){${bodyOf()}})`));
});
