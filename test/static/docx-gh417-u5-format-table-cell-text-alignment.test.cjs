'use strict';

/**
 * GH #417 U5 (offline): format_table_cell_text takes `alignment` (left | center | right | justify) -- a PARAGRAPH property of EVERY paragraph of the cell. Covered:
 *   1. plan: the four values pass, anything else is refused; alignment + `contains` is a NAMED refusal; alignment rides with character properties in ONE step;
 *   2. the proof: the cell read's raw GetJc() is normalised (both = justify, start / end, the numeric codes); L1 holds only when EVERY paragraph holds it; a retry on an aligned cell is SATISFIED;
 *   3. the write body in a vm: SetJc on every paragraph's own ParaPr (justify -> 'both'), the character properties in ONE SetTextPr per paragraph range, nothing written when a setter is missing;
 *   4. the schema / capability text name the key and the named refusal.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const tct = require('../../src/adapters/docx/families/table-cell-text-format.cjs');

const TEXT = 'cell one';
const step = (format, extra = {}) => ({ intent: 'format_table_cell_text', selector: { tableCell: { text: TEXT } }, format, ...extra });

// ---- 1. plan ----------------------------------------------------------------------------------------

test('plan: the four alignments pass (alone and with character properties); anything else is refused named; alignment + contains is a NAMED refusal', () => {
  for (const a of ['left', 'center', 'right', 'justify']) { const r = tct.plan(step({ alignment: a }), 0); assert.equal(r.ok, true, a); assert.equal(r.operation.format.alignment, a); assert.equal(r.operation.contains, null); }
  const both = tct.plan(step({ bold: true, alignment: 'center' }), 0); assert.equal(both.ok, true); assert.deepEqual({ ...both.operation.format }, { bold: true, alignment: 'center' });
  for (const bad of ['both', 'Left', 'centre', '', 3, null, true, undefined]) { const r = tct.plan(step({ alignment: bad }), 0); assert.equal(r.ok, false, String(bad)); assert.match(r.detail, /alignment must be one of left, center, right, justify/); }
  const withContains = tct.plan(step({ alignment: 'right' }, { contains: 'one' }), 0);
  assert.equal(withContains.ok, false); assert.match(withContains.detail, /^alignment-with-contains-unsupported: step 0 \(format_table_cell_text\)/);
  assert.equal(tct.plan(step({ bold: true }, { contains: 'one' }), 0).ok, true, 'contains without alignment is unchanged');
  assert.equal(tct.plan(step({ bold: true, alignment: 'left' }, { contains: 'one' }), 0).ok, false, 'a character property next to the alignment does not make contains legal');
  assert.match(tct.plan(step({ colour: 'red' }), 0).detail, /field-unsupported/);
  assert.ok(tct.KEYS.includes('alignment'));
});

// ---- 2. the proof ----------------------------------------------------------------------------------------

const BARE = () => ({ borders: { top: null, bottom: null, left: null, right: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
const para = (text, format = {}) => ({ text, format: { bold: false, ...format }, runs: [{ text, format: { bold: false, ...format } }] });
function obsOf(paras, { other = null } = {}) {
  const target = { text: paras.map(p => p.text).join(' '), paragraphs: paras.length, simple: true, format: {}, paraFormats: paras, cellFormat: BARE() };
  const o = other || para('other cell', { alignment: 'left' });
  const otherCell = { text: o.text, paragraphs: 1, simple: true, format: {}, paraFormats: [o], cellFormat: BARE() };
  return { primary: normalizeInventory({ html: '<table><tr><td>x</td><td>y</td></tr></table>', document: { tables: [{ rows: [[otherCell, target]], gridCalc: null, format: {} }], tableStyles: [] } }) };
}
const opFor = (paras, format) => ({ ...tct.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text: paras.map(p => p.text).join(' ') } }, format }, 0).operation });

test('normalisation: the raw GetJc() shapes the cell read can carry all map to the task names; the numeric codes are the measured table (0 right / 1 left / 2 center / 3 justify)', () => {
  const holds = (raw, want) => tct.paragraphHolds({ alignment: raw }, { alignment: want });
  for (const [raw, want] of [['left', 'left'], ['Left', 'left'], ['start', 'left'], ['1', 'left'], [1, 'left'], ['right', 'right'], ['end', 'right'], ['0', 'right'], ['center', 'center'], ['2', 'center'], ['justify', 'justify'], ['both', 'justify'], ['3', 'justify'], [3, 'justify']]) assert.equal(holds(raw, want), true, `${raw} -> ${want}`);
  for (const [raw, want] of [['left', 'center'], ['both', 'left'], ['3', 'center'], ['4', 'left'], ['diagonal', 'left'], ['', 'left'], [undefined, 'left'], [null, 'left'], ['UNOBSERVABLE:x', 'left']]) assert.equal(holds(raw, want), false, `${raw} !-> ${want}`);
});
test('classify: a cell whose paragraphs do not all hold the alignment -> APPLY; every paragraph holding it -> SATISFIED (also through the raw both / numeric reads); an unread alignment is not a match', () => {
  const cl = (paras, a) => tct.classify(obsOf(paras).primary, opFor(paras, { alignment: a }));
  assert.equal(cl([para('cell one', { alignment: 'left' })], 'center').state, 'APPLY');
  assert.equal(cl([para('cell one', { alignment: 'center' })], 'center').state, 'SATISFIED');
  assert.equal(cl([para('cell', { alignment: 'justify' }), para('one', { alignment: 'both' })], 'justify').state, 'SATISFIED', 'both reads justify');
  assert.equal(cl([para('cell', { alignment: 'center' }), para('one', { alignment: 'left' })], 'center').state, 'APPLY', 'ONE paragraph not holding it keeps the step open');
  assert.equal(cl([para('cell one')], 'left').state, 'APPLY', 'no alignment in the read at all');
});
test('verifyPrimitive (L1): a no-op is not ok; the alignment on EVERY paragraph is ok; one paragraph missed is not ok; the text / paragraph structure changing is not ok; `unchanged` is set', () => {
  const before = [para('cell', { alignment: 'left' }), para('one', { alignment: 'left' })];
  const op = opFor(before, { alignment: 'center' });
  const ok = tct.verifyPrimitive(op, obsOf(before), obsOf([para('cell', { alignment: 'center' }), para('one', { alignment: 'center' })]));
  assert.equal(ok.ok, true); assert.equal(ok.evidence.unchanged, false);
  const noop = tct.verifyPrimitive(op, obsOf(before), obsOf(before)); assert.equal(noop.ok, false); assert.equal(noop.evidence.unchanged, true);
  assert.equal(tct.verifyPrimitive(op, obsOf(before), obsOf([para('cell', { alignment: 'center' }), para('one', { alignment: 'left' })])).ok, false, 'one paragraph missed');
  assert.equal(tct.verifyPrimitive(op, obsOf(before), obsOf([para('cell', { alignment: 'center' }), para('ONE', { alignment: 'center' })])).ok, false, 'text drift');
  assert.equal(tct.verifyPrimitive(op, obsOf(before), obsOf([para('cell one', { alignment: 'center' })])).ok, false, 'paragraph structure drift');
  const mixed = opFor(before, { bold: true, alignment: 'center' });
  assert.equal(tct.verifyPrimitive(mixed, obsOf(before), obsOf([para('cell', { bold: true, alignment: 'center' }), para('one', { bold: true, alignment: 'center' })])).ok, true, '{bold, alignment} in one step');
  assert.equal(tct.verifyPrimitive(mixed, obsOf(before), obsOf([para('cell', { bold: true, alignment: 'center' }), para('one', { bold: false, alignment: 'center' })])).ok, false, 'the alignment held but one paragraph lost the bold');
});
test('verifyPreservation (L3): another cell whose alignment changed is caught (a write that leaked into the neighbour)', () => {
  const t = [para('cell one', { alignment: 'left' })];
  const op = opFor(t, { alignment: 'center' });
  const good = tct.verifyPreservation(op, obsOf(t), obsOf([para('cell one', { alignment: 'center' })]));
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
  const leak = tct.verifyPreservation(op, obsOf(t), obsOf([para('cell one', { alignment: 'center' })], { other: para('other cell', { alignment: 'center' }) }));
  assert.equal(leak.ok, false); assert.equal(leak.evidence.otherCellsUnchanged, false);
});
test('wholeTaskChecks: the final cell holds the alignment on every paragraph -> ok; not -> not ok', () => {
  const t = [para('cell one', { alignment: 'left' })]; const op = opFor(t, { alignment: 'center' });
  assert.equal(tct.wholeTaskChecks(op, obsOf([para('cell one', { alignment: 'center' })]))[0].ok, true);
  assert.equal(tct.wholeTaskChecks(op, obsOf(t))[0].ok, false);
});

// ---- 3. the write body -------------------------------------------------------------------------------------

/** a cell of N paragraphs; every paragraph has GetRange() -> a range with SetTextPr, GetParaPr() -> { SetJc }. `missing` removes one of: CreateTextPr, SetTextPr, GetParaPr, SetJc, or a tp setter. */
function editor(texts, { missing = [] } = {}) {
  const log = [];
  const tpOf = () => { const tp = { calls: [] }; for (const m of ['SetBold', 'SetItalic', 'SetUnderline', 'SetStrikeout', 'SetFontFamily', 'SetFontSize']) if (!missing.includes(m)) tp[m] = v => tp.calls.push([m, v]); return tp; };
  const paras = texts.map((text, i) => {
    const p = { GetClassType: () => 'paragraph', GetText: () => text, Search: () => [], GetRange: () => (missing.includes('SetTextPr') ? { GetText: () => text } : { GetText: () => text, SetTextPr: tp => log.push([i, 'SetTextPr', tp.calls.slice()]) }) };
    if (!missing.includes('GetParaPr')) p.GetParaPr = () => (missing.includes('SetJc') ? {} : { SetJc: v => log.push([i, 'SetJc', v]) });
    return p;
  });
  const cell = { GetContent: () => ({ GetElementsCount: () => paras.length, GetElement: i => paras[i], GetText: () => texts.join('\n') }) };
  const table = { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => 1, GetCell: () => cell }) };
  return { Api: { GetDocument: () => ({ GetAllTables: () => [table] }), ...(missing.includes('CreateTextPr') ? {} : { CreateTextPr: tpOf }) }, log };
}
const bodyFor = (texts, format) => { const op = tct.plan({ intent: 'format_table_cell_text', selector: { tableCell: { text: texts.join(' ') } }, format }, 0).operation; return tct.lower(op, { tableAnchor: null, anchorText: op.anchorText, contains: null, occurrences: null, format: op.format }).body; };
const run = (body, ed) => vm.runInNewContext(`(function(){${body}})()`, ed);

test('body: alignment alone writes SetJc on EVERY paragraph\'s own ParaPr and NOTHING else (no CreateTextPr needed); justify is written both; the four values are written as named', () => {
  for (const [a, w] of [['left', 'left'], ['center', 'center'], ['right', 'right'], ['justify', 'both']]) {
    const ed = editor(['cell', 'one']); delete ed.Api.CreateTextPr;
    assert.equal(run(bodyFor(['cell', 'one'], { alignment: a }), ed), undefined, a);
    assert.deepEqual(ed.log, [[0, 'SetJc', w], [1, 'SetJc', w]], a);
  }
});
test('body: {bold, fontSize, alignment} in ONE step -> ONE SetTextPr per paragraph (half-points) AND the SetJc; the one-paragraph cell too', () => {
  const ed = editor(['cell', 'one']);
  assert.equal(run(bodyFor(['cell', 'one'], { bold: true, fontSize: 14, alignment: 'justify' }), ed), undefined);
  assert.deepEqual(ed.log, [[0, 'SetTextPr', [['SetBold', true], ['SetFontSize', 28]]], [1, 'SetTextPr', [['SetBold', true], ['SetFontSize', 28]]], [0, 'SetJc', 'both'], [1, 'SetJc', 'both']]);
  const one = editor(['solo']); run(bodyFor(['solo'], { alignment: 'right' }), one); assert.deepEqual(one.log, [[0, 'SetJc', 'right']]);
});
test('body: a character-only step is UNCHANGED -- no ParaPr is touched (the U1 / U4 behaviour)', () => {
  const ed = editor(['cell']); run(bodyFor(['cell'], { bold: true }), ed);
  assert.deepEqual(ed.log, [[0, 'SetTextPr', [['SetBold', true]]]]);
});
test('body RED: a missing GetParaPr / SetJc (alignment) or a missing CreateTextPr / SetTextPr / tp setter (character keys) is `setter-missing` and NOTHING is written -- not even the other half of a combined step', () => {
  for (const missing of [['GetParaPr'], ['SetJc']]) { const ed = editor(['cell', 'one'], { missing }); assert.equal(run(bodyFor(['cell', 'one'], { bold: true, alignment: 'center' }), ed), 'setter-missing', missing.join()); assert.equal(ed.log.length, 0, `nothing written: ${missing.join()}`); }
  for (const missing of [['CreateTextPr'], ['SetTextPr'], ['SetBold']]) { const ed = editor(['cell', 'one'], { missing }); assert.equal(run(bodyFor(['cell', 'one'], { bold: true, alignment: 'center' }), ed), 'setter-missing', missing.join()); assert.equal(ed.log.length, 0, `nothing written (the alignment too): ${missing.join()}`); }
  const alignOnly = editor(['cell'], { missing: ['CreateTextPr', 'SetTextPr'] }); assert.equal(run(bodyFor(['cell'], { alignment: 'left' }), alignOnly), undefined, 'an alignment-only step does not depend on the character setters');
});
test('body RED: a cell hit that is not single still writes nothing (the shared guards run before the alignment)', () => {
  const ed = editor(['cell', 'one']); const body = bodyFor(['cell', 'one'], { alignment: 'center' }).replace(JSON.stringify('cell one'), JSON.stringify('another cell'));
  assert.equal(run(body, ed), 'cell-not-single'); assert.equal(ed.log.length, 0);
});

// ---- 4. the surfaces ------------------------------------------------------------------------------------

test('surface: the write schema offers alignment (the four values) next to the character keys and names the named refusal; the capability note says it too; the old "alignment is not part of this intent" is gone', () => {
  const { DOCX_STEP_SCHEMAS } = require('../../src/server/docx-write-tools.cjs');
  const schema = DOCX_STEP_SCHEMAS ? DOCX_STEP_SCHEMAS.format_table_cell_text : null;
  // R3b U8: the DOCX step schemas (and their descriptions) live in docx-write-contract.cjs; docx-write-tools.cjs re-exports them
  const src = require('node:fs').readFileSync(require.resolve('../../src/server/docx-write-contract.cjs'), 'utf8');
  const cap = require('node:fs').readFileSync(require.resolve('../../src/adapters/docx/capabilities.cjs'), 'utf8');
  if (schema) { assert.deepEqual([...schema.properties.format.properties.alignment.enum], ['left', 'center', 'right', 'justify']); assert.match(schema.description, /alignment-with-contains-unsupported/); assert.doesNotMatch(schema.description, /Colour, highlight, alignment and paragraph properties are not part/); }
  // GH #466 U1-G6: the paragraph spacing / indent fields follow alignment in the same format object
  assert.match(src, /alignment: Object\.freeze\(\{ enum: \['left', 'center', 'right', 'justify'\] \}\),\n[^\n]*\n[^\n]*\n[^\n]*indentFirstLine: FORMAT_TEXT_VALUE\.indentFirstLine \}\), additionalProperties: false \}\),\n      contains: SEL_TEXT/);
  assert.match(cap, /alignment\? \(left \| center \| right \| justify\)/); assert.match(cap, /alignment-with-contains-unsupported/);
  assert.doesNotMatch(cap, /colour \/ highlight \/ alignment and every paragraph-level property are not part of this intent/);
});

test('round 3 surface: the tool description and the capability note say the alignment is read as the EFFECTIVE alignment (own, paragraph style or table style) and that an already-showing cell is SATISFIED with no write', () => {
  // R3b U8: the DOCX step schemas (and their descriptions) live in docx-write-contract.cjs; docx-write-tools.cjs re-exports them
  const src = require('node:fs').readFileSync(require.resolve('../../src/server/docx-write-contract.cjs'), 'utf8');
  const cap = require('node:fs').readFileSync(require.resolve('../../src/adapters/docx/capabilities.cjs'), 'utf8');
  assert.match(src, /alignment is read as the paragraph\\'s EFFECTIVE alignment \(own, paragraph style or table style\) -- a cell that already shows the requested alignment is SATISFIED with no write/);
  assert.match(cap, /alignment is read as the paragraph\\'s EFFECTIVE alignment \(own, paragraph style or table style, LIVE-measured\), so a cell that already shows the requested alignment is SATISFIED with no write/);
});
test('round 3 behaviour (by design): a plain paragraph whose read is left (no own jc) asked for left is SATISFIED, a style-centered one asked for left is APPLY -- the proof is the read alignment, not the stored jc', () => {
  const cl = (paras, a) => tct.classify(obsOf(paras).primary, opFor(paras, { alignment: a }));
  assert.equal(cl([para('cell one', { alignment: 'left' })], 'left').state, 'SATISFIED');
  assert.equal(cl([para('cell one', { alignment: 'center' })], 'left').state, 'APPLY');
});
