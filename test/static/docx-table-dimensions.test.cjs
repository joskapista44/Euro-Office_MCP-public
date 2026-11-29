'use strict';

/**
 * GH #450 U2 (offline): the `table-dimensions` family (src/adapters/docx/families/table-dimensions.cjs), intent `set_table_dimensions`.
 * plan / classify / resolve / verify against fabricated `normalizeInventory` observations (a table with the driver's per-table `dimensions`), and the generated command body run in
 * a vm against a minimal fake editor. LIVE evidence the design rests on (GH #450 U1 / U1b, prod DS word /7): cell.SetWidth('twips') stores tcW on that cell, the public SetHeight('atLeast')
 * stores the value with the hRule attribute omitted (= atLeast). GH #450 U2 (a)/(b), word /11 Bridge: hRule exact (docx.table.row.exactHeight.write/v1) and the stored tblGrid
 * reconciliation (docx.table.grid.sync.write/v1, AFTER the public per-cell tcW writes) are now reachable too, gated on that Bridge being proven on a runtime -- the family stays
 * PUBLIC API only (the two Bridge calls are opaque globals, never an internal model object).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const td = require('../../src/adapters/docx/families/table-dimensions.cjs');

const TW_PER_MM = 1440 / 25.4;
const ANCHOR = 'DIM r0c0';

/**
 * A 2-row table; row 0 is [A | B | C] (or [A+B merged | C] with `merged`), row 1 is [D | E | F]. `dims` overrides the raw driver dimensions; `widths` are the per-column widths the
 * cells carry (default: the creation grid, 1134 twips each). `grid` is the stored column grid (GH #450 U2 (b); defaults to the SAME array as `widths` -- a correctly grid-synced write).
 */
function tableOf({ widths = [1134, 1134, 1134], grid, merged = false, vmerge = false, heights = [null, null], layout = null, cellW, tableFormat = {}, dimensions } = {}) {
  const w = (cols) => ({ type: 'dxa', w: cols.reduce((a, c) => a + widths[c], 0) });
  const row0 = merged ? [{ width: cellW ? cellW(0, 0, w([0, 1])) : w([0, 1]) }, { width: cellW ? cellW(0, 2, w([2])) : w([2]) }]
    : [0, 1, 2].map(c => ({ width: cellW ? cellW(0, c, w([c])) : w([c]) }));
  const row1 = [0, 1, 2].map(c => ({ width: cellW ? cellW(1, c, w([c])) : w([c]) }));
  const dim = dimensions !== undefined ? dimensions : { rows: [{ height: heights[0], cells: row0 }, { height: heights[1], cells: row1 }], layout, grid: grid !== undefined ? grid : widths.slice() };
  const cell = text => ({ text, paragraphs: 1, simple: true, format: {} });
  const r0 = merged ? [cell(ANCHOR), cell('DIM r0c2')] : [cell(ANCHOR), cell('DIM r0c1'), cell('DIM r0c2')];
  const first = merged ? `<td colspan="2">${ANCHOR}</td><td>DIM r0c2</td>` : (vmerge ? `<td rowspan="2">${ANCHOR}</td><td>DIM r0c1</td><td>DIM r0c2</td>` : `<td>${ANCHOR}</td><td>DIM r0c1</td><td>DIM r0c2</td>`);
  const second = vmerge ? '<td>DIM r1c1</td><td>DIM r1c2</td>' : '<td>DIM r1c0</td><td>DIM r1c1</td><td>DIM r1c2</td>';
  return { rows: [r0, [cell('DIM r1c0'), cell('DIM r1c1'), cell('DIM r1c2')]], gridCalc: null, format: tableFormat, dimensions: dim, html: `<table><tr>${first}</tr><tr>${second}</tr></table>` };
}
function obsOf(opts = {}, extra = null) {
  const t = tableOf(opts);
  const tables = [{ rows: t.rows, gridCalc: t.gridCalc, format: t.format, dimensions: t.dimensions }];
  let html = t.html;
  if (extra) { tables.push({ rows: [[{ text: 'tbl2', paragraphs: 1, simple: true, format: {} }]], gridCalc: null, format: {}, dimensions: extra }); html += '<table><tr><td>tbl2</td></tr></table>'; }
  return { primary: normalizeInventory({ html, document: { tables, tableStyles: [] } }) };
}
const stepOf = (fields, table = { tableCell: { text: ANCHOR } }) => ({ intent: 'set_table_dimensions', table, ...fields });
const planOf = (fields, table) => td.plan(stepOf(fields, table), 0);
const opOf = fields => planOf(fields).operation;
const FULL = { rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }, { row: 1, height: 900, rule: 'atLeast' }], columnWidths: [2000, 3000, 4000], layout: 'fixed' };
/** the state a correct write leaves: cell widths 2000/3000/4000 everywhere, row heights as requested, layout fixed, the grid synced to the same widths (tableOf's own default) */
const DONE = (over = {}) => ({ widths: [2000, 3000, 4000], heights: [{ rule: 'atLeast', twips: 600 }, { rule: 'atLeast', twips: 900 }], layout: 'fixed', ...over });

// ---- plan -----------------------------------------------------------------------------------------

test('plan: accepts a cell locator (text | tableCell) and any of rowHeights / columnWidths / layout; the row list is sorted', () => {
  const p = planOf(FULL);
  assert.equal(p.ok, true, p.detail);
  assert.equal(p.operation.preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(p.operation.anchorText, ANCHOR); assert.equal(p.operation.tableAnchor, null);
  assert.equal(planOf({ layout: 'autofit' }, { text: ANCHOR }).ok, true);
  assert.equal(planOf({ layout: 'fixed' }, { tableCell: { text: ANCHOR, tableAnchor: 'DIM r1c1' } }).operation.tableAnchor, 'DIM r1c1');
  assert.deepEqual(opOf({ rowHeights: [{ row: 3, height: 10, rule: 'atLeast' }, { row: 1, height: 20, rule: 'atLeast' }] }).fields.rowHeights.map(h => h.row), [1, 3]);
});

test('plan: refuses a missing locator, no fields, an unknown field and a different intent -- named', () => {
  assert.equal(td.plan({ intent: 'set_table_dimensions', layout: 'fixed' }, 0).ok, false, 'no table');
  assert.equal(planOf({}).ok, false, 'no field');
  const unknown = planOf({ layout: 'fixed', width: 100 });
  assert.equal(unknown.ok, false); assert.match(unknown.detail, /field-unsupported/);
  assert.equal(td.plan({ intent: 'format_table', table: { text: ANCHOR }, layout: 'fixed' }, 0).ok, false);
});

test('plan: rowHeights -- exactly row/height/rule, row a non-negative integer, height a positive integer within the twips cap, rule atLeast (the only released rule), no row named twice', () => {
  for (const bad of [[], 'x', [{ row: 0, height: 600 }], [{ row: 0, height: 600, rule: 'auto' }], [{ row: -1, height: 600, rule: 'atLeast' }], [{ row: 0.5, height: 600, rule: 'atLeast' }],
    [{ row: 0, height: 0, rule: 'atLeast' }], [{ row: 0, height: 31681, rule: 'atLeast' }], [{ row: 0, height: 1.5, rule: 'atLeast' }], [{ row: 0, height: 600, rule: 'atLeast', extra: 1 }],
    [{ row: 0, height: 600, rule: 'atLeast' }, { row: 0, height: 700, rule: 'atLeast' }], [null]]) {
    assert.equal(planOf({ rowHeights: bad }).ok, false, JSON.stringify(bad));
  }
  assert.equal(planOf({ rowHeights: [{ row: 0, height: 31680, rule: 'atLeast' }] }).ok, true);
});

test('GH #450 U2 (a): plan: rule exact is now ACCEPTED at the planning stage -- the word /11 Bridge gate is checked later, at classify()/resolve(), not here', () => {
  const p = planOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }] });
  assert.equal(p.ok, true, JSON.stringify(p));
  assert.deepEqual(p.operation.fields.rowHeights, [{ row: 0, height: 600, rule: 'exact' }]);
  assert.deepEqual(td.ROW_RULES, ['atLeast', 'exact']);
});

test('plan: columnWidths -- a non-empty array of positive integer twips within the cap; layout fixed|autofit', () => {
  for (const bad of [[], 'x', [0], [-5, 100], [1.5], [31681], ['100'], null]) assert.equal(planOf({ columnWidths: bad }).ok, false, JSON.stringify(bad));
  assert.equal(planOf({ columnWidths: [1, 31680] }).ok, true);
  for (const bad of ['auto', 'Fixed', 1, null]) assert.equal(planOf({ layout: bad }).ok, false, String(bad));
});

// ---- classify / resolve -----------------------------------------------------------------------------

test('classify: APPLY on a fresh table; SATISFIED when every requested dimension already reads back', () => {
  const op = opOf(FULL);
  assert.equal(td.classify(obsOf().primary, op).state, 'APPLY');
  assert.equal(td.classify(obsOf(DONE()).primary, op).state, 'SATISFIED');
});

test('classify: APPLY when only SOME requested dimensions match (widths done, the layout / the heights not)', () => {
  assert.equal(td.classify(obsOf(DONE({ layout: null })).primary, opOf(FULL)).state, 'APPLY');
  assert.equal(td.classify(obsOf(DONE({ heights: [null, null] })).primary, opOf(FULL)).state, 'APPLY');
  assert.equal(td.classify(obsOf(DONE({ layout: null })).primary, opOf({ columnWidths: [2000, 3000, 4000] })).state, 'SATISFIED', 'the layout is not requested');
});

test('classify: a wrong rule or value on a requested row is not a match; +-1 twip is (the engine stores millimetres), +-2 is not', () => {
  const op = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] });
  assert.equal(td.classify(obsOf({ heights: [{ rule: 'exact', twips: 600 }, null] }).primary, op).state, 'APPLY', 'an existing exact row is rewritten as atLeast');
  assert.equal(td.classify(obsOf({ heights: [{ rule: 'atLeast', twips: 500 }, null] }).primary, op).state, 'APPLY');
  assert.equal(td.classify(obsOf({ heights: [{ rule: 'atLeast', twips: 601 }, null] }).primary, op).state, 'SATISFIED');
  assert.equal(td.classify(obsOf({ heights: [{ rule: 'atLeast', twips: 602 }, null] }).primary, op).state, 'APPLY');
});

test('classify: a MERGED cell must carry the SUM of the covered columns (2000+3000), not one column width', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  const sum = obsOf(DONE({ merged: true }));
  assert.equal(td.classify(sum.primary, op).state, 'SATISFIED');
  const oneColumn = obsOf(DONE({ merged: true, cellW: (r, c, w) => (r === 0 && c === 0 ? { type: 'dxa', w: 2000 } : w) }));
  assert.equal(td.classify(oneColumn.primary, op).state, 'APPLY');
});

test('classify: a cell width in another unit (pct / auto) is not a match -- APPLY writes it as twips', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  assert.equal(td.classify(obsOf(DONE({ cellW: (r, c, w) => (r === 1 && c === 1 ? { type: 'pct', w: 2500 } : w) })).primary, op).state, 'APPLY');
});

test('classify: layout -- fixed needs "fixed"; autofit is satisfied by "autofit" AND by an ABSENT tblLayout (the OOXML default)', () => {
  assert.equal(td.classify(obsOf({ layout: null }).primary, opOf({ layout: 'fixed' })).state, 'APPLY');
  assert.equal(td.classify(obsOf({ layout: 'fixed' }).primary, opOf({ layout: 'fixed' })).state, 'SATISFIED');
  assert.equal(td.classify(obsOf({ layout: null }).primary, opOf({ layout: 'autofit' })).state, 'SATISFIED');
  assert.equal(td.classify(obsOf({ layout: 'fixed' }).primary, opOf({ layout: 'autofit' })).state, 'APPLY');
});

test('classify: FAIL_CLOSED, named -- column count mismatch, row not found, irregular grid, table not found / ambiguous', () => {
  const mismatch = td.classify(obsOf().primary, opOf({ columnWidths: [2000, 3000] }));
  assert.equal(mismatch.state, 'FAIL_CLOSED'); assert.equal(mismatch.evidence.reason, 'table-column-count-mismatch');
  const noRow = td.classify(obsOf().primary, opOf({ rowHeights: [{ row: 5, height: 100, rule: 'atLeast' }] }));
  assert.equal(noRow.evidence.reason, 'table-row-not-found');
  const wd = { width: { type: 'dxa', w: 1 } };
  const irregular = { primary: normalizeInventory({ html: '<table><tr><td>A</td><td>B</td></tr><tr><td>C</td></tr></table>', document: { tables: [{ rows: [[{ text: 'A', paragraphs: 1, simple: true, format: {} }, { text: 'B', paragraphs: 1, simple: true, format: {} }], [{ text: 'C', paragraphs: 1, simple: true, format: {} }]], gridCalc: null, format: {}, dimensions: { rows: [{ height: null, cells: [wd, wd] }, { height: null, cells: [wd] }], layout: null } }], tableStyles: [] } }) };
  assert.equal(td.classify(irregular.primary, td.plan(stepOf({ columnWidths: [10, 20] }, { text: 'A' }), 0).operation).evidence.reason, 'table-dimensions-irregular-grid');
  assert.equal(td.classify(obsOf({ vmerge: true }).primary, opOf({ columnWidths: [2000, 3000, 4000] })).evidence.reason, 'table-dimensions-vertical-merge-unsupported');
  assert.equal(td.classify(obsOf({ vmerge: true }).primary, opOf({ layout: 'fixed' })).state, 'APPLY', 'a vertically merged table is fine for the axes that need no spans');
  const shape = obsOf({ dimensions: { rows: [{ height: null, cells: [wd] }, { height: null, cells: [wd, wd, wd] }], layout: null } });
  assert.equal(td.classify(shape.primary, opOf({ columnWidths: [2000, 3000, 4000] })).evidence.reason, 'table-dimensions-shape-mismatch');
  const missing = td.classify(obsOf().primary, td.plan(stepOf({ layout: 'fixed' }, { tableCell: { text: 'nowhere' } }), 0).operation);
  assert.equal(missing.state, 'FAIL_CLOSED');
});

test('classify: FAIL_CLOSED when the dimensions were not read (null / whole-table UNOBSERVABLE / malformed) -- never a guessed empty state', () => {
  assert.match(td.classify(obsOf({ dimensions: null }).primary, opOf(FULL)).evidence.reason, /table-dimensions-unread/);
  assert.match(td.classify(obsOf({ dimensions: 'UNOBSERVABLE:no-such-getter' }).primary, opOf(FULL)).evidence.reason, /table-dimensions-unobservable:UNOBSERVABLE:no-such-getter/);
  assert.match(td.classify(obsOf({ dimensions: { rows: 'x' } }).primary, opOf(FULL)).evidence.reason, /table-dimensions-malformed|table-dimensions-unobservable/);
});

test('classify: a REQUESTED axis that cannot be read blocks (named); an UNREQUESTED unreadable axis does not', () => {
  const rowUnreadable = obsOf(DONE({ heights: ['UNOBSERVABLE:row-pr-shape', null] }));
  const blocked = td.classify(rowUnreadable.primary, opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] }));
  assert.equal(blocked.state, 'FAIL_CLOSED'); assert.match(blocked.evidence.reason, /field-unobservable:rowHeights/);
  assert.equal(td.classify(rowUnreadable.primary, opOf({ columnWidths: [2000, 3000, 4000] })).state, 'SATISFIED', 'the row heights are not requested');
  const layoutUnreadable = obsOf(DONE({ layout: 'UNOBSERVABLE:no-tblPr' }));
  assert.match(td.classify(layoutUnreadable.primary, opOf({ layout: 'fixed' })).evidence.reason, /field-unobservable:layout/);
  const widthUnreadable = obsOf({ cellW: (r, c, w) => (r === 0 && c === 0 ? 'UNOBSERVABLE:cell-width-shape' : w) });
  assert.match(td.classify(widthUnreadable.primary, opOf({ columnWidths: [2000, 3000, 4000] })).evidence.reason, /field-unobservable:columnWidths/);
  // an UNOBSERVABLE read is never a match, even next to a match
  assert.notEqual(td.classify(obsOf(DONE({ heights: ['UNOBSERVABLE:x', null] })).primary, opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] })).state, 'SATISFIED');
});

test('classify: a blocked step is not recovered as SATISFIED without a baseline (op.recovery UNRESOLVED -> FAIL_CLOSED)', () => {
  const { UNRESOLVED } = require('../../src/adapters/docx/families/text.cjs');
  const c = td.classify(obsOf(DONE()).primary, { ...opOf(FULL), recovery: UNRESOLVED });
  assert.equal(c.state, 'FAIL_CLOSED'); assert.equal(c.evidence.reason, 'preservation-baseline-unavailable');
});

test('resolve / preDispatchCheck / lower: the target travels into the command meta', () => {
  const op = opOf(FULL);
  const r = td.resolve(obsOf().primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(td.preDispatchCheck(op, r.target), { ok: true });
  assert.equal(td.preDispatchCheck(op, { ...r.target, anchorText: 'other' }).ok, false);
  const l = td.lower(op, r.target);
  assert.equal(l.kind, 'callCommand');
  assert.deepEqual(l.meta.fields.columnWidths, [2000, 3000, 4000]);
  assert.deepEqual(l.meta.fields.rowHeights, [{ row: 0, height: 600, rule: 'atLeast' }, { row: 1, height: 900, rule: 'atLeast' }]);
  assert.equal(l.meta.fields.layout, 'fixed');
  const bad = td.resolve(obsOf().primary, op.selector, { operation: opOf({ columnWidths: [1, 2] }) });
  assert.equal(bad.ok, false); assert.equal(bad.ambiguity, 'TABLE_COLUMN_COUNT_MISMATCH');
  const unobs = td.resolve(obsOf(DONE({ layout: 'UNOBSERVABLE:no-tblPr' })).primary, op.selector, { operation: opOf({ layout: 'fixed' }) });
  assert.equal(unobs.ok, false); assert.match(unobs.ambiguity, /TABLE_DIMENSIONS_FIELD_UNOBSERVABLE:LAYOUT/);
});

// ---- verify ---------------------------------------------------------------------------------------------

test('verifyPrimitive: ok only when the dimensions did NOT match before and DO after', () => {
  const op = opOf(FULL);
  assert.equal(td.verifyPrimitive(op, obsOf(), obsOf(DONE())).ok, true);
  assert.equal(td.verifyPrimitive(op, obsOf(), obsOf()).ok, false, 'nothing changed');
  assert.equal(td.verifyPrimitive(op, obsOf(DONE()), obsOf(DONE())).ok, false, 'already matched before: no proof of THIS write');
});

// GH488 U8 (zero LIVE finding Re #ref): the real /11's set_table_dimensions columnWidths rounds
// (G2, tabledim ROUND2-4) report VERIFY_CANNOT_PROVE_TERMINAL_STATE even though the STORED file is
// correct -- the SAME "in-session read lags the write" class as G1, now on the product's own
// in-session dimensions reader. RED today: a FAIL carried no per-field expected-vs-observed
// evidence, only the raw dimensionsAfter dump the caller had to reconstruct the comparison from.
test('verifyPrimitive FAIL: evidence.fieldDiagnostics names WHICH cell/axis disagreed, expected vs in-session observed -- the exact shape of the live #ref symptom (stored correct, in-session read stale)', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  // "after" here simulates the LIVE symptom: the in-session read is UNCHANGED (still the creation
  // grid, 1134 each) even though the real stored file would already carry the new widths.
  const r = td.verifyPrimitive(op, obsOf(), obsOf());
  assert.equal(r.ok, false);
  const fd = r.evidence.fieldDiagnostics;
  assert.ok(fd, 'fieldDiagnostics must be present on a FAIL');
  assert.equal(fd.columnWidths.rows[0][0].expected, 2000);
  assert.equal(fd.columnWidths.rows[0][0].observed.w, 1134, 'the in-session value actually read, side by side with what was expected');
  assert.equal(fd.columnWidths.rows[0][0].matches, false);
  assert.equal(fd.columnWidths.rows[0][2].expected, 4000);
  assert.equal(fd.columnWidths.grid, null, 'gridSyncProven is false here (no internalGate on this fixture) -- the grid axis is not part of this request\'s contract, named as such, not silently omitted');
  // a PASSING field (row heights untouched by this columnWidths-only step) is out of scope for
  // fieldDiagnostics: only the REQUESTED fields are diagnosed, never a guess at unrequested ones.
  assert.equal(fd.rowHeights, undefined); assert.equal(fd.layout, undefined);
});
test('verifyPrimitive PASS: no fieldDiagnostics key at all -- the diagnostic is FAIL-only, never bloating the happy path', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  const r = td.verifyPrimitive(op, obsOf(), obsOf({ widths: [2000, 3000, 4000] }));
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.fieldDiagnostics, undefined);
});

test('verifyPreservation: PASSES for the requested change alone', () => {
  const v = td.verifyPreservation(opOf(FULL), obsOf(), obsOf(DONE()));
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('verifyPreservation FAILS: a row the step did NOT name changed its height (a one-row step keeps every other row)', () => {
  const op = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] });
  const ok = td.verifyPreservation(op, obsOf(), obsOf({ heights: [{ rule: 'atLeast', twips: 600 }, null] }));
  assert.equal(ok.ok, true, JSON.stringify(ok.evidence));
  const leak = td.verifyPreservation(op, obsOf(), obsOf({ heights: [{ rule: 'atLeast', twips: 600 }, { rule: 'atLeast', twips: 900 }] }));
  assert.equal(leak.ok, false); assert.ok(leak.evidence.changedOwnFields.includes('rowHeights.unnamed'));
});

test('verifyPreservation FAILS: a rowHeights-only step changed the cell widths / the layout (an unrequested axis)', () => {
  const op = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] });
  const base = { heights: [{ rule: 'atLeast', twips: 600 }, null] };
  assert.equal(td.verifyPreservation(op, obsOf(), obsOf({ ...base, widths: [2000, 3000, 4000] })).ok, false);
  const lay = td.verifyPreservation(op, obsOf(), obsOf({ ...base, layout: 'fixed' }));
  assert.equal(lay.ok, false); assert.ok(lay.evidence.changedOwnFields.includes('layout'));
});

test('verifyPreservation FAILS: a columnWidths-only step changed a row height or the layout', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  assert.equal(td.verifyPreservation(op, obsOf(), obsOf({ widths: [2000, 3000, 4000], heights: [{ rule: 'atLeast', twips: 600 }, null] })).ok, false);
  assert.equal(td.verifyPreservation(op, obsOf(), obsOf({ widths: [2000, 3000, 4000], layout: 'fixed' })).ok, false);
  assert.equal(td.verifyPreservation(op, obsOf(), obsOf({ widths: [2000, 3000, 4000] })).ok, true);
});

test('verifyPreservation FAILS: the span structure changed, the table-level format (incl. the table width) changed, ANOTHER table changed, the body changed', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  const after = { widths: [2000, 3000, 4000] };
  assert.equal(td.verifyPreservation(op, obsOf(), obsOf({ ...after, merged: true })).ok, false, 'spans');
  assert.equal(td.verifyPreservation(op, obsOf(), obsOf({ ...after, tableFormat: { width: { type: 'dxa', w: 9000 } } })).ok, false, 'table width');
  const other = { rows: [{ height: null, cells: [{ width: { type: 'dxa', w: 100 } }] }], layout: null };
  const otherAfter = { rows: [{ height: null, cells: [{ width: { type: 'dxa', w: 999 } }] }], layout: null };
  assert.equal(td.verifyPreservation(op, obsOf({}, other), obsOf(after, other)).ok, true, 'another table untouched');
  assert.equal(td.verifyPreservation(op, obsOf({}, other), obsOf(after, otherAfter)).ok, false, 'another table dimensions');
});

test('wholeTaskChecks: one named check, true only when the table holds every requested dimension', () => {
  const op = opOf(FULL);
  assert.equal(td.wholeTaskChecks(op, obsOf(DONE()))[0].ok, true);
  assert.equal(td.wholeTaskChecks(op, obsOf())[0].ok, false);
});

// ---- the inventory normalisation (shape-checked, never trusted) -----------------------------------------------

test('inventory: dimensions are frozen and shape-checked; a wrong shape is a NAMED UNOBSERVABLE, an absent field is null', () => {
  const inv = obsOf(DONE()).primary;
  const d = inv.document.tables[0].dimensions;
  assert.equal(Object.isFrozen(d), true); assert.equal(Object.isFrozen(d.rows[0].cells[0].width), true); assert.equal(Object.isFrozen(d.grid), true);
  assert.equal(d.layout, 'fixed'); assert.deepEqual(d.grid, [2000, 3000, 4000], 'GH #450 U2 (b): the stored grid is now read');
  const mal = obsOf({ dimensions: { rows: [{ height: { rule: 'weird', twips: 1 }, cells: [{ width: { type: 5 } }] }], layout: 'fancy', grid: ['x'] } }).primary.document.tables[0].dimensions;
  assert.equal(mal.rows[0].height, 'UNOBSERVABLE:row-height-malformed');
  assert.equal(mal.rows[0].cells[0].width, 'UNOBSERVABLE:cell-width-malformed'); assert.equal(mal.layout, 'UNOBSERVABLE:layout-malformed');
  assert.equal(mal.grid, 'UNOBSERVABLE:grid-malformed');
  assert.equal(obsOf({ dimensions: undefined }).primary.document.tables[0].dimensions !== undefined, true);
  assert.equal(obsOf({ dimensions: null }).primary.document.tables[0].dimensions, null);
  assert.equal(obsOf({ dimensions: 'UNOBSERVABLE:x' }).primary.document.tables[0].dimensions, 'UNOBSERVABLE:x');
  assert.equal(obsOf({ dimensions: [] }).primary.document.tables[0].dimensions, 'UNOBSERVABLE:dimensions-malformed');
  // GH #450 U2 (b): an absent grid (the driver did not read it) is null, a whole-table UNOBSERVABLE string is kept as-is, never defaulted or guessed
  assert.equal(obsOf({ dimensions: { rows: [{ height: null, cells: [{ width: null }] }], layout: null } }).primary.document.tables[0].dimensions.grid, null);
  assert.equal(obsOf({ dimensions: { rows: [{ height: null, cells: [{ width: null }] }], layout: null, grid: 'UNOBSERVABLE:no-such-getter' } }).primary.document.tables[0].dimensions.grid, 'UNOBSERVABLE:no-such-getter');
});

// ---- commandBody mechanism (vm.Script, a minimal fake editor) ------------------------------------------------

/** spans: the per-row cell spans the plan carries (default two rows of 3 single cells); the log records every write in order. The fake editor has NO internal model: any property that is
 * not part of the public builder surface throws, so a command that reaches for one fails the test. A default __eoGh450TableGridSyncWrite stub is always present (GH #450 U2 (b)), but a
 * commandBody only ever calls it when meta.bridgeTableGridSyncWrite is true -- an ungated columnWidths step never references it, so the default is inert there. `missing: 'gridSync'`
 * omits it, for the dedicated GATED test that needs to see it missing. */
function fakeEditor({ cellCounts = [3, 3], dup = false, missing = null } = {}) {
  const log = [];
  const strict = obj => new Proxy(obj, { get(t, k) { if (typeof k === 'symbol' || k in t) return t[k]; if (['then', 'toJSON'].includes(k)) return undefined; throw new Error(`non-public access: ${String(k)}`); } });
  const mkCell = (r, c) => strict({
    GetContent: () => ({ GetText: () => (r === 0 && c === 0 ? ANCHOR : `DIM r${r}c${c}`) }),
    ...(missing === 'SetWidth' ? {} : { SetWidth: (...a) => log.push(['SetWidth', r, c, ...a]) }),
  });
  const rows = cellCounts.map((n, r) => {
    const cells = Array.from({ length: n }, (_, c) => mkCell(r, c));
    return strict({ GetCellsCount: () => cells.length, GetCell: i => cells[i], ...(missing === 'SetHeight' ? {} : { SetHeight: (...a) => log.push(['SetHeight', r, ...a]) }) });
  });
  const table = strict({ GetRowsCount: () => rows.length, GetRow: i => rows[i], ...(missing === 'layout' ? {} : { SetTableLayout: v => log.push(['SetTableLayout', v]) }) });
  const other = { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => 1, GetCell: () => ({ GetContent: () => ({ GetText: () => (dup ? ANCHOR : 'unrelated') }) }) }) };
  return { ctx: { Api: { GetDocument: () => ({ GetAllTables: () => [table, other] }) },
    ...(missing === 'gridSync' ? {} : { __eoGh450TableGridSyncWrite: (...a) => { log.push(['GridSync', ...a]); return { ok: true }; } }) }, log };
}
const PLAIN_SPANS = [[1, 1, 1], [1, 1, 1]];
const metaOf = (fields, spans = PLAIN_SPANS) => { const op = opOf(fields); return td.lower(op, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields, spans }).meta; };
const run = (ctx, meta) => vm.runInNewContext(`(function(){ ${td.commandBody(meta)} })()`, ctx);

test('commandBody: compiles; widths write EVERY cell (the sum on a merged cell), row heights atLeast through the public setter, layout last -- and NO internal model object is touched', () => {
  const spans = [[2, 1], [1, 1, 1]];
  const meta = metaOf(FULL, spans);
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${td.commandBody(meta)} })`));
  const { ctx, log } = fakeEditor({ cellCounts: [2, 3] });
  run(ctx, meta);
  assert.deepEqual(log.filter(l => l[0] === 'SetWidth'), [
    ['SetWidth', 0, 0, 'twips', 5000], ['SetWidth', 0, 1, 'twips', 4000],
    ['SetWidth', 1, 0, 'twips', 2000], ['SetWidth', 1, 1, 'twips', 3000], ['SetWidth', 1, 2, 'twips', 4000],
  ]);
  assert.deepEqual(log.filter(l => l[0] === 'SetHeight'), [['SetHeight', 0, 'atLeast', 600], ['SetHeight', 1, 'atLeast', 900]]);
  assert.deepEqual(log.find(l => l[0] === 'SetTableLayout'), ['SetTableLayout', 'fixed']);
  // GH #450 U2 (b): FULL is built via the plain, UNGATED metaOf -- meta.bridgeTableGridSyncWrite is absent, so the grid-sync Bridge is never called here
  assert.equal(log.filter(l => l[0] === 'GridSync').length, 0);
  const order = log.map(l => l[0]);
  assert.ok(order.lastIndexOf('SetWidth') < order.indexOf('SetHeight') && order.lastIndexOf('SetHeight') < order.indexOf('SetTableLayout'));
});

test('commandBody: only the requested axes are written (a layout-only step makes no width / height call, and needs no spans)', () => {
  const { ctx, log } = fakeEditor();
  run(ctx, metaOf({ layout: 'autofit' }, null));
  assert.deepEqual(log, [['SetTableLayout', 'autofit']]);
  const b = fakeEditor();
  run(b.ctx, metaOf({ rowHeights: [{ row: 1, height: 300, rule: 'atLeast' }] }, null));
  assert.deepEqual(b.log, [['SetHeight', 1, 'atLeast', 300]]);
});

test('commandBody NEG: spans that do not match the live table (a row with another cell count, the wrong number of rows), an out-of-range row -- NOTHING is written', () => {
  const a = fakeEditor({ cellCounts: [4, 3] }); run(a.ctx, metaOf({ columnWidths: [1000, 2000, 3000] }));
  assert.deepEqual(a.log, [], 'a row with MORE cells than the plan (a partial write would leave the fourth)');
  const a2 = fakeEditor({ cellCounts: [3, 2] }); run(a2.ctx, metaOf({ columnWidths: [1000, 2000, 3000] }));
  assert.deepEqual(a2.log, [], 'a row with fewer cells than the plan');
  const b = fakeEditor({ cellCounts: [3, 3, 3] }); run(b.ctx, metaOf({ columnWidths: [1000, 2000, 3000] }));
  assert.deepEqual(b.log, [], 'row count differs from the plan');
  const c = fakeEditor(); run(c.ctx, metaOf({ rowHeights: [{ row: 7, height: 100, rule: 'atLeast' }] }));
  assert.deepEqual(c.log, []);
  const d = fakeEditor({ cellCounts: [2, 3] }); run(d.ctx, metaOf({ columnWidths: [1000, 2000, 3000] }, [[1, 1], [1, 1, 1]]));
  assert.deepEqual(d.log, [], 'a span sum that does not equal the column count');
  const e = fakeEditor(); run(e.ctx, metaOf({ columnWidths: [1000, 2000, 3000] }, null));
  assert.deepEqual(e.log, [], 'no spans in the meta');
});

test('commandBody NEG: a MISSING setter aborts the WHOLE command before ANY write (no partial write), for every axis', () => {
  for (const missing of ['SetWidth', 'SetHeight', 'layout']) {
    const { ctx, log } = fakeEditor({ missing });
    run(ctx, metaOf(FULL));
    assert.deepEqual(log, [], `missing ${missing}`);
  }
  // GH #450 U2 (b): 'gridSync' is NOT in the loop above -- FULL is UNGATED (plain metaOf), so meta.bridgeTableGridSyncWrite is absent and the missing function is never even checked;
  // see the DEDICATED gated test below for the case where it IS checked.
});

test('commandBody NEG: the table text is not unique / the anchor names no table / the anchored table is not unique -- no write', () => {
  const a = fakeEditor({ dup: true }); run(a.ctx, metaOf(FULL));
  assert.deepEqual(a.log, []);
  const b = fakeEditor(); run(b.ctx, { ...metaOf(FULL), anchorText: 'nowhere' });
  assert.deepEqual(b.log, []);
  const c = fakeEditor(); run(c.ctx, { ...metaOf(FULL), tableAnchor: 'nowhere' });
  assert.deepEqual(c.log, []);
});

test('commandBody: the layout setter is the first existing of SetTableLayout / SetLayout', () => {
  const log = [];
  const ed = fakeEditor();
  const table = ed.ctx.Api.GetDocument().GetAllTables()[0];
  const bare = { GetRowsCount: table.GetRowsCount, GetRow: table.GetRow, SetLayout: v => log.push(['SetLayout', v]) };
  ed.ctx.Api.GetDocument = () => ({ GetAllTables: () => [bare] });
  run(ed.ctx, metaOf({ layout: 'fixed' }, null));
  assert.deepEqual(log, [['SetLayout', 'fixed']]);
});

test('the source is PUBLIC API only: no internal model object (.Table / .Row / .Cell / SetTableGrid / Set_*) in the family or the driver read', () => {
  const fs = require('node:fs');
  const src = fs.readFileSync(require.resolve('../../src/adapters/docx/families/table-dimensions.cjs'), 'utf8').split('\n').filter(l => !/^\s*(\/\/|\*|\/\*)/.test(l)).join('\n');
  assert.equal(/\.(Table|Row|Cell)\b/.test(src), false);
  assert.equal(/SetTableGrid|GetGridSpan|Set_[A-Z]|TableGrid\b/.test(src), false);
  const drv = require('../../src/drivers/eurooffice/docx-driver.cjs').propertyQuery({ includeTableDimensions: true });
  const block = drv.slice(drv.indexOf('let dimRowBudget'), drv.indexOf('function tblDimensionsOf') + 600);
  assert.equal(/\.(Table|Row|Cell)\b|TableGrid|GetW\(/.test(block), false);
});

// ---- the opt-in dimensions read is requested ONLY for a task that carries a set_table_dimensions step ------------

test('observationRequestFor: a set_table_dimensions task asks for includeTableDimensions; every other task shape stays byte-identical (no live read option added)', () => {
  const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
  const withStep = docxAdapter.observationRequestFor({ steps: [stepOf({ layout: 'fixed' })] });
  assert.equal(withStep.live.includeTableDimensions, true);
  // every OTHER task shape adds no live read option; `enrichment` is the explicit 'NONE' every docx task carries (no package read), and a set_table_dimensions task needs no package read either
  assert.deepEqual(docxAdapter.observationRequestFor({ steps: [{ intent: 'format_table', table: { text: ANCHOR }, width: 100 }] }), { enrichment: 'NONE' });
  assert.deepEqual(docxAdapter.observationRequestFor({ steps: [] }), { enrichment: 'NONE' });
  assert.equal(withStep.enrichment, 'NONE');
  assert.equal(docxAdapter.observationRequestFor({ steps: [{ intent: 'rewrite_paragraph' }, stepOf({ layout: 'fixed' })] }).live.includeTableDimensions, true);
});

// ---- GH #450 U2 (a): 'exact' rowHeights -- the word /11 Bridge gate, lower() and commandBody ---------

const GATED = { runtime: { internalGate: { tableExactHeightWriteBridge: true } } };
const obsGated = (opts = {}) => ({ primary: normalizeInventory({ html: tableOf(opts).html, document: { tables: [{ rows: tableOf(opts).rows, gridCalc: null, format: tableOf(opts).format, dimensions: tableOf(opts).dimensions }], tableStyles: [] }, ...GATED, ...GATED }) });

test('GH #450 U2 (a): classify -- an exact rowHeights request FAIL_CLOSEDs, named, when the word /11 Bridge gate is not proven; an atLeast-only request never checks the gate', () => {
  const opExact = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }] });
  const notProven = td.classify(obsOf().primary, opExact);
  assert.equal(notProven.state, 'FAIL_CLOSED');
  assert.equal(notProven.evidence.reason, td.WRITE_GATE_REASON);
  // a document whose internalGate carries OTHER keys but not this one -- still refused, named
  const otherGate = normalizeInventory({ html: tableOf().html, document: { tables: [{ rows: tableOf().rows, gridCalc: null, format: {}, dimensions: tableOf().dimensions }], tableStyles: [] }, runtime: { internalGate: { numberingRemoveBridge: true } } });
  assert.equal(td.classify(otherGate, opExact).evidence.reason, td.WRITE_GATE_REASON);
  // atLeast-only: the gate is never consulted, so an UNPROVEN runtime still proceeds to the ordinary state-read (byte-identical to before this unit)
  const opAtLeast = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] });
  assert.equal(td.classify(obsOf().primary, opAtLeast).state, 'APPLY');
});

test('GH #450 U2 (a): classify -- once the gate is proven, an exact row behaves exactly like atLeast: APPLY on a fresh table, SATISFIED once the stored rule+twips match', () => {
  const opExact = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }] });
  assert.equal(td.classify(obsGated().primary, opExact).state, 'APPLY');
  const done = obsGated({ heights: [{ rule: 'exact', twips: 600 }, null] });
  assert.equal(td.classify(done.primary, opExact).state, 'SATISFIED');
  const wrongRule = obsGated({ heights: [{ rule: 'atLeast', twips: 600 }, null] });
  assert.equal(td.classify(wrongRule.primary, opExact).state, 'APPLY', 'an atLeast row at the same twips is NOT a match for an exact request');
});

test('GH #450 U2 (a): resolve -- the SAME gate check, named ambiguity, before any target-matching; hasExactRow is exported and reads op.fields.rowHeights only', () => {
  const opExact = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }] });
  const r = td.resolve(obsOf().primary, opExact.selector, { operation: opExact });
  assert.equal(r.ok, false); assert.equal(r.ambiguity, 'TABLE_EXACT_HEIGHT_WRITE_RUNTIME_NOT_PROVEN');
  const rGated = td.resolve(obsGated().primary, opExact.selector, { operation: opExact });
  assert.equal(rGated.ok, true, JSON.stringify(rGated));
  assert.equal(td.hasExactRow(opExact), true);
  assert.equal(td.hasExactRow(opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] })), false);
  assert.equal(td.hasExactRow(opOf({ layout: 'fixed' })), false, 'no rowHeights at all');
});

test('GH #450 U2 (a): lower -- meta.bridgeTableExactHeightWrite is true ONLY when at least one rowHeights entry is exact; an atLeast-only / columnWidths-only / layout-only step stays WITHOUT the flag', () => {
  const opExact = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }, { row: 1, height: 900, rule: 'atLeast' }] });
  const rExact = td.resolve(obsGated().primary, opExact.selector, { operation: opExact });
  assert.equal(td.lower(opExact, rExact.target).meta.bridgeTableExactHeightWrite, true);
  assert.equal(metaOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] }).bridgeTableExactHeightWrite, undefined);
  assert.equal(metaOf({ columnWidths: [1000, 2000, 3000] }).bridgeTableExactHeightWrite, undefined);
  assert.equal(metaOf({ layout: 'fixed' }).bridgeTableExactHeightWrite, undefined);
});

test('GH #450 U2 (a): commandBody -- a MIXED atLeast+exact step calls the public setter for the atLeast row and the Bridge function (with the matched table index) for the exact row; neither blocks the other', () => {
  const spans = PLAIN_SPANS;
  const op = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }, { row: 1, height: 900, rule: 'atLeast' }] });
  const meta = td.lower(op, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields, spans }).meta;
  assert.equal(meta.bridgeTableExactHeightWrite, true);
  const bridgeLog = [];
  const { ctx, log } = fakeEditor();
  ctx.__eoGh450TableExactHeightWrite = args => { bridgeLog.push(JSON.parse(JSON.stringify(args))); return { ok: true }; }; // cross-realm plain object (vm) -> plain object (this realm), the SAME discipline callRow/callGrid use elsewhere
  run(ctx, meta);
  assert.deepEqual(log.filter(l => l[0] === 'SetHeight'), [['SetHeight', 1, 'atLeast', 900]], 'only the atLeast row goes through the public setter');
  assert.deepEqual(bridgeLog, [{ table: 0, row: 0, heightTwips: 600 }], 'table is the 0-based doc.GetAllTables() index of the MATCHED table, not the hit index');
});

test('commandBody NEG: an exact row with the Bridge function absent aborts the WHOLE command (no partial write) -- the SAME "missing setter" discipline every other axis already uses', () => {
  const op = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }, { row: 1, height: 900, rule: 'atLeast' }] });
  const meta = td.lower(op, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields, spans: PLAIN_SPANS }).meta;
  const { ctx, log } = fakeEditor(); // __eoGh450TableExactHeightWrite left undefined on purpose
  run(ctx, meta);
  assert.deepEqual(log, [], 'the atLeast row is not written either -- atomic or nothing');
});

test('GH #450 U2 (a): verifyPrimitive / verifyPreservation treat an exact row exactly like atLeast (the read side already reports {rule, twips} for either)', () => {
  const op = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'exact' }] });
  const before = obsGated();
  const after = obsGated({ heights: [{ rule: 'exact', twips: 600 }, null] });
  assert.equal(td.verifyPrimitive(op, before, after).ok, true);
  const leak = obsGated({ heights: [{ rule: 'exact', twips: 600 }, { rule: 'atLeast', twips: 900 }] });
  assert.equal(td.verifyPreservation(op, before, after).ok, true);
  assert.equal(td.verifyPreservation(op, before, leak).ok, false, 'an unnamed row changed');
});

// ---- GH #450 U2 (b): columnWidths grid-sync -- a BEST-EFFORT upgrade, never a gate: the word /11 Bridge, the read-side grid, lower() and commandBody ---------

const GRID_GATED = { runtime: { internalGate: { tableGridSyncBridge: true } } };
const obsGridGated = (opts = {}) => ({ primary: normalizeInventory({ html: tableOf(opts).html, document: { tables: [{ rows: tableOf(opts).rows, gridCalc: null, format: tableOf(opts).format, dimensions: tableOf(opts).dimensions }], tableStyles: [] }, ...GRID_GATED }) });

test('GH #450 U2 (b): classify -- on an UNPROVEN runtime columnWidths behaves exactly as before this unit: SATISFIED once the cell widths match, even if the grid was never synced to them', () => {
  const opWidths = opOf({ columnWidths: [2000, 3000, 4000] });
  assert.equal(td.classify(obsOf().primary, opWidths).state, 'APPLY', 'a fresh table: the cell widths do not match yet');
  const cellsOnly = obsOf(DONE({ grid: [1134, 1134, 1134] })); // the cells were written, the grid was never synced -- the OLD, pre-U2(b) outcome
  assert.equal(td.classify(cellsOnly.primary, opWidths).state, 'SATISFIED', 'byte-identical to before this unit: the grid is not part of the check here');
  // a rowHeights/layout-only request is unaffected either way -- there is no gate check to skip or hit
  assert.equal(td.classify(obsOf().primary, opOf({ layout: 'fixed' })).state, 'APPLY');
});

test('GH #450 U2 (b): classify -- once the grid-sync gate is proven, columnWidths is SATISFIED only when BOTH the per-cell widths AND the stored grid match -- the upgrade, not a narrowing', () => {
  const opWidths = opOf({ columnWidths: [2000, 3000, 4000] });
  assert.equal(td.classify(obsGridGated().primary, opWidths).state, 'APPLY', 'a fresh table: neither axis matches yet');
  assert.equal(td.classify(obsGridGated(DONE()).primary, opWidths).state, 'SATISFIED');
  const gridStale = obsGridGated(DONE({ grid: [1134, 1134, 1134] }));
  assert.equal(td.classify(gridStale.primary, opWidths).state, 'APPLY', 'the cell widths are right but the grid was never synced to them -- unlike the unproven case above, this one DOES care');
  const widthsStale = obsGridGated({ widths: [1134, 1134, 1134], grid: [2000, 3000, 4000] });
  assert.equal(td.classify(widthsStale.primary, opWidths).state, 'APPLY', 'the grid matches but the cells were never written -- not trusted either');
});

// GH488 U5 (zero LIVE finding #ref, item 3): an unobservable grid on a PROVEN runtime used to
// FAIL_CLOSED, contradicting this family's own stated rule ("a BEST-EFFORT upgrade, never a
// gate" -- the file header). On the real /11 at the production host the stored cell widths were correct and the
// grid-sync write itself landed, but the grid readback alone could not be observed there, and
// that unobservability refused the WHOLE columnWidths request before it was even attempted.
test('GH #450 U2 (b): classify -- an UNOBSERVABLE grid never makes columnWidths unobservable (FAIL_CLOSED), proven or not; tcW alone still does', () => {
  const opWidths = opOf({ columnWidths: [2000, 3000, 4000] });
  const unreadGridUnproven = obsOf(DONE({ grid: 'UNOBSERVABLE:no-such-getter' }));
  assert.equal(td.classify(unreadGridUnproven.primary, opWidths).state, 'SATISFIED', 'unproven: an unreadable grid is irrelevant to this request');
  // RED: a proven runtime with matching tcW but an unreadable grid now falls through to
  // APPLY (best-effort retry), not FAIL_CLOSED -- the write is still attempted.
  const unreadGridProven = obsGridGated(DONE({ grid: 'UNOBSERVABLE:no-such-getter' }));
  assert.equal(td.classify(unreadGridProven.primary, opWidths).state, 'APPLY', 'proven, grid unreadable: best-effort, not a refusal');
  // tcW itself unobservable (independent of the grid) still refuses, named -- that axis is
  // untouched by this fix.
  const row0 = { height: null, cells: [{ width: 'UNOBSERVABLE:cell-width-shape' }, { width: { type: 'dxa', w: 3000 } }, { width: { type: 'dxa', w: 4000 } }] };
  const unreadCell = obsGridGated({ dimensions: { rows: [row0, { height: null, cells: [{ width: { type: 'dxa', w: 2000 } }, { width: { type: 'dxa', w: 3000 } }, { width: { type: 'dxa', w: 4000 } }] }], layout: null, grid: [2000, 3000, 4000] } });
  const blocked = td.classify(unreadCell.primary, opWidths);
  assert.equal(blocked.state, 'FAIL_CLOSED'); assert.match(blocked.evidence.reason, /field-unobservable:columnWidths/);
});

test('GH #450 U2 (b): resolve -- never refuses for the grid-sync gate (columnWidths is never named-ambiguity-blocked the way an exact rowHeights is); target.gridSyncProven mirrors whether THIS resolve() proved it, so lower() can decide the Bridge call without re-reading primary', () => {
  const opWidths = opOf({ columnWidths: [2000, 3000, 4000] });
  const r = td.resolve(obsOf().primary, opWidths.selector, { operation: opWidths });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.gridSyncProven, false);
  const rGated = td.resolve(obsGridGated().primary, opWidths.selector, { operation: opWidths });
  assert.equal(rGated.ok, true, JSON.stringify(rGated));
  assert.equal(rGated.target.gridSyncProven, true);
});

test('GH #450 U2 (b): lower -- meta.bridgeTableGridSyncWrite is true ONLY when THIS resolve() already proved the grid-sync gate; an UNGATED resolve, or no columnWidths at all, stays WITHOUT the flag', () => {
  const opWidths = opOf({ columnWidths: [1000, 2000, 3000] });
  const rUngated = td.resolve(obsOf().primary, opWidths.selector, { operation: opWidths });
  assert.equal(td.lower(opWidths, rUngated.target).meta.bridgeTableGridSyncWrite, undefined);
  const rGated = td.resolve(obsGridGated().primary, opWidths.selector, { operation: opWidths });
  assert.equal(td.lower(opWidths, rGated.target).meta.bridgeTableGridSyncWrite, true);
  // no columnWidths at all: never set, gated or not (metaOf below builds its target by hand, without gridSyncProven, so it only proves the "no columnWidths" half)
  assert.equal(metaOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] }).bridgeTableGridSyncWrite, undefined);
  assert.equal(metaOf({ layout: 'fixed' }).bridgeTableGridSyncWrite, undefined);
});

test('GH #450 U2 (b): commandBody -- an UNGATED columnWidths step never references the grid-sync Bridge at all (no function needed in the realm, no call made)', () => {
  const { ctx, log } = fakeEditor({ missing: 'gridSync' }); // the Bridge client is ABSENT from this realm on purpose
  run(ctx, metaOf({ columnWidths: [1000, 2000, 3000] })); // the default PLAIN_SPANS -- a columnWidths step needs real spans, unlike a layout-only one
  assert.deepEqual(log.map(l => l[0]), ['SetWidth', 'SetWidth', 'SetWidth', 'SetWidth', 'SetWidth', 'SetWidth'], 'both rows write normally -- byte-identical to before this unit');
});

test('GH #450 U2 (b): commandBody -- when THIS resolve() already proved the grid-sync gate, the Bridge call carries the matched table index and the SAME widths just written to every cell; it never blocks the per-cell writes', () => {
  const opWidths = opOf({ columnWidths: [2000, 3000, 4000] });
  const gated = obsGridGated({ merged: true }); // row 0 is [A+B merged | C] -- the SAME shape fakeEditor({cellCounts:[2,3]}) below reproduces
  const r = td.resolve(gated.primary, opWidths.selector, { operation: opWidths });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.gridSyncProven, true);
  const meta = td.lower(opWidths, r.target).meta;
  assert.equal(meta.bridgeTableGridSyncWrite, true);
  const bridgeLog = [];
  const { ctx, log } = fakeEditor({ cellCounts: [2, 3] });
  ctx.__eoGh450TableGridSyncWrite = args => { bridgeLog.push(JSON.parse(JSON.stringify(args))); return { ok: true }; }; // cross-realm plain object (vm) -> plain object (this realm), the SAME discipline the exact-height test above uses
  run(ctx, meta);
  assert.equal(log.filter(l => l[0] === 'SetWidth').length, 5, 'the per-cell writes still happen -- this call never blocks them');
  assert.deepEqual(bridgeLog, [{ table: 0, columnWidthsTwips: [2000, 3000, 4000] }], 'table is the 0-based doc.GetAllTables() index of the MATCHED table, not the hit index');
});

test('commandBody NEG: a GATED columnWidths step with the grid-sync Bridge function absent aborts the WHOLE command (no partial write) -- the SAME "missing setter" discipline every other axis already uses', () => {
  const op = opOf({ columnWidths: [1000, 2000, 3000], rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] });
  const r = td.resolve(obsGridGated().primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.gridSyncProven, true);
  const meta = td.lower(op, r.target).meta;
  assert.equal(meta.bridgeTableGridSyncWrite, true);
  const { ctx, log } = fakeEditor({ missing: 'gridSync' }); // __eoGh450TableGridSyncWrite left undefined on purpose, even though the meta flag calls for it
  run(ctx, meta);
  assert.deepEqual(log, [], 'the rowHeights row is not written either -- atomic or nothing, even for an unrelated axis');
});

test('GH #450 U2 (b): verifyPrimitive / verifyPreservation -- once the gate is proven, a columnWidths step is NOT satisfied until BOTH the cell widths AND the grid are synced; an unrequested columnWidths axis must leave the grid untouched too, gated or not', () => {
  const op = opOf({ columnWidths: [2000, 3000, 4000] });
  const before = obsGridGated();
  const gridOnly = obsGridGated({ widths: [1134, 1134, 1134], grid: [2000, 3000, 4000] }); // the grid was synced but the cells were not -- should not happen in practice, but verify does not trust it blindly
  assert.equal(td.verifyPrimitive(op, before, gridOnly).ok, false, 'the cell widths never changed');
  const after = obsGridGated({ widths: [2000, 3000, 4000] }); // columnWidths-only: heights/layout stay at their fixture defaults, unlike DONE()
  assert.equal(td.verifyPrimitive(op, before, after).ok, true);
  assert.equal(td.verifyPreservation(op, before, after).ok, true);
  // a rowHeights-only step must not leave the grid moved either -- the SAME preservation check cellWidths already gets; this axis is unconditional on the gate, since it is about an UNINTENDED side effect, not about requiring one
  const rowOp = opOf({ rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] });
  const rowBefore = obsOf();
  const gridLeak = obsOf({ heights: [{ rule: 'atLeast', twips: 600 }, null], grid: [9999, 9999, 9999] });
  const presv = td.verifyPreservation(rowOp, rowBefore, gridLeak);
  assert.equal(presv.ok, false); assert.ok(presv.evidence.changedOwnFields.includes('grid'));
});
