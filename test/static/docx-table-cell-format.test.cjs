'use strict';

/**
 * GH #451 U2 (offline): the `table-cell-format` family (src/adapters/docx/families/table-cell-format.cjs), intent `format_table_cell`.
 * plan / classify / resolve / verify against fabricated `normalizeInventory` observations (a table with a per-cell `cellFormat`, the shape the driver
 * reads from cell.ToJSON(), LIVE-measured GH #451 U1b), and the generated command body run in a vm against a minimal fake editor.
 * LIVE evidence this design rests on (GH #451 U1 / U1b, prod DS /10): the 6-argument border + margin setters live on Api.CreateTableCellPr() and reach the cell
 * through cell.SetCellPr(pr); SetShd is a direct cell call; a later SetCellPr/SetShd MERGES with the earlier tcPr (it never erases it), so the command writes ONLY
 * the requested fields.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const tcf = require('../../src/adapters/docx/families/table-cell-format.cjs');

const RED = { auto: false, r: 204, g: 0, b: 0 };
const GREEN = { auto: false, r: 0, g: 153, b: 76 };
const BARE = () => ({ borders: { top: null, bottom: null, left: null, right: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
const withFmt = (over = {}) => ({ ...BARE(), ...over, borders: { ...BARE().borders, ...(over.borders || {}) }, margins: { ...BARE().margins, ...(over.margins || {}) } });
const TARGET = 'FMT target'; const OTHER = 'FMT other'; const OTHER2 = 'FMT other2';

/** one table, 1 row x 3 cells: OTHER | TARGET | OTHER2; `fmts` = { text: cellFormat } (default BARE). */
function obsOf(fmts = {}, { tableFormat = {}, extraTable = null } = {}) {
  const cell = text => ({ text, paragraphs: 1, simple: true, format: {}, cellFormat: fmts[text] || BARE() });
  const tables = [{ rows: [[cell(OTHER), cell(TARGET), cell(OTHER2)]], gridCalc: null, format: tableFormat }];
  let html = `<table><tr><td>${OTHER}</td><td>${TARGET}</td><td>${OTHER2}</td></tr></table>`;
  if (extraTable) { tables.push({ rows: [[{ text: 'tbl2', paragraphs: 1, simple: true, format: {}, cellFormat: extraTable }]], gridCalc: null, format: {} }); html += '<table><tr><td>tbl2</td></tr></table>'; }
  return { primary: normalizeInventory({ html, document: { tables, tableStyles: [] } }) };
}
const stepOf = (fields, sel = { tableCell: { text: TARGET } }) => ({ intent: 'format_table_cell', selector: sel, ...fields });
const planOf = (fields, sel) => tcf.plan(stepOf(fields, sel), 0);
const opOf = fields => planOf(fields).operation;
const FULL = { borders: { top: { style: 'single', size: 8, color: '#CC0000' }, left: { style: 'none' } }, shading: '#00994C', margins: { top: 120, right: 120, bottom: 120, left: 120 } };
const DONE = withFmt({
  borders: { top: { value: 'single', sz: 8, color: RED }, left: { value: 'none', sz: 0, color: { auto: true, r: 0, g: 0, b: 0 } } },
  shading: { val: 'clear', fill: GREEN },
  margins: { top: { type: 'dxa', w: 120 }, right: { type: 'dxa', w: 120 }, bottom: { type: 'dxa', w: 120 }, left: { type: 'dxa', w: 120 } },
});

// ---- plan -----------------------------------------------------------------------------------------

test('plan: accepts a cell selector (tableCell { text [, tableAnchor] }) and any of borders / shading / margins', () => {
  const p = planOf(FULL);
  assert.equal(p.ok, true, p.detail);
  assert.equal(p.operation.preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(p.operation.anchorText, TARGET);
  assert.equal(p.operation.tableAnchor, null);
  assert.equal(planOf({ shading: '#112233' }, { tableCell: { text: TARGET, tableAnchor: OTHER } }).operation.tableAnchor, OTHER);
  assert.deepEqual(p.operation.fields.shading, { r: 0, g: 153, b: 76 });
  assert.deepEqual(p.operation.fields.borders.top, { style: 'single', size: 8, r: 204, g: 0, b: 0 });
  assert.deepEqual(p.operation.fields.borders.left, { style: 'none' });
});

test('plan: refuses a missing/other selector shape, no fields and an unknown field -- named', () => {
  assert.equal(tcf.plan({ intent: 'format_table_cell', shading: '#112233' }, 0).ok, false, 'no selector');
  assert.equal(planOf({ shading: '#112233' }, { text: TARGET }).ok, false, 'a bare { text } selector is not the cell form');
  assert.equal(planOf({}).ok, false, 'no field');
  const unknown = planOf({ shading: '#112233', width: 100 });
  assert.equal(unknown.ok, false); assert.match(unknown.detail, /field-unsupported/);
  assert.equal(tcf.plan({ intent: 'format_table', selector: { tableCell: { text: TARGET } }, shading: '#112233' }, 0).ok, false, 'a different intent');
});

test('plan: borders -- only the four cell edges; single needs style+size+color; none must not carry size/color; size a positive integer (eighths); colour #RRGGBB', () => {
  for (const bad of [
    { insideH: { style: 'single', size: 4, color: '#112233' } }, {},
    { top: { style: 'single', color: '#112233' } }, { top: { style: 'single', size: 4 } },
    { top: { style: 'none', size: 4 } }, { top: { style: 'none', color: '#112233' } },
    { top: { style: 'double', size: 4, color: '#112233' } }, { top: { style: 'single', size: 0, color: '#112233' } },
    { top: { style: 'single', size: 1.5, color: '#112233' } }, { top: { style: 'single', size: 4, color: '112233' } },
    { top: { style: 'single', size: 4, color: '#ref' } }, { top: 'single' }, 'x',
  ]) assert.equal(planOf({ borders: bad }).ok, false, JSON.stringify(bad));
  assert.equal(planOf({ borders: { top: { style: 'single', size: 4, color: '#aabbcc' }, bottom: { style: 'none' } } }).ok, true);
});

test('plan: shading #RRGGBB only; margins ALL FOUR edges, non-negative integer twips (the measured shape)', () => {
  for (const bad of ['112233', '#ref', 5, null]) assert.equal(planOf({ shading: bad }).ok, false, String(bad));
  const four = { top: 1, right: 2, bottom: 3, left: 4 };
  assert.equal(planOf({ margins: four }).ok, true);
  assert.equal(planOf({ margins: { top: 1 } }).ok, true); assert.equal(planOf({ margins: { left: 0, bottom: 5 } }).ok, true);
  for (const bad of [{}, { ...four, left: -1 }, { ...four, left: 1.5 }, { ...four, extra: 1 }, [], 7]) assert.equal(planOf({ margins: bad }).ok, false, JSON.stringify(bad));
});

// ---- classify / resolve -----------------------------------------------------------------------------

test('classify: APPLY on a bare cell; SATISFIED when every requested field already reads back', () => {
  const op = opOf(FULL);
  assert.equal(tcf.classify(obsOf().primary, op).state, 'APPLY');
  assert.equal(tcf.classify(obsOf({ [TARGET]: DONE }).primary, op).state, 'SATISFIED');
});

test('classify: APPLY when only SOME requested fields match (borders done, shading missing)', () => {
  const partial = withFmt({ borders: DONE.borders, margins: DONE.margins });
  assert.equal(tcf.classify(obsOf({ [TARGET]: partial }).primary, opOf(FULL)).state, 'APPLY');
});

test('classify: a WRONG value on a requested edge is not a match (size / colour)', () => {
  const wrongSize = withFmt({ ...DONE, borders: { ...DONE.borders, top: { value: 'single', sz: 4, color: RED } } });
  const wrongColor = withFmt({ ...DONE, borders: { ...DONE.borders, top: { value: 'single', sz: 8, color: GREEN } } });
  for (const f of [wrongSize, wrongColor]) assert.equal(tcf.classify(obsOf({ [TARGET]: f }).primary, opOf(FULL)).state, 'APPLY');
});

test('classify: FAIL_CLOSED, named -- the cell is not found / is ambiguous (text identity), never guessed', () => {
  const missing = tcf.classify(obsOf().primary, tcf.plan(stepOf({ shading: '#112233' }, { tableCell: { text: 'nowhere' } }), 0).operation);
  assert.equal(missing.state, 'FAIL_CLOSED'); assert.equal(missing.evidence.reason, 'table-cell-not-found');
  const dup = normalizeInventory({ html: '<table><tr><td>dup</td><td>dup</td></tr></table>', document: { tables: [{ rows: [[{ text: 'dup', paragraphs: 1, simple: true, format: {}, cellFormat: BARE() }, { text: 'dup', paragraphs: 1, simple: true, format: {}, cellFormat: BARE() }]], gridCalc: null, format: {} }], tableStyles: [] } });
  const amb = tcf.classify(dup, tcf.plan(stepOf({ shading: '#112233' }, { tableCell: { text: 'dup' } }), 0).operation);
  assert.equal(amb.state, 'FAIL_CLOSED'); assert.equal(amb.evidence.reason, 'table-cell-ambiguous');
});

test('classify: FAIL_CLOSED, named -- the cell format cannot be read (whole-cell UNOBSERVABLE), or a REQUESTED field cannot; an unrequested unreadable field does not block', () => {
  const op = opOf({ shading: '#00994C' });
  const whole = tcf.classify(obsOf({ [TARGET]: 'UNOBSERVABLE:cell-format-cap' }).primary, op);
  assert.equal(whole.state, 'FAIL_CLOSED'); assert.match(whole.evidence.reason, /table-cell-format-unobservable/);
  const field = tcf.classify(obsOf({ [TARGET]: withFmt({ shading: 'UNOBSERVABLE:boom' }) }).primary, op);
  assert.equal(field.state, 'FAIL_CLOSED'); assert.match(field.evidence.reason, /table-cell-format-field-unobservable:shading/);
  const unrelated = tcf.classify(obsOf({ [TARGET]: withFmt({ margins: { top: 'UNOBSERVABLE:boom' } }) }).primary, op);
  assert.equal(unrelated.state, 'APPLY');
});

test('classify: FAIL_CLOSED, named -- a nested table cell is out of the measured scope', () => {
  const html = '<table><tr><td>outer<table><tr><td>inner</td></tr></table></td></tr></table>';
  const inner = { rows: [[{ text: 'inner', paragraphs: 1, simple: true, format: {}, cellFormat: BARE() }]] };
  const primary = normalizeInventory({ html, document: { tables: [{ rows: [[{ text: 'outer inner', paragraphs: 1, simple: true, format: {}, cellFormat: BARE(), nestedTables: [inner] }]], gridCalc: null, format: {} }], tableStyles: [] } });
  const c = tcf.classify(primary, tcf.plan(stepOf({ shading: '#112233' }, { tableCell: { text: 'inner' } }), 0).operation);
  assert.equal(c.state, 'FAIL_CLOSED');
});

// ---- verify ---------------------------------------------------------------------------------------

test('verifyPrimitive: ok -- the requested fields did not read back before and do now; FAILS when nothing changed or a value is wrong', () => {
  const op = opOf(FULL);
  assert.equal(tcf.verifyPrimitive(op, obsOf(), obsOf({ [TARGET]: DONE })).ok, true);
  assert.equal(tcf.verifyPrimitive(op, obsOf(), obsOf()).ok, false, 'nothing changed');
  const wrong = withFmt({ ...DONE, shading: { val: 'clear', fill: RED } });
  assert.equal(tcf.verifyPrimitive(op, obsOf(), obsOf({ [TARGET]: wrong })).ok, false, 'wrong shading');
});

test('verifyPreservation: ok -- only the target cell changed; the neighbours, the table-level format and the other tables are untouched', () => {
  const op = opOf(FULL);
  const v = tcf.verifyPreservation(op, obsOf({}, { extraTable: BARE() }), obsOf({ [TARGET]: DONE }, { extraTable: BARE() }));
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('verifyPreservation FAILS: a NEIGHBOUR cell changed', () => {
  const op = opOf(FULL);
  const v = tcf.verifyPreservation(op, obsOf(), obsOf({ [TARGET]: DONE, [OTHER]: withFmt({ shading: { val: 'clear', fill: GREEN } }) }));
  assert.equal(v.ok, false);
});

test('verifyPreservation FAILS: the TABLE-level format changed', () => {
  const op = opOf(FULL);
  const v = tcf.verifyPreservation(op, obsOf(), obsOf({ [TARGET]: DONE }, { tableFormat: { shading: { val: 'clear', fill: { r: 1, g: 2, b: 3 } } } }));
  assert.equal(v.ok, false);
});

test('verifyPreservation FAILS: a NON-requested field of the target cell changed (a shading-only step must leave borders / margins alone)', () => {
  const op = opOf({ shading: '#00994C' });
  const v = tcf.verifyPreservation(op, obsOf(), obsOf({ [TARGET]: withFmt({ shading: DONE.shading, borders: DONE.borders }) }));
  assert.equal(v.ok, false);
  assert.ok(v.evidence.changedOwnFields.includes('borders'));
});

test('verifyPreservation FAILS: ANOTHER table\'s cell format changed', () => {
  const op = opOf(FULL);
  const v = tcf.verifyPreservation(op, obsOf({}, { extraTable: BARE() }), obsOf({ [TARGET]: DONE }, { extraTable: withFmt({ shading: DONE.shading }) }));
  assert.equal(v.ok, false);
});

test('wholeTaskChecks: one named check, true only when the cell holds every requested field', () => {
  const op = opOf(FULL);
  assert.equal(tcf.wholeTaskChecks(op, obsOf({ [TARGET]: DONE }))[0].ok, true);
  assert.equal(tcf.wholeTaskChecks(op, obsOf())[0].ok, false);
});

test('resolve / preDispatchCheck / lower: the target travels into the command meta (colours already split into raw r/g/b)', () => {
  const op = opOf(FULL);
  const r = tcf.resolve(obsOf().primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(tcf.preDispatchCheck(op, r.target), { ok: true });
  assert.equal(tcf.preDispatchCheck(op, { ...r.target, anchorText: 'other' }).ok, false);
  const l = tcf.lower(op, r.target);
  assert.equal(l.kind, 'callCommand');
  assert.deepEqual(l.meta.fields.shading, { r: 0, g: 153, b: 76 });
  assert.deepEqual(l.meta.fields.borders.left, { style: 'none' });
});

// ---- commandBody mechanism (vm.Script, a minimal fake editor) ------------------------------------------

function fakeEditor({ dupText = false, missingSetter = null, noSetShd = false, tcMar = null, noToJSON = false } = {}) {
  const log = [];
  const state = { tcMar: tcMar ? { ...tcMar } : null };
  // the MEASURED trap (GH #451 U2 LIVE): SetCellPr with a tcMar REPLACES the cell's whole tcMar (a partial one drops the unnamed edges)
  const mkCell = text => ({ _text: text, GetContent: () => ({ GetText: () => text }), ...(noSetShd ? {} : { SetShd: (...a) => log.push(['SetShd', text, ...a]) }),
    ...(text === TARGET && !noToJSON ? { ToJSON: () => JSON.stringify({ type: 'tableCellPr', ...(state.tcMar ? { tcMar: Object.fromEntries(Object.entries(state.tcMar).map(([e, w]) => [e, { type: 'dxa', w }])) } : {}) }) } : {}),
    SetCellPr: pr => { log.push(['SetCellPr', text, JSON.stringify(pr.calls)]); const mar = pr.calls.filter(c => c[0].startsWith('SetCellMargin')); if (text === TARGET && mar.length) state.tcMar = Object.fromEntries(mar.map(c => [c[0].slice('SetCellMargin'.length).toLowerCase(), c[1]])); } });
  const cells = [mkCell(OTHER), mkCell(TARGET), mkCell(dupText ? TARGET : OTHER2)];
  const table = { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => cells.length, GetCell: i => cells[i] }) };
  const doc = { GetAllTables: () => [table] };
  const Api = {
    GetDocument: () => doc,
    CreateTableCellPr: () => {
      const pr = { calls: [] };
      for (const n of ['Top', 'Bottom', 'Left', 'Right']) {
        if (missingSetter !== `SetCellBorder${n}`) pr[`SetCellBorder${n}`] = (...a) => pr.calls.push([`SetCellBorder${n}`, ...a]);
        if (missingSetter !== `SetCellMargin${n}`) pr[`SetCellMargin${n}`] = (...a) => pr.calls.push([`SetCellMargin${n}`, ...a]);
      }
      return pr;
    },
  };
  return { ctx: { Api }, log, state };
}
const metaOf = fields => { const op = opOf(fields); return tcf.lower(op, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields }).meta; };
const run = (ctx, meta) => vm.runInNewContext(`(function(){ ${tcf.commandBody(meta)} })()`, ctx);

test('commandBody: borders + margins go through ApiTableCellPr and ONE cell.SetCellPr; shading through cell.SetShd -- only the requested fields', () => {
  const meta = metaOf(FULL);
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${tcf.commandBody(meta)} })`));
  const { ctx, log } = fakeEditor();
  run(ctx, meta);
  const setCellPr = log.filter(l => l[0] === 'SetCellPr');
  assert.equal(setCellPr.length, 1, 'ONE SetCellPr call');
  assert.equal(setCellPr[0][1], TARGET);
  const calls = JSON.parse(setCellPr[0][2]);
  assert.deepEqual(calls.filter(c => c[0].startsWith('SetCellBorder')), [['SetCellBorderTop', 'single', 8, 0, 204, 0, 0], ['SetCellBorderLeft', 'none', 0, 0, 0, 0, 0]]);
  assert.deepEqual(calls.filter(c => c[0].startsWith('SetCellMargin')).map(c => [c[0], c[1]]).sort(), [['SetCellMarginBottom', 120], ['SetCellMarginLeft', 120], ['SetCellMarginRight', 120], ['SetCellMarginTop', 120]]);
  assert.deepEqual(log.filter(l => l[0] === 'SetShd'), [['SetShd', TARGET, 'clear', 0, 153, 76]]);
});

test('commandBody: a shading-only step makes NO SetCellPr call (nothing else is touched)', () => {
  const { ctx, log } = fakeEditor();
  run(ctx, metaOf({ shading: '#00994C' }));
  assert.deepEqual(log.map(l => l[0]), ['SetShd']);
});

test('commandBody NEG: the cell text is not unique in the document -- no write', () => {
  const { ctx, log } = fakeEditor({ dupText: true });
  run(ctx, metaOf(FULL));
  assert.deepEqual(log, []);
});

test('commandBody NEG: a MISSING setter aborts the WHOLE command before ANY write (no partial write)', () => {
  const { ctx, log } = fakeEditor({ missingSetter: 'SetCellMarginRight' });
  run(ctx, metaOf(FULL));
  assert.deepEqual(log, []);
});

test('commandBody NEG: no cell with the target text -- no write', () => {
  const { ctx, log } = fakeEditor();
  const meta = { ...metaOf(FULL), anchorText: 'nowhere' };
  run(ctx, meta);
  assert.deepEqual(log, []);
});

test('commandBody NEG: cell.SetShd is missing while borders/margins are requested -- NOTHING is written (no borders-only partial write)', () => {
  const { ctx, log } = fakeEditor({ noSetShd: true });
  run(ctx, metaOf(FULL));
  assert.deepEqual(log, []);
});

test('commandBody RED/GREEN: margins {top} on a cell that already has four margins KEEPS the other three (the tcMar replace trap) -- the step order 4 margins, then {top}', () => {
  const { ctx, log, state } = fakeEditor({ tcMar: { top: 40, right: 50, bottom: 60, left: 70 } });
  run(ctx, metaOf({ margins: { top: 90 } }));
  assert.equal(log.filter(l => l[0] === 'SetCellPr').length, 1);
  assert.deepEqual(state.tcMar, { top: 90, right: 50, bottom: 60, left: 70 });
});

test('commandBody: a partial margin step on a cell with NO tcMar writes only the named edge (nothing to preserve)', () => {
  const { ctx, state } = fakeEditor({ tcMar: null });
  run(ctx, metaOf({ margins: { top: 90 } }));
  assert.deepEqual(state.tcMar, { top: 90 });
});

test('commandBody NEG: a partial margin step with an UNREADABLE cell (no ToJSON) or a non-dxa current edge writes NOTHING; four named edges need no read', () => {
  const a = fakeEditor({ noToJSON: true }); run(a.ctx, metaOf({ margins: { top: 90 } }));
  assert.equal(a.log.filter(l => l[0] === 'SetCellPr').length, 0);
  const b = fakeEditor({ tcMar: { top: 40 } });
  b.state.tcMar = null; // no current value is not an error, a malformed one is: model it by a ToJSON that returns a pct edge
  const c = fakeEditor({}); const cell = c.ctx.Api.GetDocument().GetAllTables()[0].GetRow(0).GetCell(1);
  cell.ToJSON = () => JSON.stringify({ tcMar: { right: { type: 'pct', w: 5 } } });
  run(c.ctx, metaOf({ margins: { top: 90 } }));
  assert.equal(c.log.filter(l => l[0] === 'SetCellPr').length, 0);
  const d = fakeEditor({ noToJSON: true }); run(d.ctx, metaOf({ margins: { top: 1, right: 2, bottom: 3, left: 4 } }));
  assert.equal(d.log.filter(l => l[0] === 'SetCellPr').length, 1);
});
