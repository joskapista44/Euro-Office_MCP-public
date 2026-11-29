'use strict';

/**
 * GH #434 v4 (LIVE-measured): the REAL `insert_table_row_before/after` / `delete_table_row`
 * commandBody (families/table-row.cjs) runs via vm against a fake document modeled on the
 * LIVE-measured engine shape: `row.GetCell(c)` returns a NEW wrapper object every call --
 * `t.GetRow(2).GetCell(0) === t.GetRow(2).GetCell(0)` is FALSE on the real engine. This is the
 * SAME class of defect GH #308's own vm test already names (`doc.GetElement(i)` returns a new
 * wrapper per call there); table-row.cjs's v3 add-path re-found the target row by comparing a
 * freshly-fetched `row.GetCell(c)` against the hit's own cell object, which this fake never
 * matches either -- exactly as it never matches on the real engine, which is how a LIVE run first
 * surfaced this (every row insert, with or without `cellTexts`, refused as `target-row-not-found`).
 *
 * The fake gives each cell wrapper a hidden, non-enumerable reference to its own underlying data
 * cell (never compared with `===` by the commandBody) so `AddRow`/`RemoveRow` can locate the
 * target row the way the real engine's own native call does: through its own handle, not a JS
 * object identity the script side never gets to keep.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const row = require('../../src/adapters/docx/families/table-row.cjs');

function fakeTable(rows) {
  // rows: array of array of strings. Each cell starts with exactly one paragraph.
  const data = rows.map(r => r.map(t => ({ paras: [{ text: t }] })));
  const mkPara = p => ({ AddText: t => { p.text += t; } });
  const mkContent = d => ({
    GetText: () => d.paras.map(p => p.text).join(''),
    GetElement: i => (d.paras[i] ? mkPara(d.paras[i]) : null),
    GetElementsCount: () => d.paras.length,
  });
  // A NEW wrapper every call -- the measured, identity-never-matches shape. `__cellData` is how
  // THIS FAKE's own AddRow/RemoveRow locate the row, not how the commandBody is allowed to.
  const mkCell = d => ({ __cellData: d, GetContent: () => mkContent(d) });
  const mkRow = r => ({ GetCellsCount: () => data[r].length, GetCell: c => mkCell(data[r][c]) });
  const rowOf = cell => data.findIndex(r => r.includes(cell.__cellData));
  return {
    GetRowsCount: () => data.length,
    GetRow: r => mkRow(r),
    AddRow: (cell, before) => {
      const ri = rowOf(cell);
      if (ri < 0) return false;
      const width = data[ri].length;
      data.splice(before ? ri : ri + 1, 0, Array.from({ length: width }, () => ({ paras: [{ text: '' }] })));
      return true;
    },
    RemoveRow: cell => {
      const ri = rowOf(cell);
      if (ri < 0) return false;
      data.splice(ri, 1);
      return true;
    },
    snapshot: () => data.map(r => r.map(c => c.paras.map(p => p.text).join(''))),
  };
}

function editor(tableRows) {
  const t = fakeTable(tableRows);
  const Api = { GetDocument: () => ({ GetAllTables: () => [t] }) };
  return { Api, t };
}

function run(tableRows, meta) {
  const e = editor(tableRows);
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${row.commandBody(meta)} })()`, sandbox);
  return { result, t: e.t };
}

const BASE = [['A r0c0', 'A r0c1'], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']];
const addMeta = (before, targetText, cellTexts = null) => ({ family: 'table', action: 'row', rowAction: 'add', before, targetText, tableAnchor: null, cellTexts });
const removeMeta = targetText => ({ family: 'table', action: 'row', rowAction: 'remove', before: null, targetText, tableAnchor: null, cellTexts: null });

test('GH #434 v4 LIVE reproduction: a PLAIN insert (no cellTexts) locates the target row and adds a blank row, on a fake where GetCell never returns the same wrapper twice', () => {
  const { result, t } = run(BASE, addMeta(false, 'A r1c0'));
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(t.snapshot(), [['A r0c0', 'A r0c1'], ['A r1c0', 'A r1c1'], ['', ''], ['A r2c0', 'A r2c1']]);
});

test('insert BEFORE the target lands directly above it', () => {
  const { result, t } = run(BASE, addMeta(true, 'A r1c0'));
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(t.snapshot(), [['A r0c0', 'A r0c1'], ['', ''], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']]);
});

test('insert AFTER with cellTexts fills the new row at the correct index (the v3 regression this fake also catches)', () => {
  const { result, t } = run(BASE, addMeta(false, 'A r0c0', ['X', 'Y']));
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.equal(result.newRi, 1);
  assert.deepEqual(t.snapshot(), [['A r0c0', 'A r0c1'], ['X', 'Y'], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']]);
});

test('insert BEFORE with cellTexts, a falsy entry keeps that one cell blank', () => {
  const { result, t } = run(BASE, addMeta(true, 'A r1c0', ['Left', '']));
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(t.snapshot(), [['A r0c0', 'A r0c1'], ['Left', ''], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']]);
});

test('delete_table_row removes exactly the target row, by the same single-scan lookup', () => {
  const { result, t } = run(BASE, removeMeta('A r1c0'));
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(t.snapshot(), [['A r0c0', 'A r0c1'], ['A r2c0', 'A r2c1']]);
});

test('NEG: the target text is not unique -> refused before any AddRow/RemoveRow call', () => {
  const { result, t } = run([['A r0c0', 'A r0c1'], ['A r0c0', 'A r0c1']], addMeta(false, 'A r0c0'));
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'target-identity');
  assert.deepEqual(t.snapshot(), [['A r0c0', 'A r0c1'], ['A r0c0', 'A r0c1']], 'nothing moved');
});

test('NEG: the target text is absent -> refused, nothing moved', () => {
  const { result, t } = run(BASE, addMeta(false, 'nowhere'));
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'target-identity');
  assert.deepEqual(t.snapshot(), BASE);
});

test('RED CONTROL: GH #434 v3\'s own identity re-scan (row.GetCell(c) === the hit\'s cell) never finds the row on this measured wrapper shape', () => {
  const e = editor(BASE);
  const v3Body = `
try {
  const textOf = cell => cell.GetContent().GetText();
  const t = Api.GetDocument().GetAllTables()[0];
  const hits = [];
  for (let r = 0; r < t.GetRowsCount(); r += 1) { const row = t.GetRow(r); for (let c = 0; c < row.GetCellsCount(); c += 1) { const cell = row.GetCell(c); if (textOf(cell) === 'A r1c0') hits.push({ t, cell }); } }
  if (hits.length !== 1) return { ok: false, stage: 'target-identity', count: hits.length };
  let ri = -1;
  for (let r = 0; r < t.GetRowsCount() && ri < 0; r += 1) { const row = t.GetRow(r); for (let c = 0; c < row.GetCellsCount(); c += 1) if (row.GetCell(c) === hits[0].cell) { ri = r; break; } }
  if (ri < 0) return { ok: false, stage: 'target-row-not-found' };
  t.AddRow(hits[0].cell, false);
  return { ok: true };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`;
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${v3Body} })()`, sandbox);
  assert.equal(result.ok, false);
  assert.equal(result.stage, 'target-row-not-found', 'the identity re-scan this fake is built to catch -- the GH #434 v3 shape, fixed in v4');
  assert.deepEqual(e.t.snapshot(), BASE, 'AddRow was never reached');
});
