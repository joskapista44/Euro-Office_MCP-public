'use strict';

/**
 * GH #509: set_hyperlink on a RANGE = the same link on EVERY cell, planned as one single-cell operation per cell (the already proven one-cell path).
 * Offline: the planner (operations, ids, ceiling), the executor through the fake driver (every cell gets the link, values unchanged, a neighbour and
 * another link untouched, a retry is SATISFIED with 0 commands), and the refusal of a range that holds a formula / blank cell BEFORE any write.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const W = require('../../src/server/write-tools.cjs');
const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { xlsxAdapter, planOperations, liveScope } = require('../../src/adapters/xlsx/adapter.cjs');
const fam = require('../../src/adapters/xlsx/families/hyperlinks-write.cjs');
const { createStore, createFakeXlsxDriver } = require('../fakes/fake-xlsx-driver.cjs');
const { req } = require('../fakes/write-wiring.cjs');

const OTHER = { ref: 'F9', address: 'https://older.example/', location: null, tooltip: null, kind: 'external' };
const ADDR = 'https://example.com/range';
const grid = () => {
  const cells = {};
  for (const col of ['A', 'B', 'C', 'D', 'E']) for (let r = 1; r <= 7; r += 1) cells[`${col}${r}`] = { v: `${col}${r}` };
  return cells;
};
const book = (cells = grid()) => [{ name: 'A', cells, hyperlinks: [OTHER] }, { name: 'Other', cells: { A1: { v: 'y' } } }];
const step = (extra = {}) => ({ intent: 'set_hyperlink', id: 'h', sheet: 'A', cell: 'A2:A6', address: ADDR, ...extra });
const task = s => ({ id: 'gh509', steps: [s] });

async function run(store, t, script = {}) {
  let n = 0;
  const driver = createFakeXlsxDriver(store, script);
  const options = { driver, fileId: 'disposable', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, xlsxAdapter, createExecutor(t, { observation: { live: liveScope(t) } }));
  return { result, driver, m: result.metrics };
}
const linkAt = (store, cell) => (store.durable[0].hyperlinks || []).find(l => l.ref === cell) || null;
const links = store => (store.durable[0].hyperlinks || []).map(l => l.ref).sort();
const statuses = r => r.execution.appliedOperations.map(o => o.status);

test('GH509 plan: a column range and a 2D range become one operation per cell, ids <step>.<cell>, in row-major order', () => {
  const col = fam.plan(step(), 0);
  assert.equal(col.ok, true, JSON.stringify(col));
  assert.deepEqual(col.operations.map(o => o.selector.cell), ['A2', 'A3', 'A4', 'A5', 'A6']);
  assert.deepEqual(col.operations.map(o => o.id), ['h.A2', 'h.A3', 'h.A4', 'h.A5', 'h.A6']);
  const two = fam.plan(step({ cell: 'C2:D3' }), 0);
  assert.deepEqual(two.operations.map(o => o.selector.cell), ['C2', 'D2', 'C3', 'D3']);
  assert.ok(two.operations.every(o => o.address === ADDR && o.kind === 'external' && o.intent === 'set_hyperlink'));
  const one = fam.plan(step({ cell: 'B2' }), 0);
  assert.equal(one.ok, true);
  assert.ok(one.operation && !one.operations, 'a single cell still plans ONE operation, id unchanged');
  assert.equal(one.operation.id, 'h');
  assert.equal(fam.plan(step({ cell: 'B2:B2' }), 0).operation.selector.cell, 'B2', 'a one-cell range is that cell');
});

test('GH509 plan: the ceiling is named and exact; the task plan carries every per-cell operation', () => {
  const at = fam.MAX_RANGE_CELLS;
  assert.equal(at, 200);
  assert.equal(fam.plan(step({ cell: `A1:A${at}` }), 0).operations.length, at, 'exactly the ceiling is planned');
  const over = fam.plan(step({ cell: `A1:A${at + 1}` }), 0);
  assert.equal(over.ok, false);
  assert.ok(over.detail.includes('xlsx-hyperlink-range-too-large') && over.cells === at + 1 && over.max === at, over.detail);
  const t = planOperations(task(step()));
  assert.equal(t.ok, true, JSON.stringify(t));
  assert.equal(t.operations.length, 5);
  // the cell-overlap refusal of two steps still sees the per-cell footprints
  const clash = planOperations({ id: 'x', steps: [step({ id: 'a', cell: 'A2:A4' }), step({ id: 'b', cell: 'A4:A6' })] });
  assert.equal(clash.ok, false, 'two range steps that share a cell are refused');
});

test('GH509 plan: a malformed range, an inverted one and remove on a range are NOT planned as a range', () => {
  for (const cell of ['A2:', 'A2:B', '2:3', 'A0:A3']) assert.equal(fam.plan(step({ cell }), 0).ok, false, cell);
  assert.equal(fam.plan({ intent: 'remove_hyperlink', id: 'r', sheet: 'A', cell: 'A2:A6' }, 0).ok, false);
});

test('GH509 product surface: the schema accepts a range, the task validates and plans per cell', () => {
  const v = W.validateWriteRequest(req([step()]));
  assert.equal(v.ok, true, JSON.stringify(v));
  assert.equal(v.plannedOperations, 5);
  assert.equal(W.validateWriteRequest(req([step({ cell: 'A1:A201' })])).ok, false);
});

for (const [name, cell, want] of [['a column range', 'A2:A6', ['A2', 'A3', 'A4', 'A5', 'A6']], ['a 2D range', 'C2:D3', ['C2', 'C3', 'D2', 'D3']]]) {
  test(`GH509 execute: ${name} -> every cell holds exactly the link, values unchanged, the neighbour and the OTHER link untouched, the retry is SATISFIED with 0 commands`, async () => {
    const store = createStore(book());
    const before = JSON.stringify(store.durable[0].cells);
    const { result } = await run(store, task(step({ cell })));
    assert.equal(result.ok, true, JSON.stringify(result.execution.appliedOperations.map(o => o.evidence)).slice(0, 400));
    assert.deepEqual(statuses(result), want.map(() => 'APPLIED'));
    assert.deepEqual(links(store), [...want, 'F9'].sort());
    for (const c of want) assert.deepEqual(linkAt(store, c), { ref: c, address: ADDR, location: null, tooltip: null, kind: 'external' }, c);
    assert.deepEqual(linkAt(store, 'F9'), OTHER, 'the other link is untouched');
    assert.equal(JSON.stringify(store.durable[0].cells), before, 'every cell value is unchanged (the display is the cell\'s own text)');
    assert.equal(linkAt(store, 'A7'), null, 'a cell outside the range has no link');
    const again = await run(store, task(step({ cell })));
    assert.equal(again.m.commands, 0, 'the retry dispatches nothing');
    assert.deepEqual(statuses(again.result), want.map(() => 'SATISFIED'));
  });
}

test('GH509 execute: a FORMULA cell (or a blank one) anywhere in the range refuses the WHOLE task before the first write -- no link on the cells before it', async () => {
  for (const [label, patch] of [['formula in the middle', { A4: { v: 4, f: '=1+3' } }], ['formula as the LAST cell', { A6: { v: 6, f: '=2*3' } }], ['blank cell', { A5: { v: null } }]]) {
    const cells = { ...grid(), ...patch };
    const store = createStore(book(cells));
    const { result, m } = await run(store, task(step()));
    assert.equal(result.ok, false, label);
    assert.equal(m.commands, 0, `${label}: nothing dispatched`);
    assert.equal(m.writes || 0, 0, `${label}: nothing written`);
    assert.deepEqual(links(store), ['F9'], `${label}: no link was left on the cells before the refusing one`);
    const failed = result.execution.appliedOperations.find(o => o.status === 'FAILED');
    assert.ok(failed && /xlsx-hyperlink-cell-(formula-unmeasured|empty)/.test(JSON.stringify(failed.evidence)), `${label}: the refusal is named: ${failed && JSON.stringify(failed.evidence).slice(0, 200)}`);
  }
});

test('GH509 execute: an occupied cell with a DIFFERENT link in the range refuses before that cell is written (the existing per-cell rule) and leaves the older link', async () => {
  const store = createStore(book());
  store.durable[0].hyperlinks.push({ ref: 'A4', address: 'https://different.example/', location: null, tooltip: null, kind: 'external' });
  const { result, m } = await run(store, task(step()));
  assert.equal(result.ok, false);
  assert.equal(m.commands, 0, 'nothing dispatched: the occupied cell refuses the WHOLE task');
  assert.deepEqual(linkAt(store, 'A4').address, 'https://different.example/');
  assert.deepEqual(links(store), ['A4', 'F9'], 'no link was left on the cells before the occupied one');
});

test('GH509 execute: an internal link (location) on a range is the same location on every cell', async () => {
  const store = createStore(book());
  const { result } = await run(store, task({ intent: 'set_hyperlink', id: 'h', sheet: 'A', cell: 'B2:B3', location: 'Other!A1' }));
  assert.equal(result.ok, true, JSON.stringify(result.execution.appliedOperations.map(o => o.evidence)).slice(0, 300));
  for (const c of ['B2', 'B3']) assert.equal(linkAt(store, c).kind, 'internal', c);
});
