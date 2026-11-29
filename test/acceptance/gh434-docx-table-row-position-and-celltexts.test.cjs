'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #434 (P1, owner decision A -- the owner, owner channel): "HASZNALJA: replace_table_cell ES
 * delete_table_row (a sor a cella sora)" -- delete_table_row ALSO accepts the position-addressed
 * selector; and insert_table_row_before/after gains the SEPARATE, optional `cellTexts` field.
 */

const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const cell = text => ({ span: 1, paras: [{ text, props: { ...PLAIN } }] });
const grid = (tag, n, m = n) => ({ rows: Array.from({ length: n }, (_, r) => Array.from({ length: m }, (__, c) => cell(`${tag} r${r}c${c}`))) });
const paragraphs = () => [{ text: 'Doc body.', props: { ...PLAIN } }];
const store = (tables = [grid('A', 3, 2)]) => createStore(paragraphs(), { doc: { tables } });

async function run(s, task, script = {}) {
  let t = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  assert.equal(driver.calls.open, 1);
  assert.equal(driver.calls.close, 1);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'gh434row', steps });
const delPos = (tableAnchor, row, column, currentText, terminalRowCount) => ({ intent: 'delete_table_row', selector: { tableCell: { tableAnchor, row, column, currentText } }, terminalRowCount });
const insCt = (side, anchorText, terminalRowCount, cellTexts) => ({ intent: `insert_table_row_${side}`, selector: { text: anchorText }, terminalRowCount, cellTexts });
const status = (x, i = 0) => x.appliedOperations[i].status;
const reason = (x, i = 0) => { const e = x.appliedOperations[i].evidence; return (e && e.evidence && e.evidence.reason) || (e && e.reason); };
const texts = (s, t = 0) => s.durableDoc.tables[t].rows.map(r => r.map(c => c.paras.map(p => p.text).join(' ')));

async function firstAndSecond(s, t) {
  const first = await run(s, t);
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.outcome || first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.ok(first.x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
  assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
  assert.equal(first.x.wholeTaskVerification.verdict, 'PASS', JSON.stringify(first.x.wholeTaskVerification));
  const second = await run(s, t);
  assert.equal(second.result.ok, true, JSON.stringify(second.x.stopDetail || second.x.outcome));
  assert.ok(second.x.appliedOperations.every(e => e.status === OPERATION_STATUS.SATISFIED), JSON.stringify(second.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.deepEqual([second.m.writes, second.driver.calls.forceSave], [0, 0]);
  return { first, second };
}

// ---- delete_table_row, position-addressed --------------------------------------------------------

test('delete_table_row (position): the row of the named cell is deleted; a REPEAT of the same task is FAIL_CLOSED, not SATISFIED (GH #434 v3: position mode is not idempotent)', async () => {
  const s = store();
  const t = task(delPos('A r0c0', 1, 0, 'A r1c0', 2));
  const first = await run(s, t);
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.outcome || first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.ok(first.x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.deepEqual(texts(s), [['A r0c0', 'A r0c1'], ['A r2c0', 'A r2c1']]);
  // the SAME task again: the named cell's currentText ('A r1c0') no longer matches anything at
  // row 1 (the table shifted up by one) -- position mode cannot tell this apart from "a DIFFERENT
  // row was deleted, or never existed, and the count happens to read terminal" (D2's own LIVE
  // shape), so it refuses, named, rather than reporting a silent (and unprovable) SATISFIED.
  const second = await run(s, t);
  assert.equal(status(second.x), OPERATION_STATUS.FAILED);
  assert.equal(reason(second.x), 'table-cell-precondition-mismatch');
  assert.equal(second.driver.calls.dispatch, 0);
  assert.deepEqual(texts(s), [['A r0c0', 'A r0c1'], ['A r2c0', 'A r2c1']], 'the repeat touches nothing');
});

test('delete_table_row (position): a wrong currentText -> FAIL_CLOSED, named, 0 dispatch (not the terminal state either)', async () => {
  const s = store();
  const { x, driver } = await run(s, task(delPos('A r0c0', 1, 0, 'WRONG', 2)));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'table-cell-precondition-mismatch');
  assert.equal(driver.calls.dispatch, 0);
});

test('delete_table_row (position): row/column out of range -> FAIL_CLOSED, named, 0 dispatch', async () => {
  const s = store();
  const { x, driver } = await run(s, task(delPos('A r0c0', 9, 0, 'x', 2)));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'table-cell-precondition-mismatch', 'row 9 is out of range, and the table is not yet at the terminal count either');
  assert.equal(driver.calls.dispatch, 0);
});

test('delete_table_row (position): the table anchor sitting in the TARGET row is refused, named (the proof would be removed)', async () => {
  const s = store();
  const { x, driver } = await run(s, task(delPos('A r1c0', 1, 1, 'A r1c1', 2)));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'table-anchor-in-target-row');
  assert.equal(driver.calls.dispatch, 0);
});

// ---- insert_table_row_before/after, cellTexts -------------------------------------------------

test('insert_table_row_after with cellTexts: the new row carries the requested text, not blank', async () => {
  const s = store();
  await firstAndSecond(s, task(insCt('after', 'A r0c0', 4, ['X', 'Y'])));
  assert.deepEqual(texts(s), [['A r0c0', 'A r0c1'], ['X', 'Y'], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']]);
});

test('insert_table_row_before with cellTexts, a BLANK entry keeps that one cell empty', async () => {
  const s = store();
  await firstAndSecond(s, task(insCt('before', 'A r1c0', 4, ['Left', ''])));
  assert.deepEqual(texts(s), [['A r0c0', 'A r0c1'], ['Left', ''], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']]);
});

test('insert_table_row with no cellTexts at all keeps today\'s blank-row shape unchanged', async () => {
  const s = store();
  await firstAndSecond(s, { id: 'gh434row', steps: [{ intent: 'insert_table_row_after', selector: { text: 'A r0c0' }, terminalRowCount: 4 }] });
  assert.deepEqual(texts(s), [['A r0c0', 'A r0c1'], ['', ''], ['A r1c0', 'A r1c1'], ['A r2c0', 'A r2c1']]);
});

test('insert_table_row with a cellTexts WIDTH mismatch (row has 2 cells, 3 texts given) -> FAIL_CLOSED, named, 0 dispatch', async () => {
  const s = store();
  const { x, driver } = await run(s, task(insCt('after', 'A r0c0', 4, ['X', 'Y', 'Z'])));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'table-row-cellTexts-width-mismatch');
  assert.equal(driver.calls.dispatch, 0);
});

test('plan: a position-addressed selector on insert_table_row_before/after is rejected (the card\'s own scope: position mode is delete-only)', async () => {
  const s = store();
  const { x, driver } = await run(s, task({ intent: 'insert_table_row_after', selector: { tableCell: { tableAnchor: 'A r0c0', row: 0, column: 0, currentText: 'A r0c0' } }, terminalRowCount: 4 }));
  assert.equal(x.outcome, 'plan-failed');
  assert.equal(driver.calls.dispatch, 0);
});

test('plan: cellTexts on delete_table_row is rejected (cellTexts is insert-only)', async () => {
  const s = store();
  const { x, driver } = await run(s, task({ intent: 'delete_table_row', selector: { text: 'A r1c0' }, terminalRowCount: 2, cellTexts: ['x', 'y'] }));
  assert.equal(x.outcome, 'plan-failed');
  assert.equal(driver.calls.dispatch, 0);
});

test('plan: cellTexts entries must be strings without a tab or line break', async () => {
  const s = store();
  for (const bad of [['a\tb', 'y'], ['a\nb', 'y'], [1, 'y']]) {
    const { x, driver } = await run(s, task(insCt('after', 'A r0c0', 4, bad)));
    assert.equal(x.outcome, 'plan-failed', JSON.stringify(bad));
    assert.equal(driver.calls.dispatch, 0, JSON.stringify(bad));
  }
});
