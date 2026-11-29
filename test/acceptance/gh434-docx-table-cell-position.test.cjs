'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const table = require('../../src/adapters/docx/families/table.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #434 (P1, owner decision A -- the owner, owner channel: "Az A elfogadva"): the SECOND,
 * position-addressed replace_table_cell selector -- { tableCell: { tableAnchor, row, column,
 * currentText } }, reusing the SAME fake-driver table model docx-w4a-table.test.cjs's own tests
 * run through (M1 -> M2 -> M3 -> DOCX adapter, TARGET path).
 */

const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const RICH = { bold: true, italic: true, underline: false, strike: false, fontFamily: 'Courier New', fontSize: 28, language: 'hu-HU' };
const cell = (...texts) => ({ span: 1, paras: texts.map(text => ({ text, props: { ...PLAIN } })) });
const DUP = '<KITOLTENDO>';

// row0: [ 'Anchor', DUP, 'r0c2' (rich) ]  row1: [ DUP, '' (empty), 'r1c2' ]
function dupTables() {
  return [{
    rows: [
      [cell('Anchor'), cell(DUP), { span: 1, paras: [{ text: 'r0c2', props: { ...RICH }, alignment: '2' }] }],
      [cell(DUP), cell(''), cell('r1c2')],
    ],
  }];
}

function verticalTables() {
  return [{
    rows: [
      [{ ...cell('Anchor'), rowspan: 2 }, cell('r0c1')],
      [{ span: 1, vContinue: true, paras: [{ text: '', props: { ...PLAIN } }] }, cell('r1c1')],
      [cell('r2c0'), cell('r2c1')],
    ],
  }];
}

const paragraphs = () => [{ text: 'Doc body paragraph.', props: { ...PLAIN } }];
const store = (over = {}) => createStore(over.paragraphs || paragraphs(), { doc: { tables: over.tables || dupTables() } });

async function run(s, task, script = {}) {
  let t = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  assert.equal(driver.calls.open, 1, 'OPEN_COUNT=1');
  assert.equal(driver.calls.close, 1, 'CLOSE_COUNT=1');
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'gh434', steps });
const posStep = (tableAnchor, row, column, currentText, text) => ({ intent: 'replace_table_cell', selector: { tableCell: { tableAnchor, row, column, currentText } }, text });
const status = (x, i = 0) => x.appliedOperations[i].status;
const reason = (x, i = 0) => {
  const e = x.appliedOperations[i].evidence;
  return (e && e.evidence && e.evidence.reason) || (e && e.reason);
};
const durableCell = (s, r, c, t = 0) => s.durableDoc.tables[t].rows[r][c];

async function firstAndSecond(s, t) {
  const first = await run(s, t);
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.outcome || first.x.appliedOperations.map(e => e.evidence)));
  assert.ok(first.x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), 'L1');
  assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), 'L3');
  assert.equal(first.x.wholeTaskVerification.verdict, 'PASS', 'L2');
  assert.equal(first.driver.calls.forceSave, 1, 'one barrier, at task end');
  const second = await run(s, t);
  assert.equal(second.result.ok, true, JSON.stringify(second.x.stopDetail || second.x.outcome));
  assert.ok(second.x.appliedOperations.every(e => e.status === OPERATION_STATUS.SATISFIED), JSON.stringify(second.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(second.driver.calls.forceSave, 0);
  return { first, second };
}

// ---- cellPositionSelector: pure syntax ------------------------------------------------------------

test('cellPositionSelector: all four fields required; row/column must be non-negative integers; currentText a string', () => {
  const ok = { tableCell: { tableAnchor: 'Anchor', row: 1, column: 0, currentText: DUP } };
  assert.notEqual(table.cellPositionSelector(ok), null);
  for (const bad of [
    { tableCell: { tableAnchor: 'Anchor', row: 1, column: 0 } }, // missing currentText
    { tableCell: { row: 1, column: 0, currentText: '' } }, // missing tableAnchor
    { tableCell: { tableAnchor: '', row: 1, column: 0, currentText: '' } }, // empty tableAnchor
    { tableCell: { tableAnchor: 'Anchor', row: -1, column: 0, currentText: '' } }, // negative row
    { tableCell: { tableAnchor: 'Anchor', row: 1.5, column: 0, currentText: '' } }, // non-integer row
    { tableCell: { tableAnchor: 'Anchor', row: 1, column: 0, currentText: 5 } }, // currentText not a string
    { tableCell: { tableAnchor: 'Anchor', row: 1, column: 0, currentText: '', extra: 1 } }, // unknown field
  ]) assert.equal(table.cellPositionSelector(bad), null, JSON.stringify(bad));
  // the TEXT-mode shapes must never be mistaken for position-mode
  assert.equal(table.cellPositionSelector({ text: DUP }), null);
  assert.equal(table.cellPositionSelector({ tableCell: { text: DUP } }), null);
});

// ---- the card's own MI A KESZ checklist ------------------------------------------------------------

test('two identical cells: text-mode is ambiguous; position-mode addresses the SECOND one directly, leaving the first untouched', async () => {
  // text-mode, same doc: ambiguous (table-cell-ambiguous), 0 dispatch -- proves the NEED for position addressing
  const sAmbiguous = store();
  const { x: xAmb, driver: dAmb } = await run(sAmbiguous, task({ intent: 'replace_table_cell', selector: { text: DUP }, text: 'NEW' }));
  assert.equal(status(xAmb), OPERATION_STATUS.FAILED);
  assert.equal(reason(xAmb), 'table-cell-ambiguous');
  assert.equal(dAmb.calls.dispatch, 0);

  // position-mode targets the SECOND <KITOLTENDO> (row 1, column 0) directly
  const s = store();
  await firstAndSecond(s, task(posStep('Anchor', 1, 0, DUP, 'r1c0 filled')));
  assert.equal(durableCell(s, 1, 0).paras[0].text, 'r1c0 filled');
  assert.equal(durableCell(s, 0, 1).paras[0].text, DUP, 'the FIRST duplicate, at row 0, is untouched');
});

test('an empty cell (currentText = "") is addressable', async () => {
  const s = store();
  await firstAndSecond(s, task(posStep('Anchor', 1, 1, '', 'now filled')));
  assert.equal(durableCell(s, 1, 1).paras[0].text, 'now filled');
});

test('a wrong currentText (e.g. a shifted table after an earlier row insert) -> FAIL_CLOSED, named, 0 dispatch', async () => {
  const s = store();
  const { x, driver } = await run(s, task(posStep('Anchor', 1, 0, 'WRONG EXPECTATION', 'NEW')));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'table-cell-precondition-mismatch');
  assert.equal(driver.calls.dispatch, 0);
  assert.equal(durableCell(s, 1, 0).paras[0].text, DUP, 'untouched');
});

test('retry: once the cell already holds the NEW text, the (now stale) currentText precondition does not re-fail the retry -- SATISFIED', async () => {
  const s = store();
  await run(s, task(posStep('Anchor', 1, 0, DUP, 'r1c0 filled')));
  const { x, driver } = await run(s, task(posStep('Anchor', 1, 0, DUP, 'r1c0 filled')));
  assert.equal(status(x), OPERATION_STATUS.SATISFIED, JSON.stringify(x.appliedOperations[0].evidence));
  assert.equal(driver.calls.dispatch, 0);
});

test('a position landing on a vertical-merge CONTINUATION cell -> FAIL_CLOSED, named, 0 dispatch (the owner cell, row 0, is still addressable)', async () => {
  const s = store({ tables: verticalTables() });
  const { x, driver } = await run(s, task(posStep('Anchor', 1, 0, '', 'NEW')));
  assert.equal(status(x), OPERATION_STATUS.FAILED);
  assert.equal(reason(x), 'table-cell-position-in-merge');
  assert.equal(driver.calls.dispatch, 0);
  // the OWNER row (row 0) of the SAME merge IS a real, addressable cell
  const s2 = store({ tables: verticalTables() });
  await firstAndSecond(s2, task(posStep('r0c1', 0, 0, 'Anchor', 'owner renamed')));
  assert.equal(durableCell(s2, 0, 0).paras[0].text, 'owner renamed');
  assert.equal(durableCell(s2, 0, 0).rowspan, 2, 'the merge itself is kept');
});

test('a position out of range (row or column beyond the table\'s shape) -> FAIL_CLOSED, named, 0 dispatch', async () => {
  for (const [row, column] of [[9, 0], [0, 9]]) {
    const s = store();
    const { x, driver } = await run(s, task(posStep('Anchor', row, column, '', 'NEW')));
    assert.equal(status(x), OPERATION_STATUS.FAILED, `${row},${column}`);
    assert.equal(reason(x), 'table-cell-position-out-of-range', `${row},${column}`);
    assert.equal(driver.calls.dispatch, 0, `${row},${column}`);
  }
});

test('formatted cell: the first paragraph\'s properties survive a position-addressed replace too (L3)', async () => {
  const s = store();
  const { first } = await firstAndSecond(s, task(posStep('Anchor', 0, 2, 'r0c2', 'NEW formatted')));
  const p = durableCell(s, 0, 2).paras[0];
  assert.deepEqual([p.text, p.props.bold, p.props.italic, p.props.fontFamily, p.props.fontSize], ['NEW formatted', true, true, 'Courier New', 28]);
  assert.ok(first.x.preservationVerification[0].evidence.evidence.targetProperties.ok);
});

// ---- plan-level validation --------------------------------------------------------------------

test('plan: position-mode text validation mirrors text-mode (non-empty, no tab/newline, differs from currentText, tableAnchor survives)', async () => {
  for (const bad of [
    posStep('Anchor', 1, 0, DUP, ' '),
    posStep('Anchor', 1, 0, DUP, 'a\nb'),
    posStep('Anchor', 1, 0, DUP, 'a\tb'),
    posStep('Anchor', 1, 0, DUP, DUP), // text equals currentText
    posStep('Anchor', 1, 0, DUP, 'Anchor'), // the new text would equal the table anchor (it must survive the replacement)
  ]) {
    const { x, driver } = await run(store(), task(bad));
    assert.equal(x.outcome, 'plan-failed', JSON.stringify(bad));
    assert.equal(driver.calls.dispatch, 0);
  }
});
