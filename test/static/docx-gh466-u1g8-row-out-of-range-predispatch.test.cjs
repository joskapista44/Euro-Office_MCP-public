'use strict';

/**
 * GH #466 U1-G8 (offline, internal tracker): a set_table_dimensions request naming a row the stored table does not have is refused NAMED (`table-row-out-of-range`) PRE_DISPATCH, from the BEFORE package,
 * before any editor session opens. LIVE premise (prod DS /18): the Bridge-level refusal (`table-row-not-found`) happens INSIDE the session, and the live DS re-saves the file when the session closes, so
 * the file was no longer byte-identical after the refusal. The session-less refusal leaves the file untouched by construction.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const D = require('../../src/server/docx-write-tools.cjs');
const W = require('../../src/server/write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const tcell = text => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const trow = (cells, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const tbl = rows => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const T0 = tbl([trow([tcell('A0'), tcell('A1')]), trow([tcell('A2'), tcell('A3')])]);
const T1 = tbl([trow([tcell('B0'), tcell('B1')])]);
const docOf = (...t) => `<w:document><w:body>${t.join('<w:p><w:r><w:t>between</w:t></w:r></w:p>')}</w:body></w:document>`;
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const BYTES = pkg(docOf(T0, T1));
const step = (fields, text = 'A0') => ({ intent: 'set_table_dimensions', table: { tableCell: { text } }, ...fields });
const task = (...steps) => ({ id: 't', steps });

test('check POS: a row index inside the stored table passes (null) -- rowFlags, rowHeights, mixed', () => {
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowFlags: [{ row: 1, cantSplit: true }] })), BYTES), null);
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowHeights: [{ row: 0, height: 700, rule: 'atLeast' }] })), BYTES), null);
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowFlags: [{ row: 0, cantSplit: true }], rowHeights: [{ row: 1, height: 700, rule: 'atLeast' }] })), BYTES), null);
});

test('check NEG: a row index at / past the stored row count is named, per field (rowFlags, rowHeights, mixed), and the table is the one the step addresses', () => {
  for (const fields of [{ rowFlags: [{ row: 9, cantSplit: true }] }, { rowFlags: [{ row: 2, cantSplit: true }] }, { rowHeights: [{ row: 2, height: 700, rule: 'atLeast' }] },
    { rowFlags: [{ row: 0, cantSplit: true }], rowHeights: [{ row: 5, height: 700, rule: 'atLeast' }] }]) {
    const r = D.checkStoredTableRowTargets(task(step(fields)), BYTES);
    assert.ok(r, JSON.stringify(fields)); assert.equal(r.stepIndex, 0); assert.match(r.reason, /table-row-out-of-range/);
  }
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowFlags: [{ row: 1, cantSplit: true }] }, 'B0')), BYTES).stepIndex, 0, 'the one-row table B: row 1 is out of range there, though valid on table A');
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowFlags: [{ row: 0, cantSplit: true }] }), step({ rowFlags: [{ row: 3, cantSplit: true }] })), BYTES).stepIndex, 1);
});

test('check DOUBT -> null (never guesses): no package, unreadable package, table not found, a non-dimension step in the task, a step that does not plan', () => {
  const bad = task(step({ rowFlags: [{ row: 9, cantSplit: true }] }));
  assert.equal(D.checkStoredTableRowTargets(bad, null), null);
  assert.equal(D.checkStoredTableRowTargets(bad, Buffer.from('not a zip')), null);
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowFlags: [{ row: 9, cantSplit: true }] }, 'no such cell')), BYTES), null);
  assert.equal(D.checkStoredTableRowTargets(task({ intent: 'insert_text', text: 'x' }, step({ rowFlags: [{ row: 9, cantSplit: true }] })), BYTES), null);
  assert.equal(D.checkStoredTableRowTargets(task(step({ rowFlags: 'nope' })), BYTES), null);
});

test('execute(): the out-of-range request is refused PRE_DISPATCH, named, nothing dispatched, no save; an in-range request is NOT refused by this check', async () => {
  const source = { readPackage: async () => ({ ok: true, bytes: BYTES }) };
  const mk = () => { const store = createStore([{ text: 'Body', props: {} }], {}); const run = D.createDocxWriteExecution({ configSource: { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'K' } }; } }, gate: createSessionGate(), runtime: { check: () => ({ ok: true }), load: () => ({ ok: false }) }, createDriver: () => createFakeDocxDriver(store, { saveObserver: true }), corePropertiesSource: source }); return { store, run }; };
  const a = mk(); const r = await a.run({ fileId: '1', task: task(step({ rowFlags: [{ row: 9, cantSplit: true }] })) });
  assert.equal(r.ok, false); assert.equal(r.stage, 'PRE_DISPATCH'); assert.equal(r.code, W.WRITE_ERRORS.REFUSED_PRE_MUTATION); assert.equal(r.dispatched, false);
  assert.match(r.reason, /table-row-out-of-range/); assert.equal(a.store.saves, 0, 'no session wrote anything');
  const b = mk(); const ok = await b.run({ fileId: '1', task: task(step({ rowFlags: [{ row: 1, cantSplit: true }] })) });
  assert.notEqual(ok.stage, 'PRE_DISPATCH', 'an in-range request is not stopped pre-dispatch by this check');
});
