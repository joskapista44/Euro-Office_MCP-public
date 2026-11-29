'use strict';

/**
 * GH #404 (table row: tblHeader/cantSplit/keepNext) + GH #405 (table cell: vAlign/textDirection)
 * U2: offline-only checks on test/live/docx-gh404-gh405-table-row-cell-props.live.cjs -- the file
 * itself needs a real DS session and is NOT run here. The mandatory lesson from GH #385/#393/#401
 * (RE-STATED explicitly by this card): every round step this harness builds is sent through the
 * product's OWN pre-dispatch validation here, offline, before any LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh404-gh405-table-row-cell-props.live.cjs';
const skip = needsPrivate('test/live/docx-gh404-gh405-table-row-cell-props.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / discoveryBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.discoveryBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

test('setupBody uses the CONFIRMED SetKeepNext call (via GetParaPr()) on row 1, never guessed', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /GetParaPr\(\)/);
  assert.match(body, /SetKeepNext\(true\)/);
});

test('setupBody tries the exploratory vAlign/textDirection candidates with a direct-call-then-CellPr-fallback, never a single assumed call', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /SetVerticalAlign/);
  assert.match(body, /CreateTableCellPr/);
  assert.match(body, /SetTextDirection/);
  for (const val of h.VALIGN_CANDIDATES) assert.ok(body.includes(val), `vAlign candidate "${val}" must appear`);
  for (const val of h.TEXTDIR_CANDIDATES) assert.ok(body.includes(val), `textDirection candidate "${val}" must appear`);
});

test('setupBody tries tblHeader/cantSplit on the ROW object, each in its own try/catch, never assumed to succeed', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /SetTableHeader/);
  assert.match(body, /SetCantSplit/);
  assert.match(body, /no-SetTableHeader/);
  assert.match(body, /no-SetCantSplit/);
});

test('discoveryBody enumerates off real ApiTableRow/ApiTableCell/CreateTableCellPr instances, filtering for header/split/align/direction-like names', { skip }, () => {
  const h = require(HARNESS);
  const body = h.discoveryBody();
  assert.match(body, /Api\.CreateTable\(1, 1\)/);
  assert.match(body, /getOwnPropertyNames\(Object\.getPrototypeOf\(/);
  assert.match(body, /\/header\/i/);
  assert.match(body, /\/split\/i/);
  assert.match(body, /\/align\/i/);
  assert.match(body, /\/direction\/i/);
});

test('storedRowsIn: extracts trPr (tblHeader/cantSplit) and per-cell tcPr (vAlign/textDirection) + paragraph keepNext, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body><w:tbl>'
    + '<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>'
    + '<w:tc><w:tcPr><w:vAlign w:val="center"/><w:textDirection w:val="btLr"/></w:tcPr><w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>cell1</w:t></w:r></w:p></w:tc>'
    + '<w:tc><w:p><w:r><w:t>cell2</w:t></w:r></w:p></w:tc>'
    + '</w:tr>'
    + '<w:tr><w:tc><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:tc></w:tr>'
    + '</w:tbl></w:body>';
  const rows = h.storedRowsIn(xml);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].tblHeader, true);
  assert.equal(rows[0].cantSplit, true);
  assert.equal(rows[0].cells[0].text, 'cell1');
  assert.equal(rows[0].cells[0].vAlign, 'center');
  assert.equal(rows[0].cells[0].textDirection, 'btLr');
  assert.equal(rows[0].cells[0].keepNext, true);
  assert.equal(rows[0].cells[1].vAlign, null);
  assert.equal(rows[0].cells[1].keepNext, false);
  assert.equal(rows[1].tblHeader, false);
  assert.equal(rows[1].cantSplit, false);
  // NEG. KONTROLL: no <w:tr> at all -> empty array, never a throw.
  assert.deepEqual(h.storedRowsIn('<w:body></w:body>'), []);
});

test('findCellByText: locates a cell by its own text across rows, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const rows = h.storedRowsIn('<w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body>');
  const found = h.findCellByText(rows, 'b');
  assert.ok(found);
  assert.equal(found.cell.text, 'b');
  assert.equal(h.findCellByText(rows, 'nonexistent'), null);
});

/**
 * roundOutcomeFailures() EXTENDED per the GH #403 reviewer's own review (a derived boolean alone is
 * fragile): the gate now ALSO inspects the receipt's own `code`/`stage` directly, in addition to
 * a derived ok/found boolean. Covered here, POZ+NEG, on both axes independently.
 */
test('roundOutcomeFailures flags ok:false/found:false AND receipt.code===REFUSED_SHAPE / receipt.stage===PRE_DISPATCH, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  // a round whose DERIVED callResult.ok happens to be true, but the receipt itself was refused --
  // the exact gap the reviewer's own LIVE run named (a fragile derivation can miss this).
  const refusedReceipt = { code: 'REFUSED_SHAPE', stage: 'PRE_DISPATCH' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: refusedReceipt }), [refusedReceipt]);
  const cleanReceipt = { code: 'OK', stage: 'RUNTIME' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: cleanReceipt }), []);
  assert.deepEqual(h.roundOutcomeFailures({ receipt1: cleanReceipt, receipt2: refusedReceipt }), [refusedReceipt]);
});

test('formatTableStep / mergeStep / splitStep / rowInsertStep / rowDeleteStep produce the CONFIRMED step shapes (reused verbatim from GH #385)', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.formatTableStep('x', { style: 'Table Grid' }), { intent: 'format_table', table: { tableCell: { text: 'x' } }, style: 'Table Grid' });
  assert.deepEqual(h.mergeStep('a', 'b', 'anchor', 'a b'), { intent: 'merge_table_cells', selector: { tableCell: { text: 'a', tableAnchor: 'anchor' } }, endSelector: { tableCell: { text: 'b' } }, terminalMergedText: 'a b', terminalMergedSpan: { rows: 1, cols: 2 } });
  assert.deepEqual(h.splitStep('a b', 'anchor'), { intent: 'split_table_cell', selector: { tableCell: { text: 'a b', tableAnchor: 'anchor' } }, splitRows: 1, splitCols: 2 });
  assert.deepEqual(h.rowInsertStep('x', 'anchor', 7), { intent: 'insert_table_row_after', selector: { tableCell: { text: 'x', tableAnchor: 'anchor' } }, terminalRowCount: 7 });
  assert.deepEqual(h.rowDeleteStep('x', 'anchor', 5), { intent: 'delete_table_row', selector: { tableCell: { text: 'x', tableAnchor: 'anchor' } }, terminalRowCount: 5 });
});

/**
 * The mandatory lesson, applied from the start here (per the card's own explicit re-statement):
 * every round step this harness sends to the product passes the product's OWN pre-dispatch
 * validation, offline, GREEN on the harness's own step-builders; RED controls reproduce plausible
 * wrong shapes for each of the five intents used here and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['format_table', [h.formatTableStep(h.P_R0C0, { style: 'Table Grid' })]],
    ['merge_table_cells', [h.mergeStep(h.P_R4C0, h.P_R4C1, h.P_R0C0, h.P_R4_MERGED)]],
    ['split_table_cell', [h.splitStep(h.P_R4_MERGED, h.P_R0C0)]],
    ['insert_table_row_after', [h.rowInsertStep(h.P_R0C0, h.P_R0C1, 7)]],
    ['delete_table_row', [h.rowDeleteStep(h.P_R5C0, h.P_R0C0, 5)]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same five intents are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // format_table with a bare string table selector instead of { tableCell: { text } }.
  const badTableSel = await validationStage([{ intent: 'format_table', table: h.P_R0C0, style: 'Table Grid' }]);
  assert.equal(badTableSel.stage, 'PRE_DISPATCH');
  // merge_table_cells without endSelector (both selector and endSelector are required).
  const noEndSelector = await validationStage([{ intent: 'merge_table_cells', selector: { tableCell: { text: h.P_R4C0, tableAnchor: h.P_R0C0 } }, terminalMergedText: 'x', terminalMergedSpan: { rows: 1, cols: 2 } }]);
  assert.equal(noEndSelector.stage, 'PRE_DISPATCH');
  // split_table_cell with a non-integer splitCols.
  const badSplit = await validationStage([{ intent: 'split_table_cell', selector: { tableCell: { text: h.P_R4_MERGED, tableAnchor: h.P_R0C0 } }, splitRows: 1, splitCols: 'two' }]);
  assert.equal(badSplit.stage, 'PRE_DISPATCH');
  // insert_table_row_after without terminalRowCount.
  const noTerminal = await validationStage([{ intent: 'insert_table_row_after', selector: { tableCell: { text: h.P_R0C0, tableAnchor: h.P_R0C0 } } }]);
  assert.equal(noTerminal.stage, 'PRE_DISPATCH');
  // delete_table_row with a bare string selector.
  const bareSelector = await validationStage([{ intent: 'delete_table_row', selector: h.P_R5C0, terminalRowCount: 5 }]);
  assert.equal(bareSelector.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_R0C0', 'P_R0C1', 'P_R0C2', 'P_R1C0', 'P_R1C1', 'P_R1C2', 'P_R2C0', 'P_R2C1',
    'P_R2C2', 'P_R3C0', 'P_R3C1', 'P_R3C2', 'P_R4C0', 'P_R4C1', 'P_R4C2', 'P_R4_MERGED', 'P_R5C0',
    'P_R5C1', 'P_R5C2'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});
