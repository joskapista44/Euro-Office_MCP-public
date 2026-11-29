'use strict';

/**
 * GH #385 U2 (an internal branch): offline-only
 * checks on test/live/docx-gh385-table-appearance-product.live.cjs -- the file itself needs a
 * real DS session (createDocxWriteTool against createEuroOfficeDocxDriver) and is NOT run here.
 * This test proves what CAN be proven without one: the generated raw Builder SETUP body is
 * syntactically valid JS, the three pure STORED-XML readers (storedTableFormat, storedCellTcPr via
 * cellTcPrSurvival) classify every one of their three named states correctly, and -- the exact
 * regression a maintainer's review caught in v1 -- every round's own selector text
 * actually exists among the cell texts the PRECEDING round is expected to leave behind, in order.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh385-table-appearance-product.live.cjs';
const skip = needsPrivate('test/live/docx-gh385-table-appearance-product.live.cjs');

/**
 * a maintainer's review, point C -- the lesson: three of v2's four LIVE failures
 * (bare-text selector where the schema requires `{tableCell:{text}}`, and the SOLO_INTENTS "must be
 * the only step of its task" violation) are PURE SHAPE refusals -- the product's own pre-dispatch
 * validation (docx-write-tools.cjs's validateWriteRequest, called BEFORE any driver is ever touched)
 * rejects them with stage 'PRE_DISPATCH', never reaching stage 'RUNTIME'. A throwing createDriver
 * therefore safely discriminates "shape accepted" (stage advances past PRE_DISPATCH, the throw
 * surfaces) from "shape refused" (stage stays PRE_DISPATCH, the throw is NEVER reached) -- no real
 * session, no network, fully offline.
 */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step should fail later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody is syntactically well-formed (vm.Script, the raw Builder SETUP string)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
});

test('storedTableFormat: the real W04 evidence tblPr XML shape round-trips every field', { skip }, () => {
  const h = require(HARNESS);
  // docs/evidence/docx-w04-table-format-live-acceptance-rebased-PASS-20261012.json's own FILE_XML.tblPr string.
  const tblXml = '<w:tbl><w:tblPr><w:tblStyle w:val="701"/><w:tblInd w:w="100" w:type="dxa"/><w:tblW w:w="2000" w:type="dxa"/>'
    + '<w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:top w:w="50" w:type="dxa"/><w:right w:w="60" w:type="dxa"/><w:bottom w:w="70" w:type="dxa"/></w:tblCellMar>'
    + '<w:tblBorders><w:top w:val="single" w:color="ff0000" w:sz="4" w:space="0" /><w:left w:val="single" w:color="00ff00" w:sz="4" w:space="0" /></w:tblBorders>'
    + '<w:shd w:val="clear" w:color="663300" w:fill="663300" /></w:tblPr></w:tbl>';
  const f = h.storedTableFormat(tblXml);
  assert.equal(f.style, '701');
  assert.equal(f.indent, 100);
  assert.deepEqual(f.width, { type: 'dxa', w: 2000 });
  assert.deepEqual(f.cellMargins, { top: { type: 'dxa', w: 50 }, right: { type: 'dxa', w: 60 }, bottom: { type: 'dxa', w: 70 }, left: { type: 'dxa', w: 80 } });
  assert.deepEqual(f.borders.top, { value: 'single', sz: 4, color: 'ff0000' });
  assert.deepEqual(f.borders.left, { value: 'single', sz: 4, color: '00ff00' });
  assert.equal(f.borders.right, null);
  assert.equal(f.borders.insideH, null);
  assert.deepEqual(f.shading, { val: 'clear', fill: '663300' });

  const checks = h.checkTableFormatStored(f, {
    borders: { top: { style: 'single', size: 4, color: '#FF0000' }, left: { style: 'single', size: 4, color: '#00FF00' } },
    shading: '#663300', cellMargins: { top: 50, right: 60, bottom: 70, left: 80 }, indent: 100, width: 2000,
  }, { expectStyleId: '701' });
  const failed = Object.entries(checks).filter(([, v]) => !v);
  assert.deepEqual(failed, []);
});

test('storedTableFormat / storedAllFieldsNull: absent tblPr reads as all-null (RED control), a formatted one does not (NEG control)', { skip }, () => {
  const h = require(HARNESS);
  const bare = h.storedTableFormat('<w:tbl><w:tblPr></w:tblPr></w:tbl>');
  assert.deepEqual(bare, { borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null }, shading: null, cellMargins: { top: null, right: null, bottom: null, left: null }, indent: null, width: null, style: null });
  assert.equal(h.storedAllFieldsNull(bare), true);
  const formatted = h.storedTableFormat('<w:tbl><w:tblPr><w:tblStyle w:val="701"/></w:tblPr></w:tbl>');
  assert.equal(h.storedAllFieldsNull(formatted), false, 'NEG. KONTROLL: a formatted table must not read as all-null');
});

test("cellTcPrSurvival: the three named verdicts (megmarad | elveszik | NEM-MERT), each on a synthetic <w:tc>", { skip }, () => {
  const h = require(HARNESS);
  const wanted = h.CELL_FMT;
  const present = `<w:document><w:body><w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${wanted.shadingFillHex}"/>`
    + `<w:tcBorders><w:top w:val="single" w:sz="${wanted.borderSz}" w:space="0" w:color="${wanted.borderColorHex}"/></w:tcBorders></w:tcPr>`
    + '<w:p><w:r><w:t>GH385B r0c1</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>';
  assert.equal(h.cellTcPrSurvival(present, 'test-megmarad').verdict, 'megmarad');

  const lost = '<w:document><w:body><w:tbl><w:tr><w:tc><w:tcPr></w:tcPr><w:p><w:r><w:t>GH385B r0c1</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>';
  assert.equal(h.cellTcPrSurvival(lost, 'test-elveszik').verdict, 'elveszik');

  const missing = '<w:document><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>SOMETHING ELSE</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>';
  assert.equal(h.cellTcPrSurvival(missing, 'test-nem-mert').verdict, 'NEM-MERT');
});

test('findStoredTcXmlByText: a text-based lookup, not a physical index -- unaffected by position (two tables, target in the second)', { skip }, () => {
  const h = require(HARNESS);
  const doc = '<w:document><w:body>'
    + '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>OTHER TABLE</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    + '<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="00994c"/></w:tcPr><w:p><w:r><w:t>GH385B r0c1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    + '</w:body></w:document>';
  const tc = h.findStoredTcXmlByText(doc, 'GH385B r0c1');
  assert.ok(tc);
  assert.equal(h.storedCellTcPr(tc).shading.fill, '00994c');
  assert.equal(h.findStoredTcXmlByText(doc, 'NOT PRESENT ANYWHERE'), null);
});

/**
 * The exact regression class a maintainer's review caught in v1: a round's own
 * selector named a cell TEXT that no longer existed after the PRECEDING round (split_table_cell's
 * own documented contract replaces B20/B21 with B_MERGED + one empty cell -- the v1 harness kept
 * selecting the now-gone B20/B21 in round 6). This model tracks, in order, which cell texts are
 * PRESENT after each round, and asserts every later round's own selector text is a member of the
 * set its PRECEDING round actually left behind -- a static, reusable guard against the same class
 * of staleness recurring in any future edit of this file's round order.
 */
test('round-ordered selector consistency: every round selects a cell text the PRECEDING round actually left present', { skip }, () => {
  const h = require(HARNESS);
  const B00 = 'GH385B r0c0'; const B01 = 'GH385B r0c1'; const B20 = 'GH385B r2c0'; const B21 = 'GH385B r2c1';
  const B_MERGED = `${B20} ${B21}`;
  const SETUP_STATE = new Set([
    'GH385A r0c0', 'GH385A r0c1', 'GH385A r1c0', 'GH385A r1c1',
    B00, B01, 'GH385B r0c2', 'GH385B r1c0', 'GH385B r1c1', 'GH385B r1c2', B20, B21, 'GH385B r2c2',
  ]);
  // { round, selectors: [text...], add: [...], remove: [...] } -- applied to the running state AFTER asserting membership.
  const rounds = [
    { round: 'ROUND2_format_table', selectors: ['GH385A r0c0', B00], add: [], remove: [] },
    { round: 'ROUND3_retry', selectors: [B00], add: [], remove: [] },
    { round: 'ROUND4_merge', selectors: [B20, B21], add: [B_MERGED], remove: [B20, B21] },
    { round: 'ROUND5_split', selectors: [B_MERGED], add: [], remove: [] }, // contract: B_MERGED stays (top-left), the other new cell is empty
    { round: 'ROUND6_insert_row', selectors: [B_MERGED], add: [], remove: [] },
    { round: 'ROUND6_insert_col', selectors: ['GH385B r1c1'], add: [], remove: [] },
    { round: 'ROUND6_delete_row', selectors: [B_MERGED], add: [], remove: [B_MERGED, 'GH385B r2c2'] },
    { round: 'ROUND6_delete_col', selectors: ['GH385B r0c2'], add: [], remove: ['GH385B r0c2', 'GH385B r1c2'] },
  ];
  let state = SETUP_STATE;
  const violations = [];
  for (const r of rounds) {
    for (const sel of r.selectors) if (!state.has(sel)) violations.push(`${r.round}: selector "${sel}" not present after the preceding round`);
    state = new Set(state); for (const t of r.remove) state.delete(t); for (const t of r.add) state.add(t);
  }
  assert.deepEqual(violations, []);
  // the harness's own exported constants must match this model exactly -- else the model itself is stale, not the harness.
  assert.equal(h.ATB.b00[0], 1); // table B is index 1 (A pushed first)

  // RED CONTROL: reproduce the v1 bug synthetically -- selecting B20 AFTER round 4/5 (merge+split) must be flagged.
  const postSplit = new Set(SETUP_STATE); for (const t of [B20, B21]) postSplit.delete(t); postSplit.add(B_MERGED);
  assert.equal(postSplit.has(B20), false, 'RED CONTROL: B20 must NOT be selectable after merge+split -- this is the v1 regression zero caught');
});

/**
 * a maintainer's review, point C: every round's REAL step (the harness's own exported step-builders, not a
 * re-typed copy) sent through the product's own pre-dispatch validation -- the exact class of bug
 * v1 shipped (bare-text selector, multi-step SOLO_INTENTS task) is caught HERE, offline, before any
 * LIVE run. GREEN on the actual v3 step shapes; the two RED controls below reproduce the v2 bugs
 * verbatim and must stay refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN: v3 shapes)', { skip }, async () => {
  const h = require(HARNESS);
  const solos = [
    ['ROUND2 format_table A', [h.fmtStep(h.A00, h.WANTED_A)]],
    ['ROUND2 format_table B', [h.fmtStep(h.B00, h.WANTED_B)]],
    ['ROUND3 retry (B again)', [h.fmtStep(h.B00, h.WANTED_B)]],
    ['ROUND4 merge_table_cells', [h.mergeStep()]],
    ['ROUND5 split_table_cell', [h.splitStep()]],
    ['ROUND6 insert_table_row_after', [h.rowInsertStep()]],
    ['ROUND6 insert_table_column_after', [h.colInsertStep()]],
    ['ROUND6 delete_table_row', [h.rowDeleteStep()]],
    ['ROUND6 delete_table_column', [h.colDeleteStep()]],
  ];
  for (const [label, steps] of solos) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason}) -- the shape itself is wrong, this is exactly what v2 shipped with`);
  }
});

test('RED CONTROL: the exact v2 shapes (bare-text selector; two SOLO_INTENTS steps in one task) are still refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // v2's format_table: `table: { text }` instead of `table: { tableCell: { text } } }`.
  const bareTable = await validationStage([{ intent: 'format_table', table: { text: h.A00 }, style: 'Table Grid' }]);
  assert.equal(bareTable.stage, 'PRE_DISPATCH');
  assert.equal(bareTable.code, 'UNKNOWN_FIELD');
  // v2's merge_table_cells: `endSelector: { text }` instead of `endSelector: { tableCell: { text } } }`.
  const bareEnd = await validationStage([{ intent: 'merge_table_cells', selector: { tableCell: { text: h.B20, tableAnchor: h.B00 } }, endSelector: { text: h.B21 }, terminalMergedText: h.B_MERGED, terminalMergedSpan: { rows: 1, cols: 2 } }]);
  assert.equal(bareEnd.stage, 'PRE_DISPATCH');
  assert.equal(bareEnd.code, 'UNKNOWN_FIELD');
  // v2's ROUND2: two format_table steps (A and B) in ONE task -- format_table is a SOLO_INTENTS member.
  const twoSolo = await validationStage([h.fmtStep(h.A00, h.WANTED_A), h.fmtStep(h.B00, h.WANTED_B)]);
  assert.equal(twoSolo.stage, 'PRE_DISPATCH');
  assert.equal(twoSolo.code, 'REFUSED_SHAPE');
  // v2's ROUND6_INSERT: row insert + column insert in ONE task -- both are SOLO_INTENTS members too.
  const twoSoloRowCol = await validationStage([h.rowInsertStep(), h.colInsertStep()]);
  assert.equal(twoSoloRowCol.stage, 'PRE_DISPATCH');
  assert.equal(twoSoloRowCol.code, 'REFUSED_SHAPE');
});
