'use strict';

/**
 * GH #466 U1-G8 (offline): set_table_dimensions takes `rowFlags` [{ row, cantSplit }] -- the row's stored w:trPr/w:cantSplit. LIVE-measured premises (the U1-G8 technique probes, prod DS): the public row object has NO setter
 * (row: [] / rowPr: null) and the ApiTableRow's OWN RowPr is in-session only; the engine row's Pr (apiRow.Row.Pr) mutated in place + Row.Set_Pr(host) STORES, on AND off -- that path is the word /13 Bridge
 * (docx.table.row.cantSplit.write/v1). `rowFlags` has NO live read, so it is STORED-ONLY: classify always APPLYs it (the Bridge write is idempotent), L1 / L2 skip it, the SAVED package is re-judged BY VALUE, and on a runtime below
 * /13 the step refuses, named, before anything is dispatched.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const td = require('../../src/adapters/docx/families/table-dimensions.cjs');
const TP = require('../../src/adapters/docx/families/table-props-stored.cjs');
const X = require('../../src/adapters/docx/table-props-stored-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const RI = require('../../src/core/runtime-identity.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const bridge = require('../../src/drivers/eurooffice/ds-bridge.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const ANCHOR = 'DIM r0c0';
const GATE = { runtime: { internalGate: { tableRowCantSplitWriteBridge: true } } };

// ---- fixtures: the live-shaped observation (the driver's per-table dimensions) and the stored XML ---------------------------------------------------------------------------------------

const cellD = w => ({ width: { type: 'dxa', w } });
const dims = (over = {}) => ({ rows: [{ height: null, cells: [1134, 1134, 1134].map(cellD) }, { height: null, cells: [1134, 1134, 1134].map(cellD) }], layout: null, grid: [1134, 1134, 1134], ...over });
function obsOf(gate = null, dimensions = dims()) {
  const cell = text => ({ text, paragraphs: 1, simple: true, format: {} });
  const rows = [[cell(ANCHOR), cell('DIM r0c1'), cell('DIM r0c2')], [cell('DIM r1c0'), cell('DIM r1c1'), cell('DIM r1c2')]];
  const html = `<table><tr><td>${ANCHOR}</td><td>DIM r0c1</td><td>DIM r0c2</td></tr><tr><td>DIM r1c0</td><td>DIM r1c1</td><td>DIM r1c2</td></tr></table>`;
  return { primary: normalizeInventory({ html, document: { tables: [{ rows, gridCalc: null, format: {}, dimensions }], tableStyles: [] }, ...(gate || {}) }) };
}
const stepOf = (fields, table = { tableCell: { text: ANCHOR } }) => ({ intent: 'set_table_dimensions', table, ...fields });
const planOf = fields => td.plan(stepOf(fields), 0);
const opOf = fields => planOf(fields).operation;
const FLAGS = [{ row: 1, cantSplit: true }];

const tcell = text => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const trow = (cells, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const tbl = rows => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const T0 = (r0 = '', r1 = '') => tbl([trow([tcell('A0'), tcell('A1')], r0), trow([tcell('A2'), tcell('A3')], r1)]);
const T1 = tbl([trow([tcell('B0'), tcell('B1')], '<w:cantSplit/>'), trow([tcell('B2'), tcell('B3')])]);
const docOf = (...tables) => `<w:document><w:body>${tables.join('<w:p><w:r><w:t>between</w:t></w:r></w:p>')}</w:body></w:document>`;
const stored = xml => X.storedTableProps(xml).tables;
const BEFORE = stored(docOf(T0(), T1));
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });

// ---- the stored reader ----------------------------------------------------------------------------------------------------------------------------------------------------------

test('reader POS: a row\'s w:trPr/w:cantSplit is seen (bare element, val 1, val 0, absent), per row, in document order', () => {
  const t = stored(docOf(T0('<w:cantSplit/>', ''), T1));
  assert.deepEqual(t[0].rows.map(r => r.cantSplit), [true, false]);
  assert.deepEqual(t[1].rows.map(r => r.cantSplit), [true, false]);
  assert.deepEqual(stored(docOf(T0('<w:cantSplit w:val="0"/>', '<w:cantSplit w:val="1"/>')))[0].rows.map(r => r.cantSplit), [false, true]);
  assert.deepEqual(stored(docOf(T0('<w:cantSplit w:val="false"/>', '<w:cantSplit w:val="on"/>')))[0].rows.map(r => r.cantSplit), [false, true]);
});
test('reader NEG: a nested table\'s row never leaks into its parent; a cell-level element is not the row\'s; a tracked trPrChange is cut out; a table of rows without trPr states false', () => {
  const nested = '<w:tbl><w:tblPr/><w:tr><w:tc><w:tbl><w:tblPr/><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>';
  const n = stored(nested); assert.equal(n.length, 1); assert.equal(n[0].rows[0].cantSplit, false, 'the nested row\'s cantSplit is not the parent row\'s');
  const inCell = '<w:tbl><w:tblPr/><w:tr><w:tc><w:tcPr><w:cantSplit/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
  assert.equal(stored(inCell)[0].rows[0].cantSplit, false, 'a w:cantSplit outside the row\'s own trPr is not the row\'s');
  const tracked = '<w:tbl><w:tblPr/><w:tr><w:trPr><w:trPrChange w:id="1"><w:trPr><w:cantSplit/></w:trPr></w:trPrChange></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>';
  assert.equal(stored(tracked)[0].rows[0].cantSplit, false, 'the OLD properties of a tracked change are not the stored value');
  assert.deepEqual(stored(docOf(T0()))[0].rows.map(r => r.cantSplit), [false, false]);
});

// ---- plan + schema --------------------------------------------------------------------------------------------------------------------------------------------------------------

test('plan: rowFlags -- a non-empty array of exactly { row, cantSplit }, row a non-negative integer, cantSplit a boolean, no row twice; sorted; a rowFlags-only step is a valid step', () => {
  const p = planOf({ rowFlags: [{ row: 3, cantSplit: false }, { row: 1, cantSplit: true }] });
  assert.equal(p.ok, true, p.detail); assert.deepEqual(p.operation.fields.rowFlags, [{ row: 1, cantSplit: true }, { row: 3, cantSplit: false }]);
  for (const bad of [[], 'x', [{ row: 0 }], [{ cantSplit: true }], [{ row: -1, cantSplit: true }], [{ row: 0.5, cantSplit: true }], [{ row: 0, cantSplit: 'true' }], [{ row: 0, cantSplit: 1 }], [{ row: 0, cantSplit: true, extra: 1 }],
    [{ row: 0, cantSplit: true }, { row: 0, cantSplit: false }], [null]]) assert.equal(planOf({ rowFlags: bad }).ok, false, JSON.stringify(bad));
  assert.equal(planOf({ rowFlags: FLAGS, layout: 'fixed' }).ok, true, 'a mixed step plans');
  assert.ok(td.FIELDS.includes('rowFlags')); assert.deepEqual([...td.STORED_ONLY_FIELDS], ['rowFlags']);
});
test('schema: validateDocxWriteRequest accepts rowFlags (alone and mixed) and refuses the wrong shapes; the field is in the published step schema', () => {
  const s = f => ({ intent: 'set_table_dimensions', table: { tableCell: { text: 'A0' } }, ...f });
  assert.equal(check(s({ rowFlags: FLAGS })).ok, true, JSON.stringify(check(s({ rowFlags: FLAGS }))));
  assert.equal(check(s({ rowFlags: FLAGS, rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] })).ok, true);
  for (const bad of [[], [{ row: 0 }], [{ row: 0, cantSplit: 'yes' }], [{ row: -1, cantSplit: true }], [{ row: 0, cantSplit: true, x: 1 }], 'x']) assert.equal(check(s({ rowFlags: bad })).ok, false, JSON.stringify(bad));
  assert.equal(check(s({})).ok, false, 'at least one field still required'); assert.match(JSON.stringify(check(s({}))), /rowFlags/);
  assert.ok(D.DOCX_STEP_SCHEMAS ? D.DOCX_STEP_SCHEMAS.set_table_dimensions.properties.rowFlags : true);
});

// ---- the runtime gate: classify / resolve / lower -------------------------------------------------------------------------------------------------------------------------------

test('classify: rowFlags FAIL_CLOSEDs, named, when the word /13 Bridge gate is not proven (no gate at all, or other gate keys only); a step WITHOUT rowFlags never consults it', () => {
  const op = opOf({ rowFlags: FLAGS });
  assert.deepEqual(td.classify(obsOf().primary, op), { state: 'FAIL_CLOSED', evidence: { reason: td.ROW_CANTSPLIT_GATE_REASON } });
  assert.equal(td.ROW_CANTSPLIT_GATE_REASON, 'table-row-cantsplit-write-runtime-not-proven');
  assert.equal(td.classify(obsOf({ runtime: { internalGate: { tableExactHeightWriteBridge: true } } }).primary, op).evidence.reason, td.ROW_CANTSPLIT_GATE_REASON, 'another key does not open it');
  assert.equal(td.classify(obsOf({ runtime: { internalGate: { tableRowCantSplitWriteBridge: false } } }).primary, op).state, 'FAIL_CLOSED');
  assert.equal(td.classify(obsOf().primary, opOf({ layout: 'fixed' })).state, 'APPLY', 'an unrelated step is untouched by the new gate');
});
test('classify: once proven, rowFlags is ALWAYS APPLY -- never SATISFIED-before-dispatch (no live read); a mixed step whose live fields are done still APPLYs; a row out of range is named', () => {
  const op = opOf({ rowFlags: FLAGS });
  assert.equal(td.classify(obsOf(GATE).primary, op).state, 'APPLY');
  const done = obsOf(GATE, dims({ layout: 'fixed' }));
  assert.equal(td.classify(done.primary, opOf({ layout: 'fixed' })).state, 'SATISFIED', 'CONTROL: the live field alone is satisfied');
  assert.equal(td.classify(done.primary, opOf({ layout: 'fixed', rowFlags: FLAGS })).state, 'APPLY', 'with a rowFlags request the same table is NOT satisfied-before-dispatch');
  const out = td.classify(obsOf(GATE).primary, opOf({ rowFlags: [{ row: 9, cantSplit: true }] }));
  assert.deepEqual([out.state, out.evidence.reason], ['FAIL_CLOSED', 'table-row-not-found']);
});
test('resolve: the SAME gate check, named ambiguity, before target matching; proven -> the target resolves', () => {
  const op = opOf({ rowFlags: FLAGS });
  const r = td.resolve(obsOf().primary, op.selector, { operation: op });
  assert.deepEqual([r.ok, r.ambiguity], [false, 'TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_NOT_PROVEN']);
  const g = td.resolve(obsOf(GATE).primary, op.selector, { operation: op }); assert.equal(g.ok, true, JSON.stringify(g)); assert.deepEqual(g.target.fields.rowFlags, FLAGS);
});
test('lower: meta.bridgeTableRowCantSplitWrite is true ONLY when the step carries rowFlags; every other step stays byte-identical (no flag)', () => {
  const metaOf = fields => { const op = opOf(fields); return td.lower(op, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields, spans: [[1, 1, 1], [1, 1, 1]] }).meta; };
  assert.equal(metaOf({ rowFlags: FLAGS }).bridgeTableRowCantSplitWrite, true);
  assert.deepEqual(metaOf({ rowFlags: FLAGS }).fields.rowFlags, FLAGS);
  for (const f of [{ layout: 'fixed' }, { columnWidths: [1000, 2000, 3000] }, { rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] }]) assert.equal('bridgeTableRowCantSplitWrite' in metaOf(f), false, JSON.stringify(f));
});

// ---- commandBody: the dispatched mechanism, in a vm against a fake editor -------------------------------------------------------------------------------------------------------

function fakeEditor() {
  const log = [];
  const strict = obj => new Proxy(obj, { get(t, k) { if (typeof k === 'symbol' || k in t) return t[k]; if (['then', 'toJSON'].includes(k)) return undefined; throw new Error(`non-public access: ${String(k)}`); } });
  const mkCell = (r, c) => strict({ GetContent: () => ({ GetText: () => (r === 0 && c === 0 ? ANCHOR : `DIM r${r}c${c}`) }), SetWidth: (...a) => log.push(['SetWidth', r, c, ...a]) });
  const rows = [0, 1].map(r => { const cells = [0, 1, 2].map(c => mkCell(r, c)); return strict({ GetCellsCount: () => 3, GetCell: i => cells[i], SetHeight: (...a) => log.push(['SetHeight', r, ...a]) }); });
  const table = strict({ GetRowsCount: () => 2, GetRow: i => rows[i], SetTableLayout: v => log.push(['SetTableLayout', v]) });
  const other = { GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => 1, GetCell: () => ({ GetContent: () => ({ GetText: () => 'unrelated' }) }) }) };
  const bridgeLog = [];
  return { ctx: { Api: { GetDocument: () => ({ GetAllTables: () => [other, table] }) }, __eoGh466TableRowCantSplitWrite: a => { bridgeLog.push(JSON.parse(JSON.stringify(a))); return { ok: true }; } }, log, bridgeLog };
}
const metaOf = fields => { const op = opOf(fields); return td.lower(op, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields, spans: [[1, 1, 1], [1, 1, 1]] }).meta; };
const run = (ctx, meta) => vm.runInNewContext(`(function(){ ${td.commandBody(meta)} })()`, ctx);

test('commandBody: one Bridge call per flag with the MATCHED table\'s 0-based doc.GetAllTables() index (not the hit index); NO public setter is touched by a rowFlags-only step', () => {
  const { ctx, log, bridgeLog } = fakeEditor();
  run(ctx, metaOf({ rowFlags: [{ row: 0, cantSplit: false }, { row: 1, cantSplit: true }] }));
  assert.deepEqual(bridgeLog, [{ table: 1, row: 0, cantSplit: false }, { table: 1, row: 1, cantSplit: true }]);
  assert.deepEqual(log, [], 'no public write at all');
});
test('commandBody: a MIXED step writes the public fields first and the Bridge flags last; neither blocks the other', () => {
  const { ctx, log, bridgeLog } = fakeEditor();
  run(ctx, metaOf({ rowFlags: FLAGS, layout: 'fixed', rowHeights: [{ row: 0, height: 600, rule: 'atLeast' }] }));
  assert.deepEqual(log, [['SetHeight', 0, 'atLeast', 600], ['SetTableLayout', 'fixed']]); assert.deepEqual(bridgeLog, [{ table: 1, row: 1, cantSplit: true }]);
});
test('commandBody NEG: the Bridge function absent, a row out of range, a non-boolean value -- the WHOLE command aborts, NOTHING is written (atomic-or-nothing)', () => {
  const noFn = fakeEditor(); delete noFn.ctx.__eoGh466TableRowCantSplitWrite; run(noFn.ctx, metaOf({ rowFlags: FLAGS, layout: 'fixed' })); assert.deepEqual(noFn.log, [], 'no Bridge client -> the layout is not written either');
  const oob = fakeEditor(); run(oob.ctx, metaOf({ rowFlags: [{ row: 5, cantSplit: true }], layout: 'fixed' })); assert.deepEqual([oob.log, oob.bridgeLog], [[], []]);
  const bad = fakeEditor(); const m = metaOf({ rowFlags: FLAGS, layout: 'fixed' }); run(bad.ctx, { ...m, fields: { ...m.fields, rowFlags: [{ row: 1, cantSplit: 'true' }] } }); assert.deepEqual([bad.log, bad.bridgeLog], [[], []]);
});
test('the family stays PUBLIC API only: no internal model object (.Row / .Pr / Set_Pr / CantSplit) in the family source -- the internal path lives in the Bridge, not here', () => {
  const src = require('node:fs').readFileSync(require.resolve('../../src/adapters/docx/families/table-dimensions.cjs'), 'utf8');
  const code = src.split('\n').filter(l => !/^\s*(\/\/|\*|\/\*)/.test(l)).join('\n');
  assert.equal(/\.Row\b|\.Pr\b|Set_Pr|\.CantSplit/.test(code), false);
});

// ---- verify: L1 / L2 skip the stored-only field ---------------------------------------------------------------------------------------------------------------------------------

test('verifyPrimitive / wholeTaskChecks: a rowFlags-ONLY step has nothing the live read can prove (ok, stored-only); a MIXED step judges its live fields; verifyPreservation holds for an unchanged live read', () => {
  const only = opOf({ rowFlags: FLAGS }); const b = obsOf(GATE); const a = obsOf(GATE);
  assert.equal(td.verifyPrimitive(only, b, a).ok, true); assert.equal(td.verifyPrimitive(only, b, a).evidence.storedOnly, true);
  assert.equal(td.wholeTaskChecks(only, a)[0].ok, true);
  const mixed = opOf({ rowFlags: FLAGS, layout: 'fixed' });
  assert.equal(td.verifyPrimitive(mixed, b, obsOf(GATE, dims({ layout: 'fixed' }))).ok, true, 'the live layout landed');
  assert.equal(td.verifyPrimitive(mixed, b, a).ok, false, 'the live layout did NOT land -> the live half fails');
  assert.equal(td.wholeTaskChecks(mixed, a)[0].ok, false);
  assert.equal(td.verifyPreservation(only, b, a).ok, true);
});

// ---- the saved-package verify ---------------------------------------------------------------------------------------------------------------------------------------------------

const sop = fields => td.plan(stepOf(fields, { tableCell: { text: 'A0' } }), 0).operation; // the STORED fixture's own first cell text
test('stored verify: the target rows hold EXACTLY the request, on AND off; every other row / table / text is unchanged', () => {
  const on = sop({ rowFlags: [{ row: 1, cantSplit: true }] });
  const after = stored(docOf(T0('', '<w:cantSplit/>'), T1));
  const v = TP.storedTablePropsVerify(on, BEFORE, after); assert.equal(v.status, 'VERIFIED'); assert.deepEqual(v.stored, { rowFlags: [{ row: 1, cantSplit: true }] });
  assert.equal(TP.storedTablePropsVerify(on, BEFORE, BEFORE).status, 'MISMATCH', 'NEG: nothing stored'); assert.deepEqual(TP.storedTablePropsVerify(on, BEFORE, BEFORE).mismatches.map(m => m.part), ['t0.r1.cantSplit']);
  const withOff = stored(docOf(T0('<w:cantSplit/>', '<w:cantSplit/>'), T1)); // OFF round shape: a seeded row goes to false
  const offOp = sop({ rowFlags: [{ row: 0, cantSplit: false }] }); const seeded = stored(docOf(T0('<w:cantSplit/>', ''), T1));
  assert.equal(TP.storedTablePropsVerify(offOp, seeded, stored(docOf(T0(), T1))).status, 'VERIFIED', 'the seeded true goes to false');
  assert.equal(TP.storedTablePropsVerify(offOp, seeded, seeded).status, 'MISMATCH');
  assert.deepEqual(TP.storedTablePropsVerify(on, BEFORE, withOff).mismatches.map(m => m.part), ['t0.r0.cantSplit (must not change)'], 'NEG: an UNnamed row moved with the write');
  const otherTable = stored(docOf(T0('', '<w:cantSplit/>'), T1.replace('<w:trPr><w:cantSplit/></w:trPr>', ''))); assert.deepEqual(TP.storedTablePropsVerify(on, BEFORE, otherTable).mismatches.map(m => m.part), ['t1.r0.cantSplit (must not change)']);
  const textMoved = stored(docOf(T0('', '<w:cantSplit/>').replace('A3', 'AX'), T1)); assert.equal(TP.storedTablePropsVerify(on, BEFORE, textMoved).status, 'MISMATCH');
  assert.equal(TP.storedTablePropsVerify(on, BEFORE, after.slice(0, 1)).status, 'MISMATCH', 'the table count moved');
});
test('stored verify: a row the BEFORE package does not have is NOT_MEASURED (named); a step without rowFlags is "no stored request"; several rows are judged together', () => {
  const miss = TP.storedTablePropsVerify(sop({ rowFlags: [{ row: 7, cantSplit: true }] }), BEFORE, BEFORE); assert.deepEqual([miss.status, miss.failureReason], ['NOT_MEASURED', 'before-stored-row-not-found']);
  assert.equal(TP.storedTablePropsVerify(sop({ layout: 'fixed' }), BEFORE, BEFORE).failureReason, 'no-stored-table-property-request');
  const both = sop({ rowFlags: [{ row: 0, cantSplit: true }, { row: 1, cantSplit: true }] });
  assert.equal(TP.storedTablePropsVerify(both, BEFORE, stored(docOf(T0('<w:cantSplit/>', '<w:cantSplit/>'), T1))).status, 'VERIFIED');
  assert.equal(TP.storedTablePropsVerify(both, BEFORE, stored(docOf(T0('<w:cantSplit/>', ''), T1))).status, 'MISMATCH', 'one of two rows missing');
});

const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = o => ({ execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }] } });
test('run / apply (set_table_dimensions): the stored flags are the receipt readback (stored-package); MISMATCH -> TABLE_PROPS_NOT_STORED; NOT_MEASURED -> TABLE_PROPS_VERIFY_NOT_MEASURED; a live-only step is not touched', async () => {
  const s = stepOf({ rowFlags: [{ row: 1, cantSplit: true }] }, { tableCell: { text: 'A0' } }); const o = td.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(docOf(T0(), T1)); const post = pkg(docOf(T0('', '<w:cantSplit/>'), T1));
  const pv = await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(pv.status, 'VERIFIED'); assert.deepEqual(pv.stored, { rowFlags: [{ row: 1, cantSplit: true }] });
  const done = R.applyStoredReadback(D.applyTablePropsStoredVerify({ ...okReceipt, operations: [{ id: o.id, status: 'APPLIED', readback: null, readbackSource: 'none' }] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readback, done.operations[0].readbackSource], [{ rowFlags: [{ row: 1, cantSplit: true }] }, 'stored-package']);
  const bad = await D.runTablePropsStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  const rb = D.applyTablePropsStoredVerify({ ...okReceipt }, bad); assert.deepEqual([bad.status, rb.ok, rb.code], ['MISMATCH', false, W.WRITE_ERRORS.TABLE_PROPS_NOT_STORED]);
  const nm = await D.runTablePropsStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(nm.status, 'NOT_MEASURED');
  assert.equal(D.applyTablePropsStoredVerify({ ...okReceipt }, nm).code, W.WRITE_ERRORS.TABLE_PROPS_VERIFY_NOT_MEASURED);
  const live = stepOf({ layout: 'fixed' }, { tableCell: { text: 'A0' } }); const lo = td.plan(live, 0).operation;
  assert.equal(await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [live] } }, r: okReceipt, final: finalOf(lo), prePackageBytes: pre }), null, 'a live-only dimensions step keeps today\'s behaviour');
  const two = await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [s, { ...s, id: 's9', rowFlags: [{ row: 0, cantSplit: true }] }] } }, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }, { operationId: 's9', status: 'APPLIED' }] } }, prePackageBytes: pre });
  assert.deepEqual([two.status, /only applied one/.test(two.failureReason)], ['NOT_MEASURED', true], 'two stored-only steps in one task are not judged');
});

// ---- the Bridge plumbing: runtime list, gate key, client, prelude ----------------------------------------------------------------------------------------------------------------

test('runtime gate: the capability is /13+ -- the driver\'s gate key is true on /13 and /14, false on every older word revision and on no runtime; the inventory copies the key', () => {
  //  (the production host LIVE finding): the /14 Bridge block carries every /13 capability,
  // so a /13-only list that omits /14 is a REGRESSION, not a narrower hard-gate -- widened.
  // GH #441 U-AF2: /17 widens this list too (build-rev17.py's substitution is scoped to the new
  // docx.shape.textbox.autofit.write/v1 handler alone, so tableRowCantSplitWrite stays byte-identical on it).
  assert.deepEqual(RI.DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_IDS, ['9.3.5|euro-office-bridge-word-v1/9.3.5.0/13', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/14', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/15', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/16', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/17', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/18', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/19']);
  const id = n => `9.3.5|euro-office-bridge-word-v1/9.3.5.0/${n}`;
  assert.equal(driver.internalGateOf(id(13)).tableRowCantSplitWriteBridge, true);
  assert.equal(driver.internalGateOf(id(14)).tableRowCantSplitWriteBridge, true);
  for (const n of [5, 6, 7, 8, 9, 10, 11, 12]) assert.equal(driver.internalGateOf(id(n)).tableRowCantSplitWriteBridge, false, `/${n}`);
  assert.equal(driver.internalGateOf(null).tableRowCantSplitWriteBridge, false);
  const inv = normalizeInventory({ html: '<p>x</p>', document: { tables: [] }, runtime: { internalGate: { tableRowCantSplitWriteBridge: true } } });
  assert.equal(inv.internalGate.tableRowCantSplitWriteBridge, true);
  assert.equal(normalizeInventory({ html: '<p>x</p>', document: { tables: [] }, runtime: { internalGate: {} } }).internalGate.tableRowCantSplitWriteBridge, false, 'an absent key is false, never undefined');
  assert.ok(RI.ACCEPTED_RUNTIMES.docx.some(r => /\/13$/.test(r.patchVersion)));
});
test('Bridge client: the capability id is the pinned one; a well-shaped receipt is ok (alreadySet carried); a malformed one is UNEXPECTED_SHAPE; pre-write refusals are mutation NONE, write-threw / readback-mismatch UNKNOWN', () => {
  const W_ = bridge.BRIDGE_WRITES.TABLE_ROW_CANTSPLIT_WRITE; assert.deepEqual([W_.id, W_.version, W_.kind], ['docx.table.row.cantSplit.write/v1', 1, 'WRITE']);
  const call = (reply, args = { table: 1, row: 1, cantSplit: true }) => vm.runInNewContext(`${bridge.BRIDGE_TABLE_ROW_CANTSPLIT_WRITE_CLIENT_SRC}; __eoBridgeTableRowCantSplitWrite({ write: () => (REPLY) }, 'x', ARGS)`.replace('REPLY', JSON.stringify(reply)).replace('ARGS', JSON.stringify(args)), {});
  const ok = (over = {}) => ({ ok: true, value: { table: 1, row: 1, requested: true, inSessionBefore: false, inSessionAfter: true, applied: 'Set_Pr', alreadySet: false, ...over } });
  assert.deepEqual(JSON.parse(JSON.stringify(call(ok()))), { ok: true, alreadySet: false });
  assert.deepEqual(JSON.parse(JSON.stringify(call(ok({ applied: null, alreadySet: true, inSessionBefore: true })))), { ok: true, alreadySet: true });
  for (const bad of [ok({ requested: false }), ok({ inSessionAfter: false }), ok({ row: 0 }), ok({ applied: 42 }), ok({ applied: '' }), ok({ applied: null }), { ok: true, value: { table: 1 } }, { ok: true }, null, 'x', { ok: false }]) assert.equal(call(bad).reason, 'UNEXPECTED_SHAPE', JSON.stringify(bad));
  for (const r of ['bad-args', 'document-unavailable', 'table-not-found', 'row-not-found', 'internal-missing']) assert.deepEqual([call({ ok: false, reason: r }).mutation, call({ ok: false, reason: r }).reason], ['NONE', `BRIDGE:${r}`]);
  for (const r of ['write-threw', 'readback-mismatch']) assert.deepEqual([call({ ok: false, reason: r }).mutation, call({ ok: false, reason: r }).uncertain], ['UNKNOWN', true]);
});
test('driver prelude: gh466TableRowCantSplitWriteClientOnly() parses, defines __eoGh466TableRowCantSplitWrite, names the pinned capability and the /13-only runtime list', () => {
  const src = driver.gh466TableRowCantSplitWriteClientOnly(); new vm.Script(src);
  assert.match(src, /__eoGh466TableRowCantSplitWrite = \(fields\)/); assert.match(src, /docx\.table\.row\.cantSplit\.write\/v1/); assert.match(src, /9\.3\.5\.0\/13/); assert.equal(/9\.3\.5\.0\/12/.test(src), false);
});
