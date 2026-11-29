'use strict';
// R3b U8: createDocxWriteExecution (and its statement order) lives in docx-write-execution.cjs

/**
 * GH #466 U1-G7 / U1-G8 (offline): format_table takes `alignment` (left | center | right) and `cellSpacingTwips`, format_table_cell takes `verticalAlign` (top | center | bottom). LIVE-measured premises (the U1-G7 technique
 * probe, prod DS): table.SetJc center / right store, `left` is the OOXML default and the engine writes NO w:jc; table.SetCellSpacing(2n) stores w = n (the engine writes HALF of what it is given); cell.SetVerticalAlign top / center /
 * bottom store exactly. None has a live read, so all three are STORED-ONLY: classify always APPLYs them, L1 / L2 skip them, and the SAVED package is re-judged BY VALUE (the engine re-serialises parts of a real write).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const tf = require('../../src/adapters/docx/families/table-format.cjs');
const tc = require('../../src/adapters/docx/families/table-cell-format.cjs');
const TP = require('../../src/adapters/docx/families/table-props-stored.cjs');
const X = require('../../src/adapters/docx/table-props-stored-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const cell = (text, tcPr = '') => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const tbl = (tblPr, rows) => `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map(r => `<w:tr>${r.join('')}</w:tr>`).join('')}</w:tbl>`;
const T0 = (tblPr = '', v = '') => tbl(tblPr, [[cell('A0', v), cell('A1')], [cell('A2'), cell('A3')]]);
const T1 = tbl('<w:jc w:val="center"/><w:tblCellSpacing w:w="40" w:type="dxa"/>', [[cell('B0', '<w:vAlign w:val="center"/>'), cell('B1')]]);
const docOf = (...tables) => `<w:document><w:body>${tables.join('<w:p><w:r><w:t>between</w:t></w:r></w:p>')}</w:body></w:document>`;
const stored = xml => X.storedTableProps(xml).tables;
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const fstep = (extra, table = { tableCell: { text: 'A0' } }) => ({ intent: 'format_table', table, ...extra });
const cstep = (extra, selector = { tableCell: { text: 'A0' } }) => ({ intent: 'format_table_cell', selector, ...extra });
const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });
const fop = (extra, table) => tf.plan(fstep(extra, table), 0).operation;
const cop = (extra, selector) => tc.plan(cstep(extra, selector), 0).operation;

// ---- the stored reader -----------------------------------------------------------------------------------------------------------------------------------------------------------

test('reader POS: every seeded value of the control table and the plain target are seen (jc, per-side spacing, vAlign, cell text), in document order', () => {
  const t = stored(docOf(T0(), T1));
  assert.equal(t.length, 2);
  assert.deepEqual([t[0].jc, t[0].cellSpacing, t[0].rows[0].cells[0].vAlign], [null, null, null]);
  assert.deepEqual([t[1].jc, t[1].cellSpacing, t[1].rows[0].cells[0].vAlign, t[1].rows[0].cells[1].vAlign], ['center', { w: '40', type: 'dxa' }, 'center', null]);
  assert.deepEqual(t[0].rows.map(r => r.cells.map(c => c.text)), [['A0', 'A1'], ['A2', 'A3']]);
});
test('reader NEG: no tables / an unreadable part; a NESTED table never leaks into its parent; a tracked tblPrChange is cut out; a multi-paragraph cell joins its text', () => {
  assert.deepEqual(stored('<w:document><w:body><w:p/></w:body></w:document>'), []);
  assert.equal(X.storedTableProps('').tables, null); assert.equal(X.storedTableProps(undefined).reason, 'document-xml-unreadable');
  const nested = '<w:tbl><w:tblPr><w:jc w:val="right"/></w:tblPr><w:tr><w:tc><w:tcPr><w:vAlign w:val="bottom"/></w:tcPr><w:tbl><w:tblPr><w:jc w:val="left"/></w:tblPr><w:tr><w:tc><w:tcPr><w:vAlign w:val="top"/></w:tcPr><w:p><w:r><w:t>in</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>out</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const n = stored(nested); assert.equal(n.length, 1); assert.deepEqual([n[0].jc, n[0].rows[0].cells[0].vAlign], ['right', 'bottom'], 'the nested table\'s jc / vAlign are not the parent\'s');
  const tracked = '<w:tbl><w:tblPr><w:jc w:val="center"/><w:tblPrChange w:id="1"><w:tblPr><w:jc w:val="right"/></w:tblPr></w:tblPrChange></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>';
  assert.equal(stored(tracked)[0].jc, 'center', 'the OLD properties of a tracked change are not the stored value');
  const trackedOnly = '<w:tbl><w:tblPr><w:tblPrChange w:id="1"><w:tblPr><w:jc w:val="right"/><w:tblCellSpacing w:w="9" w:type="dxa"/></w:tblPr></w:tblPrChange></w:tblPr><w:tr><w:tc><w:tcPr><w:tcPrChange w:id="2"><w:tcPr><w:vAlign w:val="bottom"/></w:tcPr></w:tcPrChange></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
  assert.deepEqual([stored(trackedOnly)[0].jc, stored(trackedOnly)[0].cellSpacing, stored(trackedOnly)[0].rows[0].cells[0].vAlign], [null, null, null], 'a table whose ONLY jc / spacing / vAlign sit inside a tracked change states none');
  const noOwnPr = '<w:tbl><w:tr><w:tc><w:tbl><w:tblPr><w:jc w:val="center"/></w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>';
  assert.equal(stored(noOwnPr)[0].jc, null, 'a table without its own tblPr does not borrow its nested table\'s');
  assert.equal(stored('<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')[0].rows[0].cells[0].text, 'a b');
});

// ---- plan + schema -----------------------------------------------------------------------------------------------------------------------------------------------------------------

test('plan: format_table alignment / cellSpacingTwips and format_table_cell verticalAlign are accepted; everything else is a named refusal', () => {
  for (const a of ['left', 'center', 'right']) assert.equal(fop({ alignment: a }).fields.alignment, a);
  assert.deepEqual(fop({ cellSpacingTwips: 60 }).fields, { cellSpacingTwips: 60 });
  assert.deepEqual(fop({ alignment: 'center', cellSpacingTwips: 15840, shading: '#112233' }).fields.cellSpacingTwips, 15840);
  for (const v of ['top', 'center', 'bottom']) assert.equal(cop({ verticalAlign: v }).fields.verticalAlign, v);
  for (const [extra, re] of [[{ alignment: 'justify' }, /alignment must be one of/], [{ alignment: 'both' }, /alignment must be one of/], [{ alignment: 1 }, /alignment must be one of/], [{ cellSpacingTwips: 0 }, /between 1 and 15840/], [{ cellSpacingTwips: 15841 }, /between 1 and 15840/],
    [{ cellSpacingTwips: 1.5 }, /between 1 and 15840/], [{ cellSpacingTwips: '60' }, /between 1 and 15840/]]) { const r = tf.plan(fstep(extra), 0); assert.equal(r.ok, false, JSON.stringify(extra)); assert.match(r.detail, re); }
  for (const v of ['both', 'middle', '', 1]) { const r = tc.plan(cstep({ verticalAlign: v }), 0); assert.equal(r.ok, false, String(v)); assert.match(r.detail, /verticalAlign must be one of/); }
  assert.equal(tf.plan(fstep({}), 0).ok, false); assert.equal(tc.plan(cstep({}), 0).ok, false);
  assert.equal(tf.plan(fstep({ valign: 'top' }), 0).ok, false); assert.equal(tc.plan(cstep({ alignment: 'left' }), 0).ok, false, 'the table field is not a cell field');
});
test('schema: the three fields validate; an unknown value / a zero / an out-of-range spacing / a cell field on the table step are refused BEFORE dispatch; "at least one field" names the new fields', () => {
  for (const s of [fstep({ alignment: 'right' }), fstep({ cellSpacingTwips: 100 }), cstep({ verticalAlign: 'bottom' }), fstep({ alignment: 'left', borders: { top: { style: 'none' } } })]) assert.equal(check(s).ok, true, JSON.stringify(s));
  for (const s of [fstep({ alignment: 'justify' }), fstep({ cellSpacingTwips: 0 }), fstep({ cellSpacingTwips: 15841 }), cstep({ verticalAlign: 'both' }), fstep({ verticalAlign: 'top' }), cstep({ alignment: 'left' })]) {
    const r = check(s); assert.equal(r.ok, false, JSON.stringify(s)); assert.equal(r.stage, 'PRE_DISPATCH'); assert.equal(r.dispatched, false);
  }
  assert.match(check(fstep({})).reason, /alignment, cellSpacingTwips/); assert.match(check(cstep({})).reason, /verticalAlign/);
  assert.equal(D.DOCX_STEP_SCHEMAS.format_table.properties.cellSpacingTwips.maximum, 15840);
});

// ---- the executor body (a fake public API: the calls, the engine value, the atomic-or-nothing guard) -------------------------------------------------------------------------------

function fakeApi({ withSetJc = true, withSpacing = true, withVAlign = true } = {}) {
  const log = [];
  const mkCell = text => ({ GetContent: () => ({ GetText: () => text }), ...(withVAlign ? { SetVerticalAlign: v => log.push(['cell.SetVerticalAlign', text, v]) } : {}), SetShd: () => log.push(['cell.SetShd']), SetCellPr: () => log.push(['cell.SetCellPr']) });
  const rows = [['A0', 'A1'], ['A2', 'A3']].map(r => r.map(mkCell));
  const table = { GetRowsCount: () => rows.length, GetRow: i => ({ GetCellsCount: () => rows[i].length, GetCell: j => rows[i][j] }), ...(withSetJc ? { SetJc: v => log.push(['table.SetJc', v]) } : {}), ...(withSpacing ? { SetCellSpacing: v => log.push(['table.SetCellSpacing', v]) } : {}), SetShd: () => log.push(['table.SetShd']) };
  return { log, Api: { GetDocument: () => ({ GetAllTables: () => [table] }), CreateTableCellPr: () => ({}) } };
}
const run = (body, api) => new Function('Api', body)(api.Api);
const lowered = (op, family) => { const target = family === 'table' ? { kind: 'table_format', tableAnchor: null, anchorText: 'A0', fields: op.fields, expectedStyleId: null } : { kind: 'table_cell_format', tableAnchor: null, anchorText: 'A0', fields: op.fields }; return family === 'table' ? tf.lower(op, target) : tc.lower(op, target); };

test('execute: alignment -> table.SetJc(value), cellSpacingTwips n -> table.SetCellSpacing(2n) (the engine stores half), verticalAlign -> cell.SetVerticalAlign(value); a missing setter writes NOTHING (atomic)', () => {
  let api = fakeApi(); run(lowered(fop({ alignment: 'center', cellSpacingTwips: 60 }), 'table').body, api); assert.deepEqual(api.log, [['table.SetJc', 'center'], ['table.SetCellSpacing', 120]]);
  api = fakeApi(); run(lowered(fop({ alignment: 'left' }), 'table').body, api); assert.deepEqual(api.log, [['table.SetJc', 'left']], 'left is written as left (the engine decides what to store)');
  api = fakeApi(); run(lowered(cop({ verticalAlign: 'bottom' }), 'cell').body, api); assert.deepEqual(api.log, [['cell.SetVerticalAlign', 'A0', 'bottom']]);
  api = fakeApi({ withSpacing: false }); run(lowered(fop({ alignment: 'center', cellSpacingTwips: 60, shading: '#112233' }), 'table').body, api); assert.deepEqual(api.log, [], 'NEG: a missing SetCellSpacing aborts the whole command -- the other fields are not written either');
  api = fakeApi({ withSetJc: false }); run(lowered(fop({ alignment: 'center' }), 'table').body, api); assert.deepEqual(api.log, []);
  api = fakeApi({ withSetJc: false }); run(lowered(fop({ alignment: 'center', shading: '#112233' }), 'table').body, api); assert.deepEqual(api.log, [], 'NEG: a missing SetJc aborts BEFORE the shading is written');
  api = fakeApi({ withVAlign: false }); run(lowered(cop({ verticalAlign: 'top', shading: '#112233' }), 'cell').body, api); assert.deepEqual(api.log, [], 'NEG: a missing SetVerticalAlign aborts the whole cell command');
  api = fakeApi(); run(lowered(fop({ shading: '#112233' }), 'table').body, api); assert.deepEqual(api.log, [['table.SetShd']], 'a request without the new fields calls neither');
  api = fakeApi(); run(lowered(cop({ shading: '#112233' }), 'cell').body, api); assert.deepEqual(api.log, [['cell.SetShd']]);
});

// ---- classify / L1 / L2: stored-only fields never claim a live proof ------------------------------------------------------------------------------------------------------------------

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const GREEN = { auto: false, r: 0, g: 153, b: 76 };
const BAREFMT = () => ({ borders: { top: null, bottom: null, left: null, right: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
/** one table, one row: A0 | A1; `tableFormat` = the table-level format the driver reads; `cellFmt` = the cellFormat of every cell */
function obsOf({ tableFormat = {}, cellFmt = BAREFMT() } = {}) {
  const cell = text => ({ text, paragraphs: 1, simple: true, format: {}, cellFormat: cellFmt });
  return { primary: normalizeInventory({ html: '<table><tr><td>A0</td><td>A1</td></tr></table>', document: { tables: [{ rows: [[cell('A0'), cell('A1')]], gridCalc: null, format: tableFormat }], tableStyles: [] } }) };
}
const SHADED = { shading: { val: 'clear', fill: GREEN, color: GREEN } };
const SH = '#00994C';

test('classify (table): a request of ONLY a stored-only field is APPLY even when nothing else could be read; a request with a live field that already matches AND a stored-only field is still APPLY (the live read cannot see the stored field); a live-only request keeps SATISFIED', () => {
  const plain = obsOf(); const shaded = obsOf({ tableFormat: SHADED });
  assert.equal(tf.classify(plain.primary, fop({ alignment: 'center' })).state, 'APPLY');
  assert.equal(tf.classify(plain.primary, fop({ cellSpacingTwips: 60 })).state, 'APPLY');
  assert.equal(tf.classify(shaded.primary, fop({ shading: SH })).state, 'SATISFIED', 'NEG: today\'s idempotence is untouched for a live-only request');
  assert.equal(tf.classify(shaded.primary, fop({ shading: SH, alignment: 'right' })).state, 'APPLY', 'the shading already matches, the alignment is unknowable -> write again');
  assert.equal(tf.classify(plain.primary, fop({ shading: SH, alignment: 'right' })).state, 'APPLY');
});
test('verify (table): L1 / L2 pass for a stored-only request (the saved package decides); a mixed request needs the live field to read back; a live-only request is judged exactly as before', () => {
  const plain = obsOf(); const shaded = obsOf({ tableFormat: SHADED });
  const only = fop({ alignment: 'center' });
  assert.equal(tf.verifyPrimitive(only, plain, plain).ok, true); assert.equal(tf.wholeTaskChecks(only, plain)[0].ok, true);
  const mixed = fop({ shading: SH, alignment: 'center' });
  assert.equal(tf.verifyPrimitive(mixed, plain, shaded).ok, true, 'the live field now reads back'); assert.equal(tf.verifyPrimitive(mixed, plain, plain).ok, false, 'NEG: the live field did not take');
  assert.equal(tf.verifyPrimitive(mixed, shaded, shaded).ok, true, 'a retry whose live field already matched is not a false L1 failure'); assert.equal(tf.wholeTaskChecks(mixed, plain)[0].ok, false);
  const live = fop({ shading: SH }); assert.equal(tf.verifyPrimitive(live, plain, shaded).ok, true); assert.equal(tf.verifyPrimitive(live, shaded, shaded).ok, false, 'unchanged: a live-only request that was already done before is not "applied"');
  assert.equal(tf.verifyPreservation(only, plain, plain).ok, true);
});
test('classify / verify (cell): verticalAlign is stored-only exactly like the table fields', () => {
  const plain = obsOf(); const shaded = obsOf({ cellFmt: { ...BAREFMT(), shading: { val: 'clear', fill: GREEN } } });
  assert.equal(tc.classify(plain.primary, cop({ verticalAlign: 'center' })).state, 'APPLY');
  assert.equal(tc.classify(shaded.primary, cop({ shading: SH })).state, 'SATISFIED');
  assert.equal(tc.classify(shaded.primary, cop({ shading: SH, verticalAlign: 'top' })).state, 'APPLY');
  const only = cop({ verticalAlign: 'bottom' }); assert.equal(tc.verifyPrimitive(only, plain, plain).ok, true); assert.equal(tc.wholeTaskChecks(only, plain)[0].ok, true);
  const mixed = cop({ shading: SH, verticalAlign: 'bottom' }); assert.equal(tc.verifyPrimitive(mixed, plain, shaded).ok, true); assert.equal(tc.verifyPrimitive(mixed, plain, plain).ok, false); assert.equal(tc.verifyPrimitive(mixed, shaded, shaded).ok, true);
  assert.equal(tc.verifyPreservation(only, plain, plain).ok, true);
});

// ---- the stored verify (pure) ----------------------------------------------------------------------------------------------------------------------------------------------------------

const BEFORE = stored(docOf(T0(), T1));
const jcOf = (v, spacing = '') => stored(docOf(T0(`${v ? `<w:jc w:val="${v}"/>` : ''}${spacing}`), T1));

test('table stored verify: the target table holds EXACTLY the request; `left` is satisfied by an ABSENT w:jc or `left`; every other table / cell / text is unchanged', () => {
  const o = fop({ alignment: 'center' });
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, jcOf('center')).status, 'VERIFIED');
  assert.deepEqual(TP.storedTablePropsVerify(o, BEFORE, jcOf('center')).stored, { alignment: 'center' });
  const bad = TP.storedTablePropsVerify(o, BEFORE, jcOf('right')); assert.equal(bad.status, 'MISMATCH'); assert.deepEqual([bad.mismatches[0].part, bad.mismatches[0].want, bad.mismatches[0].have], ['t0.jc', 'center', 'right']);
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, BEFORE).status, 'MISMATCH', 'NEG: nothing stored');
  const left = fop({ alignment: 'left' });
  assert.equal(TP.storedTablePropsVerify(left, jcOf('right'), jcOf('')).status, 'VERIFIED', 'left = the engine dropped the w:jc');
  assert.equal(TP.storedTablePropsVerify(left, jcOf('right'), jcOf('left')).status, 'VERIFIED');
  assert.equal(TP.storedTablePropsVerify(left, jcOf('right'), jcOf('right')).status, 'MISMATCH');
  assert.equal(TP.storedTablePropsVerify(left, jcOf('right'), jcOf('center')).status, 'MISMATCH', 'NEG: a left request must not pass for center');
  assert.deepEqual(TP.storedTablePropsVerify(left, jcOf('right'), jcOf('')).stored, { alignment: null }, 'the stored value is the raw one: no w:jc');
  // the OTHER table, a cell's vAlign and a text must not move
  const t1moved = stored(docOf(T0('<w:jc w:val="center"/>'), T1.replace('w:val="center"/><w:tblCellSpacing', 'w:val="right"/><w:tblCellSpacing')));
  const m1 = TP.storedTablePropsVerify(o, BEFORE, t1moved); assert.equal(m1.status, 'MISMATCH'); assert.deepEqual(m1.mismatches.map(m => m.part), ['t1.jc (must not change)']);
  const textMoved = stored(docOf(T0('<w:jc w:val="center"/>').replace('A3', 'AX'), T1)); assert.equal(TP.storedTablePropsVerify(o, BEFORE, textMoved).status, 'MISMATCH');
  const vMoved = stored(docOf(T0('<w:jc w:val="center"/>', '<w:vAlign w:val="bottom"/>'), T1)); assert.deepEqual(TP.storedTablePropsVerify(o, BEFORE, vMoved).mismatches.map(m => m.part), ['t0.r0c0.vAlign (must not change)']);
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, BEFORE.slice(0, 1)).status, 'MISMATCH', 'the table count moved');
});
test('table stored verify: cellSpacingTwips is the STORED per-side value (w = n, dxa), a doubled / pct / other value is a MISMATCH; an unasked alignment is not touched', () => {
  const o = fop({ cellSpacingTwips: 50 }); const sp = (w, type = 'dxa') => `<w:tblCellSpacing w:w="${w}" w:type="${type}"/>`;
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, jcOf('', sp(50))).status, 'VERIFIED'); assert.deepEqual(TP.storedTablePropsVerify(o, BEFORE, jcOf('', sp(50))).stored, { cellSpacingTwips: 50 });
  for (const bad of [sp(100), sp(50, 'pct'), sp(25), '']) assert.equal(TP.storedTablePropsVerify(o, BEFORE, jcOf('', bad)).status, 'MISMATCH', bad);
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, jcOf('center', sp(50))).status, 'MISMATCH', 'NEG: an alignment nobody asked for moved with the write');
  const both = fop({ alignment: 'right', cellSpacingTwips: 30 }); assert.equal(TP.storedTablePropsVerify(both, BEFORE, jcOf('right', sp(30))).status, 'VERIFIED');
  assert.deepEqual(TP.storedTablePropsVerify(both, BEFORE, jcOf('right', sp(30))).stored, { alignment: 'right', cellSpacingTwips: 30 });
  assert.equal(TP.storedTablePropsVerify(both, BEFORE, jcOf('right', '')).status, 'MISMATCH');
});
test('cell stored verify: the target cell holds EXACTLY the verticalAlign; every other cell / table property / text is unchanged; an ambiguous or missing target is NOT_MEASURED (named)', () => {
  const o = cop({ verticalAlign: 'bottom' }); const withV = (v, t0 = '') => stored(docOf(T0(t0, `<w:vAlign w:val="${v}"/>`), T1));
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, withV('bottom')).status, 'VERIFIED'); assert.deepEqual(TP.storedTablePropsVerify(o, BEFORE, withV('bottom')).stored, { verticalAlign: 'bottom' });
  for (const v of ['top', 'center']) assert.equal(TP.storedTablePropsVerify(o, BEFORE, withV(v)).status, 'MISMATCH', v);
  assert.equal(TP.storedTablePropsVerify(o, BEFORE, BEFORE).status, 'MISMATCH', 'NEG: nothing stored');
  assert.deepEqual(TP.storedTablePropsVerify(o, BEFORE, withV('bottom', '<w:jc w:val="right"/>')).mismatches.map(m => m.part), ['t0.jc (must not change)'], 'the table alignment is not the cell\'s');
  const neighbour = stored(docOf(T0('', '<w:vAlign w:val="bottom"/>').replace('<w:p><w:r><w:t>A1', '<w:tcPr><w:vAlign w:val="top"/></w:tcPr><w:p><w:r><w:t>A1'), T1)); assert.deepEqual(TP.storedTablePropsVerify(o, BEFORE, neighbour).mismatches.map(m => m.part), ['t0.r0c1.vAlign (must not change)']);
  const dup = stored(docOf(T0(), T0())); const miss = TP.storedTablePropsVerify(o, dup, dup); assert.deepEqual([miss.status, miss.failureReason], ['NOT_MEASURED', 'before-stored-cell-ambiguous']);
  assert.equal(TP.storedTablePropsVerify(cop({ verticalAlign: 'top' }, { tableCell: { text: 'ZZZ' } }), BEFORE, BEFORE).failureReason, 'before-stored-cell-not-found');
  assert.equal(TP.storedTablePropsVerify(fop({ alignment: 'left' }, { tableCell: { text: 'A0', tableAnchor: 'B0' } }), BEFORE, BEFORE).failureReason, 'before-stored-table-ambiguous'.replace('ambiguous', 'not-found'), 'an anchor naming another table: the cell is not in it');
  const scoped = TP.storedTablePropsVerify(fop({ alignment: 'center' }, { tableCell: { text: 'A1', tableAnchor: 'A2' } }), BEFORE, jcOf('center')); assert.equal(scoped.status, 'VERIFIED', 'tableAnchor scopes the search');
  assert.equal(TP.storedTablePropsVerify(o, null, BEFORE).status, 'NOT_MEASURED'); assert.equal(TP.storedTablePropsVerify(fop({ shading: '#112233' }), BEFORE, BEFORE).failureReason, 'no-stored-table-property-request');
});

// ---- the handler functions, the receipt and the readback --------------------------------------------------------------------------------------------------------------------------

const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = o => ({ execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }] } });

test('run / apply (format_table): the stored values are the receipt readback (stored-package); MISMATCH -> TABLE_PROPS_NOT_STORED; NOT_MEASURED -> TABLE_PROPS_VERIFY_NOT_MEASURED; unrelated steps are not touched', async () => {
  const s = fstep({ alignment: 'center', cellSpacingTwips: 50 }); const o = tf.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(docOf(T0(), T1)); const post = pkg(docOf(T0('<w:jc w:val="center"/><w:tblCellSpacing w:w="50" w:type="dxa"/>'), T1));
  const pv = await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(pv.status, 'VERIFIED'); assert.deepEqual(pv.stored, { alignment: 'center', cellSpacingTwips: 50 });
  const done = R.applyStoredReadback(D.applyTablePropsStoredVerify({ ...okReceipt, operations: [{ id: o.id, status: 'APPLIED', readback: null, readbackSource: 'none', readbackReason: 'no-readback-extractor:format_table' }] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readback, done.operations[0].readbackSource, done.operations[0].readbackReason], [{ alignment: 'center', cellSpacingTwips: 50 }, 'stored-package', undefined]);
  const bad = await D.runTablePropsStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.equal(bad.status, 'MISMATCH'); const rb = D.applyTablePropsStoredVerify({ ...okReceipt }, bad); assert.deepEqual([rb.ok, rb.code], [false, W.WRITE_ERRORS.TABLE_PROPS_NOT_STORED]); assert.match(rb.reason, /does not hold the requested table property/);
  const nm = await D.runTablePropsStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(nm.status, 'NOT_MEASURED');
  const rn = D.applyTablePropsStoredVerify({ ...okReceipt }, nm); assert.deepEqual([rn.ok, rn.code], [false, W.WRITE_ERRORS.TABLE_PROPS_VERIFY_NOT_MEASURED]);
  assert.equal((await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: null })).failureReason, 'no-before-package');
  assert.equal((await D.runTablePropsStoredVerify({ corePropertiesSource: source(zipParts({ x: 'y' })), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre })).failureReason, 'stored-tables-unreadable');
  assert.equal(await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: o.id, status: 'FAILED' }] } }, prePackageBytes: pre }), null);
  assert.equal(await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v, r: { ...okReceipt, persistence: { state: 'NOT_CONFIRMED' } }, final: finalOf(o), prePackageBytes: pre }), null);
  const s2 = fstep({ shading: '#112233' }); const o2 = tf.plan(s2, 0).operation;
  assert.equal(await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [s2] } }, r: okReceipt, final: finalOf(o2), prePackageBytes: pre }), null, 'a table step without the new fields keeps today\'s behaviour');
  assert.equal(D.applyTablePropsStoredVerify(okReceipt, null), okReceipt);
});
test('run / apply (format_table_cell): the stored verticalAlign is the readback; a MISMATCH flips ok; two such steps in one task are NOT_MEASURED (named), never a guess', async () => {
  const s = cstep({ verticalAlign: 'bottom' }); const o = tc.plan(s, 0).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(docOf(T0(), T1)); const post = pkg(docOf(T0('', '<w:vAlign w:val="bottom"/>'), T1));
  const pv = await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.deepEqual([pv.status, pv.stored], ['VERIFIED', { verticalAlign: 'bottom' }]);
  const bad = await D.runTablePropsStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(bad.status, 'MISMATCH');
  const s1 = { ...s, id: 'one' }; const s2 = cstep({ verticalAlign: 'top' }, { tableCell: { text: 'A3' } }); s2.id = 'two';
  const final2 = { execution: { appliedOperations: [{ operationId: 'one', status: 'APPLIED' }, { operationId: 'two', status: 'APPLIED' }] } };
  const two = await D.runTablePropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [s1, s2] } }, r: okReceipt, final: final2, prePackageBytes: pre });
  assert.equal(two.status, 'NOT_MEASURED'); assert.match(two.failureReason, /several-table-property-steps/);
});

test('WRITE_ERRORS carries both codes; the stored-readback key is registered; the handler judges the table properties BEFORE the stored readback overlay (structural)', () => {
  assert.equal(W.WRITE_ERRORS.TABLE_PROPS_NOT_STORED, 'TABLE_PROPS_NOT_STORED'); assert.equal(W.WRITE_ERRORS.TABLE_PROPS_VERIFY_NOT_MEASURED, 'TABLE_PROPS_VERIFY_NOT_MEASURED');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-write-execution.cjs'), 'utf8'); const at = t => { const i = src.indexOf(t); assert.notEqual(i, -1, t); return i; };
  assert.ok(at('r = applyTablePropsStoredVerify(') < at('r = applyStoredReadback(r);'));
  assert.match(fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-readback.cjs'), 'utf8'), /'tablePropsStored'/);
});
