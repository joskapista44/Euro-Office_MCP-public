'use strict';

/**
 * GH #504, FINAL ROUND, CORE-FREE: split_table_cell's new-split column ceiling above the plain
 * [1..7] set, from the target TABLE's stored layout (not a per-cell width -- that model was
 * measured wrong and retired, see table-merge-split.cjs's own splitColsCapGuard doc comment).
 *
 * Four layers, each testing exactly what it can prove without the others:
 *  (1) storedTableProps' `layout` extraction (table-props-stored-xml.cjs) -- the raw `w:tblLayout`
 *      `w:type` string, or null when absent.
 *  (2) table-merge-split.cjs's pure splitColsCapGuard(cols, fixedLayout) -- the two-branch logic
 *      and the single named refusal.
 *  (3) table-merge-split.cjs's plan() wiring: step.storedSplitColsFixedLayout ->
 *      op.storedSplitColsFixedLayout (internal-only).
 *  (4) docx-write-tools.cjs's resolveStoredSplitColsSteps(task, packageBytes) -- the stored-
 *      package read that sets the flag on a matching step, untouched on any doubt; and the
 *      published schema's widened maximum.
 * Composition (plan() carries what resolveStoredSplitColsSteps sets, classify() calls
 * splitColsCapGuard with it) is by construction, not re-measured here: classify()'s own
 * newColsGuard line IS `splitColsCapGuard(op.splitCols, op.storedSplitColsFixedLayout)` (see
 * table-merge-split.cjs).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const X = require('../../src/adapters/docx/table-props-stored-xml.cjs');
const ms = require('../../src/adapters/docx/families/table-merge-split.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

// ---- (1) storedTableProps `layout` extraction ---------------------------------------------------

const tcell = text => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const trow = cells => `<w:tr>${cells.join('')}</w:tr>`;
const tbl = (rows, tblPrExtra = '') => `<w:tbl><w:tblPr>${tblPrExtra}</w:tblPr><w:tblGrid/>${rows.join('')}</w:tbl>`;
const docOf = (...tables) => `<w:document><w:body>${tables.join('')}</w:body></w:document>`;
const ANCHOR = 'ANCHOR';
const T0 = tblPrExtra => tbl([trow([tcell(ANCHOR), tcell('A0')])], tblPrExtra);

test('storedTableProps: layout is the raw stored w:tblLayout w:type, null when absent', () => {
  const tables = X.storedTableProps(docOf(T0('<w:tblLayout w:type="fixed"/>'), T0(''), T0('<w:tblLayout w:type="autofit"/>'))).tables;
  assert.equal(tables[0].layout, 'fixed');
  assert.equal(tables[1].layout, null, 'no w:tblLayout element at all');
  assert.equal(tables[2].layout, 'autofit');
});

// ---- (2) splitColsCapGuard -----------------------------------------------------------------------

test('splitColsCapGuard: [1..7] always APPLYs, regardless of layout -- the unconditional set is unchanged', () => {
  for (const fixedLayout of [true, false, null, undefined]) {
    assert.deepEqual(ms.splitColsCapGuard(1, fixedLayout), { ok: true }, `cols=1, fixedLayout=${fixedLayout}`);
    assert.deepEqual(ms.splitColsCapGuard(7, fixedLayout), { ok: true }, `cols=7, fixedLayout=${fixedLayout}`);
  }
});
test('splitColsCapGuard: above 7, APPLY only when the stored layout is exactly true (fixed); every other value refuses, named', () => {
  assert.deepEqual(ms.splitColsCapGuard(8, true), { ok: true });
  assert.deepEqual(ms.splitColsCapGuard(10, true), { ok: true });
  for (const fixedLayout of [false, null, undefined, 'fixed', 1]) {
    assert.deepEqual(ms.splitColsCapGuard(8, fixedLayout), { ok: false, reason: 'FAIL_CLOSED_UNSUPPORTED_SHAPE:split-cols-above-7-needs-fixed-layout' }, `fixedLayout=${fixedLayout}`);
  }
});

// ---- (3) plan() wiring: step.storedSplitColsFixedLayout -> op.storedSplitColsFixedLayout ---------

const splitStep = (extra = {}) => ({ intent: 'split_table_cell', selector: { tableCell: { text: 'A0' } }, splitRows: 1, splitCols: 8, terminalTableAnchor: ANCHOR, ...extra });

test('plan(): a boolean / null storedSplitColsFixedLayout on the step is carried onto the operation', () => {
  assert.equal(ms.plan(splitStep({ storedSplitColsFixedLayout: true }), 0).operation.storedSplitColsFixedLayout, true);
  assert.equal(ms.plan(splitStep({ storedSplitColsFixedLayout: false }), 0).operation.storedSplitColsFixedLayout, false);
  assert.equal(ms.plan(splitStep({ storedSplitColsFixedLayout: null }), 0).operation.storedSplitColsFixedLayout, null);
  assert.equal('storedSplitColsFixedLayout' in ms.plan(splitStep(), 0).operation, false, 'NEG: an unmarked step carries nothing');
});
test('plan(): storedSplitColsFixedLayout is internal -- a caller-shaped abuse of the field is refused by plan() itself', () => {
  assert.equal(ms.plan(splitStep({ storedSplitColsFixedLayout: 'fixed' }), 0).ok, false, 'a string is not a boolean');
  assert.equal(ms.plan(splitStep({ storedSplitColsFixedLayout: 1 }), 0).ok, false, 'a number is not a boolean');
  assert.equal(ms.plan(splitStep({ storedSplitColsFixedLayout: 0 }), 0).ok, false);
});
test('plan(): a caller request carrying storedSplitColsFixedLayout is refused before any dispatch (the published schema never admits it)', () => {
  const v = D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ intent: 'split_table_cell', selector: { tableCell: { text: 'A0', tableAnchor: ANCHOR } }, splitRows: 1, splitCols: 7, storedSplitColsFixedLayout: true }] } });
  assert.equal(v.ok, false, JSON.stringify(v).slice(0, 200));
});

// ---- schema: the published maximum is widened to 10 (split 10 ok / 11 schema-REFUSED) ------------

test('published schema: splitCols 10 validates, 11 is schema-REFUSED (never reaches classify)', () => {
  const req = cols => ({ fileId: '1', task: { id: 't', steps: [{ intent: 'split_table_cell', selector: { tableCell: { text: 'A0', tableAnchor: ANCHOR } }, splitRows: 1, splitCols: cols }] } });
  assert.equal(D.validateDocxWriteRequest(req(10)).ok, true, JSON.stringify(D.validateDocxWriteRequest(req(10))).slice(0, 200));
  assert.equal(D.validateDocxWriteRequest(req(11)).ok, false);
});

// ---- (4) resolveStoredSplitColsSteps: the stored-package read ------------------------------------

const pkg = xml => zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': xml });
const sp = (extra = {}) => ({ intent: 'split_table_cell', selector: { tableCell: { text: 'A0', tableAnchor: ANCHOR } }, splitRows: 1, splitCols: 8, ...extra });
const task = (...steps) => ({ id: 't', steps });
const resolveLayout = (t, bytes) => D.resolveStoredSplitColsSteps(t, bytes);

test('resolveStoredSplitColsSteps: stored tblLayout=fixed -> true; any other stored layout or none at all -> false', () => {
  assert.equal(resolveLayout(task(sp()), pkg(docOf(T0('<w:tblLayout w:type="fixed"/>')))).steps[0].storedSplitColsFixedLayout, true);
  assert.equal(resolveLayout(task(sp()), pkg(docOf(T0('<w:tblLayout w:type="autofit"/>')))).steps[0].storedSplitColsFixedLayout, false);
  assert.equal(resolveLayout(task(sp()), pkg(docOf(T0('')))).steps[0].storedSplitColsFixedLayout, false, 'no w:tblLayout element at all');
});
test('resolveStoredSplitColsSteps NEG: any doubt leaves the SAME task object untouched', () => {
  const same = (t, bytes, why) => assert.equal(resolveLayout(t, bytes), t, why);
  same(task(sp()), null, 'no before-package');
  same(task(sp()), Buffer.from('not a zip'), 'unreadable package');
  same(task(sp()), pkg('<w:document><w:body/></w:document>'), 'no tables at all');
  same(task(sp()), pkg(docOf(T0('<w:tblLayout w:type="fixed"/>'), T0('<w:tblLayout w:type="fixed"/>'))), 'the anchor text is in TWO tables: ambiguous, never a guess');
  same(task(sp({ storedSplitColsFixedLayout: false })), pkg(docOf(T0('<w:tblLayout w:type="fixed"/>'))), 'already resolved: not re-resolved');
  same(task({ intent: 'merge_table_cells', selector: { tableCell: { text: 'A0' } }, endSelector: { tableCell: { text: 'A1' } }, terminalMergedText: 'A0 A1', terminalMergedSpan: { rows: 1, cols: 2 } }), pkg(docOf(T0('<w:tblLayout w:type="fixed"/>'))), 'another intent (merge, not split)');
});
test('resolveStoredSplitColsSteps: only the matching step is marked in a multi-step task', () => {
  const t = task(sp(), sp({ storedSplitColsFixedLayout: false }));
  const out = resolveLayout(t, pkg(docOf(T0('<w:tblLayout w:type="fixed"/>'))));
  assert.deepEqual(out.steps.map(s => s.storedSplitColsFixedLayout), [true, false]);
});

// ---- (5) checkStoredSplitColsCeiling: the SAME refusal, moved PRE_DISPATCH (no session, no re-save) ----
// A LIVE finding (release-acceptance round against the deployed engine): the above-7 refusal from
// classify() re-saves the file when its session closes (not byte-identical), even though nothing
// was written. This check answers the SAME question from the BEFORE package, before any session
// opens -- narrow by construction (see the function's own doc comment): it never refuses a case
// it cannot be certain of.

const ceiling = (t, bytes) => D.checkStoredSplitColsCeiling(t, bytes);
// two empty cells following A0: satisfies a splitRows=1,splitCols<=3 retry; the 8-column tests
// below use a row with SEVEN empty cells after A0 (idx 2..8) so "already satisfied" is exact.
const T0_ROW = (...afterA0) => tbl([trow([tcell(ANCHOR), tcell('A0'), ...afterA0.map(tcell)])]);
const SEVEN_EMPTY = ['', '', '', '', '', '', ''];

test('checkStoredSplitColsCeiling: a genuine new 8-column split on a non-fixed table refuses PRE_DISPATCH, named', () => {
  for (const tblPrExtra of ['', '<w:tblLayout w:type="autofit"/>']) {
    const bytes = pkg(docOf(tbl([trow([tcell(ANCHOR), tcell('A0')])], tblPrExtra)));
    const r = ceiling(task(sp()), bytes);
    assert.equal(r && r.stepIndex, 0, `tblPrExtra=${JSON.stringify(tblPrExtra)}`);
    assert.match(r && r.reason, /split-cols-above-7-needs-fixed-layout/);
  }
});
test('checkStoredSplitColsCeiling: fixed layout defers (null) -- classify() may still APPLY above 7', () => {
  const bytes = pkg(docOf(T0('<w:tblLayout w:type="fixed"/>')));
  assert.equal(ceiling(task(sp()), bytes), null);
});
test('checkStoredSplitColsCeiling: a request already within SPLIT_COLS_MEASURED [1..7] defers unconditionally', () => {
  const bytes = pkg(docOf(T0('')));
  assert.equal(ceiling(task(sp({ splitCols: 7 })), bytes), null);
  assert.equal(ceiling(task(sp({ splitCols: 1 })), bytes), null);
});
test('checkStoredSplitColsCeiling NEG: an idempotent retry (the stored grid already holds every requested empty cell) defers -- never refused away', () => {
  const bytes = pkg(docOf(T0_ROW(...SEVEN_EMPTY)));
  assert.equal(ceiling(task(sp()), bytes), null, 'A0 already followed by 7 empty cells: the SAME shape splitClaim() would call SATISFIED live');
});
// w:gridSpan / w:vMerge is scoped to the TARGET table's own <w:tbl> slice, never the whole
// document -- a merge in an UNRELATED table does not move the target table's logical columns,
// and release-acceptance harnesses commonly leave one behind on an earlier round's table (its
// own reflow after a prior split): a document-wide gate would blind every later round in the
// SAME document, never refusing anything.
const tcellGridSpan = (text, span) => `<w:tc><w:tcPr><w:gridSpan w:val="${span}"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const tcellVMerge = text => `<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

test('checkStoredSplitColsCeiling NEG: w:gridSpan / w:vMerge INSIDE the target table defers', () => {
  const targetWithGridSpan = tbl([trow([tcell(ANCHOR), tcell('A0'), tcellGridSpan('X', 2)])]);
  const targetWithVMerge = tbl([trow([tcell(ANCHOR), tcell('A0'), tcellVMerge('')])]);
  assert.equal(ceiling(task(sp()), pkg(docOf(targetWithGridSpan))), null, 'gridSpan in the target table');
  assert.equal(ceiling(task(sp()), pkg(docOf(targetWithVMerge))), null, 'vMerge in the target table');
});
test('checkStoredSplitColsCeiling: w:gridSpan / w:vMerge in an UNRELATED table does NOT block -- the target table is still refused PRE_DISPATCH', () => {
  const otherWithGridSpan = tbl([trow([tcellGridSpan('X', 2)])]);
  const otherWithVMerge = tbl([trow([tcellVMerge('')])]);
  for (const other of [otherWithGridSpan, otherWithVMerge]) {
    const bytes = pkg(docOf(other, T0('')));
    const r = ceiling(task(sp()), bytes);
    assert.equal(r && r.stepIndex, 0, 'the target table (second in the document) is clean, so the refusal fires');
    assert.match(r && r.reason, /split-cols-above-7-needs-fixed-layout/);
  }
});
test('checkStoredSplitColsCeiling NEG: any doubt defers -- no package, unreadable package, no tables, ambiguous table, ambiguous/not-found target cell', () => {
  const same = (t, bytes, why) => assert.equal(ceiling(t, bytes), null, why);
  same(task(sp()), null, 'no before-package');
  same(task(sp()), Buffer.from('not a zip'), 'unreadable package');
  same(task(sp()), pkg('<w:document><w:body/></w:document>'), 'no tables at all');
  same(task(sp()), pkg(docOf(T0(''), T0(''))), 'the anchor text is in TWO tables: ambiguous');
  same(task(sp({ selector: { tableCell: { text: 'does-not-exist', tableAnchor: ANCHOR } } })), pkg(docOf(T0(''))), 'target cell text not found in the table');
  same(task({ intent: 'merge_table_cells', selector: { tableCell: { text: 'A0' } }, endSelector: { tableCell: { text: 'A1' } }, terminalMergedText: 'A0 A1', terminalMergedSpan: { rows: 1, cols: 2 } }), pkg(docOf(T0(''))), 'another intent (merge, not split)');
});
test('checkStoredSplitColsCeiling: only the matching, refusable step is reported in a multi-step task', () => {
  const t = task(sp({ splitCols: 2 }), sp());
  const bytes = pkg(docOf(T0('')));
  const r = ceiling(t, bytes);
  assert.equal(r && r.stepIndex, 1, 'the first step (splitCols=2, within SPLIT_COLS_MEASURED) is unconditionally skipped, the second refuses');
});
