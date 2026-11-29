'use strict';

/**
 * GH #371 follow-up (tracker comment #ref, zero after the DEPLOY): maintainer's qlty finding --
 * `driverIndexOf(html, gaps, leads)` (table-grid-read.cjs) never reads its own `gaps` parameter.
 * The concern: a horizontal grid-gap placeholder in a row could shift that row's driver-cell
 * indices, mis-assigning a REAL cell's gridSpan/rowSpan to the WRONG driver cell.
 *
 * Measured by reading table-column.cjs's `gridOf` (the function this one is a deliberate,
 * narrower cousin of, per its own header comment): `gaps[r]` is a per-row SCALAR -- the width of
 * a TRAILING placeholder run at the row's END (columnRead's own `a`/`z` edge-stripping: a
 * placeholder can only ever be leading or trailing, never mid-row -- a mid-row one is refused as
 * `gap-shape` before either function ever runs). `gridOf` only ever reads `gaps` AFTER its whole
 * per-row column-position walk, to compute `rowWidths[i] + gaps[i]` for the uniform-width gate --
 * the exact gate `driverIndexOf`'s own header comment says it deliberately drops. `leads[r]`
 * (a LEADING gap) is the one that shifts a row's real-cell positions, and `driverIndexOf` already
 * reads that one (`pos = leads[r] || 0`), identically to `gridOf`.
 *
 * So a trailing gap cannot drift anything: by the time `gaps[r]` would matter, every real cell in
 * that row has already been walked and indexed. This is NOT asserted from that reading alone --
 * the two tests below run the real per-cell merge geometry (`read_tables`) on the two combined
 * shapes table-column.cjs's own GH #291 tests already measure LIVE (V13: a vertical merge next to
 * a trailing grid gap; V13l: a leading gap next to a vertical merge), reused here verbatim for the
 * fixture shape, and check every real cell's merge geometry lands on its own, correct driver cell
 * -- offline, through the SAME fake driver gh371's own release test already uses.
 *
 * RESULT: no drift, on either combined shape. Resolution (not this file): `gaps` removed from
 * `driverIndexOf`'s signature in the same patch as this test (dead parameter, qlty no-unused-vars)
 * -- this file is the evidence kept, per a maintainer's own instruction.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createReadTool } = require('../../src/server/read-tools.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const cell = (text, span = 1) => ({ span, paras: [{ text, props: { ...PLAIN } }] });
const cont = () => ({ vContinue: true, span: 1, paras: [{ text: '', props: { ...PLAIN } }] });
const gap = (span = 1) => ({ gap: true, span, paras: [] });
const FILE = '1303626';
const cfg = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };

function readTablesOf(tabs) {
  const store = createStore([{ text: 'Body', props: { ...PLAIN } }], { doc: { tables: tabs } });
  const tool = createReadTool('docx', { configSource: cfg, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(store, {}) });
  return tool.handler({ fileId: FILE, operation: 'read_tables' });
}

/** Look up a driver-physical cell by its text, across all rows, for the merge-field assertion. */
function mergeOf(rows, text) {
  for (const row of rows) for (const c of row) if ((c.text || '') === text) return c.merge;
  return undefined;
}

test('GH #371 (gap no-drift, table-column V13 shape): a vertical merge owner + its continuation, next to a TRAILING grid gap in the merge-free row -- every real cell\'s merge geometry lands on its OWN driver cell, none shifted', async () => {
  // table-column.cjs's own "V1" fixture (docx-w4c-column.test.cjs:535), verbatim shape: row0/row1 column 0
  // merged (rowspan 2), row2 three real cells + a one-column trailing gap.
  const tabs = [{
    rows: [
      [{ ...cell('G1 m'), rowspan: 2 }, cell('G1 r0c1'), cell('G1 r0c2'), cell('G1 r0c3')],
      [cont(), cell('G1 r1c1'), cell('G1 r1c2'), cell('G1 r1c3')],
      [cell('G1 r2c0'), cell('G1 r2c1'), cell('G1 r2c2'), gap()],
    ],
  }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  const rows = r.result.tables[0].rows;
  assert.equal(rows.length, 3);
  assert.deepEqual(rows.map(row => row.length), [4, 4, 3], 'the gap is NOT a driver cell -- row 2 has 3 physical cells, not 4');
  assert.deepEqual(mergeOf(rows, 'G1 m'), { gridSpan: 1, rowSpan: 2 }, 'the merge owner');
  assert.deepEqual(mergeOf(rows, 'G1 r0c1'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G1 r0c2'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G1 r0c3'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(rows[1][0].merge, { continuation: true }, 'the covered continuation cell, driver-only');
  assert.deepEqual(mergeOf(rows, 'G1 r1c1'), { gridSpan: 1, rowSpan: 1 }, 'immediately AFTER the continuation -- the cell most at risk of a driver-index shift');
  assert.deepEqual(mergeOf(rows, 'G1 r1c2'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G1 r1c3'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G1 r2c0'), { gridSpan: 1, rowSpan: 1 }, 'the gap row\'s own real cells -- the gap is trailing, after all of them');
  assert.deepEqual(mergeOf(rows, 'G1 r2c1'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G1 r2c2'), { gridSpan: 1, rowSpan: 1 });
});

test('GH #371 (gap no-drift, table-column V13l shape): a vertical merge in column 1, next to a LEADING grid gap in the merge-free row -- every real cell\'s merge geometry lands on its OWN driver cell, none shifted', async () => {
  // table-column.cjs's own "L1" fixture (docx-w4c-column.test.cjs:555), verbatim shape: row0/row1 column 1
  // merged (rowspan 2), row2's own column-0 cell missing (a LEADING one-column gap).
  const tabs = [{
    rows: [
      [cell('G2 r0c0'), { ...cell('G2 m'), rowspan: 2 }, cell('G2 r0c2'), cell('G2 r0c3')],
      [cell('G2 r1c0'), cont(), cell('G2 r1c2'), cell('G2 r1c3')],
      [gap(), cell('G2 r2c1'), cell('G2 r2c2'), cell('G2 r2c3')],
    ],
  }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  const rows = r.result.tables[0].rows;
  assert.deepEqual(rows.map(row => row.length), [4, 4, 3], 'the leading gap is NOT a driver cell either -- row 2 has 3 physical cells');
  assert.deepEqual(mergeOf(rows, 'G2 r0c0'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G2 m'), { gridSpan: 1, rowSpan: 2 }, 'the merge owner, in column 1 this time');
  assert.deepEqual(mergeOf(rows, 'G2 r0c2'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G2 r0c3'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G2 r1c0'), { gridSpan: 1, rowSpan: 1 }, 'BEFORE the continuation');
  assert.deepEqual(rows[1][1].merge, { continuation: true }, 'the covered continuation cell');
  assert.deepEqual(mergeOf(rows, 'G2 r1c2'), { gridSpan: 1, rowSpan: 1 }, 'AFTER the continuation -- most at risk of a shift');
  assert.deepEqual(mergeOf(rows, 'G2 r1c3'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G2 r2c1'), { gridSpan: 1, rowSpan: 1 }, 'the leading-gap row\'s own real cells, shifted right by the gap -- still their own geometry');
  assert.deepEqual(mergeOf(rows, 'G2 r2c2'), { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(mergeOf(rows, 'G2 r2c3'), { gridSpan: 1, rowSpan: 1 });
});
