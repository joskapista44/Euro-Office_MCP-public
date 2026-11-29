'use strict';

/**
 * GH #371 (DOCX P1 READ): the per-cell `merge` field (`table-grid-read.cjs`) on the product
 * `read_tables` surface -- an ADDITIVE field next to the existing `text`/`format`/`paraFormats`
 * (UNCHANGED). The card's own static finding (tracker comment #ref): `cellOfDriver` carried no
 * rowSpan/gridSpan at all before this unit. Offline only: `test/fakes/fake-docx-driver.cjs`
 * already builds BOTH the HTML projection and the driver's table read from ONE fixture shape
 * (`{ span, rowspan?, vContinue?, paras }` per cell, the SAME shape gh250/gh254's own tests use),
 * so a fixture here cannot accidentally desync the two reads the way a hand-built one could.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createReadTool } = require('../../src/server/read-tools.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const cell = (...texts) => ({ span: 1, paras: texts.map(text => ({ text, props: { ...PLAIN } })) });
const FILE = '1303626';
const cfg = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };

function readTablesOf(tabs) {
  const store = createStore([{ text: 'Body', props: { ...PLAIN } }], { doc: { tables: tabs } });
  const tool = createReadTool('docx', { configSource: cfg, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(store, {}) });
  return tool.handler({ fileId: FILE, operation: 'read_tables' });
}

test('(a) a horizontal 1x2 merge: the owner reads gridSpan=2/rowSpan=1; the other cell reads gridSpan=1/rowSpan=1 (no continuation cell: a PURE colspan does not add one)', async () => {
  const tabs = [{ rows: [[cell('T371 h0'), { span: 2, paras: [{ text: 'T371 hOwner', props: { ...PLAIN } }] }]] }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  const rows = r.result.tables[0].rows;
  assert.equal(rows[0].length, 2, 'no extra driver cell for a pure horizontal merge');
  assert.deepEqual(rows[0][0].merge, { gridSpan: 1, rowSpan: 1 });
  assert.deepEqual(rows[0][1].merge, { gridSpan: 2, rowSpan: 1 });
});

test('(b) a vertical 2x1 merge: the owner reads rowSpan=2/gridSpan=1; the covered driver-only cell in the next row reads { continuation: true }, never a guessed 1x1', async () => {
  const tabs = [{
    rows: [
      [cell('T371 r0c0'), cell('T371 r0c1')],
      [{ span: 1, rowspan: 2, paras: [{ text: 'T371 TOP', props: { ...PLAIN } }] }, cell('T371 r1c1')],
      [{ span: 1, vContinue: true, paras: [{ text: '', props: { ...PLAIN } }] }, cell('T371 r2c1')],
    ],
  }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  const rows = r.result.tables[0].rows;
  assert.deepEqual(rows[1][0].merge, { gridSpan: 1, rowSpan: 2 }, 'the owner');
  assert.deepEqual(rows[1][1].merge, { gridSpan: 1, rowSpan: 1 }, 'an ordinary neighbour, unaffected');
  assert.deepEqual(rows[2][0].merge, { continuation: true }, 'the covered cell, driver-only -- NOT gridSpan:1/rowSpan:1');
  assert.deepEqual(rows[2][1].merge, { gridSpan: 1, rowSpan: 1 }, 'the row\'s other, ordinary cell');
});

test('(c) a BY-DESIGN ragged grid (gh250 "MERGED ROW (horizontal)": a row insert takes the target\'s PHYSICAL cell count, not its logical width) still reconciles -- merge is NOT null', async () => {
  const tabs = [{ rows: [
    [{ span: 2, paras: [{ text: 'T371 ragged owner', props: { ...PLAIN } }] }], // one row, width 2 (one cell, colspan 2)
    [cell('T371 ragged solo')], // the next row: ONE plain cell, width 1 -- a ragged grid gridOf() would have refused
  ] }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  const rows = r.result.tables[0].rows;
  assert.deepEqual(rows[0][0].merge, { gridSpan: 2, rowSpan: 1 });
  assert.deepEqual(rows[1][0].merge, { gridSpan: 1, rowSpan: 1 }, 'the ragged row\'s own cell still gets its geometry, not null');
});

test('(d) a document-wide unreconcilable grid (driver tables vs html tables count mismatch, the EXISTING `tableReadMissesOne` fault -- docx-w4a-table.test.cjs\'s own "table-read-shape-mismatch" fixture): every cell\'s merge reads null, never guessed, in the SURVIVING table too', async () => {
  const tabs = [{ rows: [[cell('T371 d0 r0c0'), cell('T371 d0 r0c1')]] }, { rows: [[cell('T371 d1 r0c0'), cell('T371 d1 r0c1')]] }];
  const store = createStore([{ text: 'Body', props: { ...PLAIN } }], { doc: { tables: tabs } });
  const tool = createReadTool('docx', { configSource: cfg, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(store, { tableReadMissesOne: true }) });
  const r = await tool.handler({ fileId: FILE, operation: 'read_tables' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.result.tables.length, 1, 'the driver really is one table short of the html (the fault this reuses)');
  for (const row of r.result.tables[0].rows) for (const c of row) assert.equal(c.merge, null);
});

test('(e) RED-WOULD-BE / GREEN: a NESTED table\'s own cells carry NO merge key at all (not measured) -- this is the exact shape the Array.map(cellOf) index-as-merge bug (GH #371 review #ref) would have broken', async () => {
  const tabs = [{ rows: [[{ span: 1, paras: [{ text: 'T371 holder', props: { ...PLAIN } }], nested: [{ rows: [[cell('T371 N0'), cell('T371 N1'), cell('T371 N2')]] }] }]] }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  const holder = r.result.tables[0].rows[0][0];
  assert.equal(Array.isArray(holder.nestedTables), true);
  const nestedRow = holder.nestedTables[0].rows[0];
  assert.equal(nestedRow.length, 3);
  for (const nc of nestedRow) {
    // BEFORE the fix: `r.map(cellOf)` passed map's own (element, INDEX, array) straight into
    // cellOf(c, merge) -- nc.merge would be 0 | 1 | 2 here instead of being absent entirely.
    assert.equal(Object.prototype.hasOwnProperty.call(nc, 'merge'), false, `nested cell must carry NO merge key (got ${JSON.stringify(nc.merge)})`);
  }
});

test('NEG: a table with no merge anywhere -- every cell reads gridSpan=1/rowSpan=1, nothing guessed as a merge', async () => {
  const tabs = [{ rows: [[cell('T371 plain r0c0'), cell('T371 plain r0c1')], [cell('T371 plain r1c0'), cell('T371 plain r1c1')]] }];
  const r = await readTablesOf(tabs);
  assert.equal(r.ok, true, JSON.stringify(r));
  for (const row of r.result.tables[0].rows) for (const c of row) assert.deepEqual(c.merge, { gridSpan: 1, rowSpan: 1 });
});
