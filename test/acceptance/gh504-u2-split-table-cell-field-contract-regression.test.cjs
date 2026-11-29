'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

/**
 * GH #504 REGRESSION: the BEFORE-package census this write tool runs
 * (countDocxPrewriteCensusWithPackage -> resolveStoredSplitColsSteps) writes the INTERNAL
 * `storedSplitColsFixedLayout` field onto a matching `split_table_cell` step -- but
 * `src/adapters/docx/adapter.cjs`'s `planOperations()` runs `field-contract.cjs`'s `checkStep()`
 * on EVERY step BEFORE calling the family's own `plan()`, and that contract's `split_table_cell`
 * entry did not know the field: `field-unsupported`, `plan-failed`, for EVERY split_table_cell
 * task whose BEFORE package resolves the target table -- including the plain [1..7] range the
 * feature never touched. The static unit tests (table-merge-split.cjs's own `plan()`, called
 * directly) never exercise `planOperations()`'s field-contract gate, so they could not catch this
 * -- this file runs the FULL `createDocxWriteExecution`/`createDocxWriteTool` path (field-contract
 * included), the same discipline test/acceptance/gh263-...-release.test.cjs already uses for its
 * own corePropertiesSource.readPackage fixture.
 */

const FILE = '1303504';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const cell = text => ({ span: 1, paras: [{ text, props: { ...PLAIN } }] });
const grid = tag => ({ rows: [[cell(`${tag} r0c0`), cell(`${tag} r0c1`)], [cell(`${tag} r1c0`), cell(`${tag} r1c1`)]] });
const doc = () => [{ text: 'GH504B heading', level: 1, props: PLAIN }];
const req = (cols, tag) => ({ fileId: FILE, task: { steps: [{ intent: 'split_table_cell', selector: { tableCell: { text: `${tag} r1c1`, tableAnchor: `${tag} r0c0` } }, splitRows: 1, splitCols: cols }] } });
const cfg = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };

// a 2x2 table matching the live fixture's never-merged shape; `fixedLayout` controls whether the
// TABLE's own stored layout is `w:tblLayout w:type="fixed"` (-> above 7 is reachable) or absent
// (-> the plain [1..7] fallback governs, the SAME range the regression broke for every caller).
const docXml = (tag, fixedLayout) => `<w:document><w:body><w:tbl><w:tblPr>${fixedLayout ? '<w:tblLayout w:type="fixed"/>' : ''}</w:tblPr><w:tblGrid/>` +
  `<w:tr><w:tc><w:p><w:r><w:t>${tag} r0c0</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${tag} r0c1</w:t></w:r></w:p></w:tc></w:tr>` +
  `<w:tr><w:tc><w:p><w:r><w:t>${tag} r1c0</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${tag} r1c1</w:t></w:r></w:p></w:tc></w:tr>` +
  `</w:tbl></w:body></w:document>`;

function product(tag, fixedLayout) {
  const store = createStore(doc(), { doc: { tables: [grid(tag)] } });
  const createDriver = () => createFakeDocxDriver(store, { saveObserver: true });
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const corePropertiesSource = { readPackage: async () => ({ ok: true, bytes: zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': docXml(tag, fixedLayout) }) }) };
  const tool = D.createDocxWriteTool({ configSource: cfg, gate: createSessionGate(), runtime, createDriver, corePropertiesSource });
  return { store, tool };
}

test('REGRESSION: a PLAIN split_table_cell (cols within the existing [1..7] range, NO stored fixed layout) still APPLIES when the BEFORE-package census resolves the target -- not plan-failed', async () => {
  const { tool, store } = product('G504R', false);
  const r = await tool.handler(req(3, 'G504R'));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.operations[0].status, 'APPLIED', JSON.stringify(r));
  assert.equal(store.saves, 1);
});

test('a FIXED-LAYOUT table: split 8 (above the plain [1..7] set) APPLIES through the full product path', async () => {
  const { tool, store } = product('G504W', true);
  const r = await tool.handler(req(8, 'G504W'));
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.operations[0].status, 'APPLIED', JSON.stringify(r));
  assert.equal(store.saves, 1);
});

test('split 11, past the published schema maximum of 10, is refused pre-dispatch regardless of the stored package -- 0 writes', async () => {
  const { tool, store } = product('G504P', true);
  const r = await tool.handler(req(11, 'G504P'));
  assert.equal(r.ok, false);
  assert.equal(r.dispatched, false);
  assert.equal(store.saves, 0);
});
