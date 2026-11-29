'use strict';

/**
 * GH #479 U10.3 (parent #467, track mode OFF only): the seven attribute-only object intents
 * (set_image_size, set_image_wrap, resize_shape, set_shape_fill, set_shape_line, resize_chart,
 * format_table) no longer sit under the document-wide `document-has-pending-revisions` blanket
 * refusal. They are listed beside the U10.2 intents in doc-level-revision-exemption.cjs, and
 * their family's own verifyPreservation folds in the pending-revision re-proof (see
 * docx-gh479-u10.3-object-pending-revision-preservation.test.cjs). `document-track-changes-on-unsupported`
 * is untouched, and every intent outside the list stays under the blanket refusal.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, PENDING_REVISIONS_EXEMPT_DOC_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

const MM = 36000;
const ANCHOR = 'GH479U10.3 anchor';
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 4, allChanges: rows(4) };
const TRACK_ON_TC = { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] };

const shapeRow = (over = {}) => ({ index: 0, text: 'txt', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous: ANCHOR, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, ...over });
const chartRow = (over = {}) => ({ index: 0, type: 'bar', cx: 90 * MM, cy: 60 * MM, paragraph: '', previous: ANCHOR, seriesJson: JSON.stringify([{ name: 'S', values: [1, 2] }]), categoriesJson: JSON.stringify(['A', 'B']), title: null, legend: null, ...over });
const primaryWith = tc => normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [shapeRow()], charts: [chartRow()], trackChanges: tc, protection: { present: false, edit: null, enforcement: null, rawEdit: null } } });

const STEPS = {
  resize_shape: { intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 40, heightMm: 20 },
  set_shape_fill: { intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: '00FF00' },
  set_shape_line: { intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: 'ABCDEF' },
  resize_chart: { intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 80, heightMm: 50 },
};
const opOf = intent => { const p = planOperations({ steps: [STEPS[intent]] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('the object exemption list is exactly the seven attribute-only intents, disjoint from the U10.2 list', () => {
  assert.deepEqual([...PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS].sort(), ['format_table', 'resize_chart', 'resize_shape', 'set_image_size', 'set_image_wrap', 'set_shape_fill', 'set_shape_line']);
  assert.equal(PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS.filter(i => PENDING_REVISIONS_EXEMPT_DOC_INTENTS.includes(i)).length, 0);
});

for (const intent of Object.keys(STEPS)) {
  test(`classifyOperation: ${intent} on a PENDING-REVISIONS document (4 revisions, track mode off) reaches APPLY with a real target`, () => {
    const r = docxAdapter.classifyOperation(primaryWith(PENDING_TC), opOf(intent));
    assert.equal(r.state, 'APPLY', `expected APPLY, got ${r.state} (${JSON.stringify(r.evidence)})`);
  });
  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document STILL refuses document-track-changes-on-unsupported`, () => {
    const r = docxAdapter.classifyOperation(primaryWith(TRACK_ON_TC), opOf(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  });
}

test('POSITIVE CONTROL: a still-closed intent (rewrite_paragraph) on the SAME pending-revisions document refuses document-has-pending-revisions', () => {
  const p = planOperations({ steps: [{ intent: 'rewrite_paragraph', selector: { text: ANCHOR }, text: 'new' }] });
  assert.equal(p.ok, true, JSON.stringify(p));
  const r = docxAdapter.classifyOperation(primaryWith(PENDING_TC), p.operations[0]);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// ---- end to end on the fake transport: image + table families -------------------------------------------------------------------
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const cell = text => ({ span: 1, paras: [{ text, props: { ...PLAIN } }] });
const paragraphs = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }];
const image = (i, over = {}) => ({ index: i, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: `img-p${i}`, ...over });
async function run(store, task, script) {
  let t = 0;
  const driver = createFakeDocxDriver(store, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  return { result, x: result.execution, driver };
}
const E2E = {
  set_image_size: { store: () => createStore(paragraphs(), { doc: { images: [image(0), image(1)] } }), step: { intent: 'set_image_size', selector: { index: 1 }, widthEmu: 1000, heightEmu: 2000 } },
  set_image_wrap: { store: () => createStore(paragraphs(), { doc: { images: [image(0), image(1)] } }), step: { intent: 'set_image_wrap', selector: { index: 1 }, wrap: 'square' } },
  format_table: { store: () => createStore(paragraphs(), { doc: { tables: [{ rows: [[cell('Header cell'), cell('r0c1')], [cell('r1c0'), cell('r1c1')]] }] } }), step: { intent: 'format_table', table: { text: 'Header cell' }, borders: { top: { style: 'single', size: 4, color: '#FF0000' } } } },
};
for (const [intent, c] of Object.entries(E2E)) {
  if (intent === 'format_table') {
    // GH #479 U10.v3: format_table is paired with a dispatch-BEFORE target gate. The fake transport reports pending revisions it cannot
    // LOCATE, so the gate must refuse -- named, with nothing written; the located-elsewhere APPLY is covered at classify level (u10.5 gate test).
    test('PRODUCT (fake transport): format_table on a document whose pending revisions cannot be located is refused BEFORE dispatch, named, nothing written', async () => {
      const s = c.store();
      const { x } = await run(s, { id: 'u10.3', steps: [c.step] }, { trackChanges: PENDING_TC });
      assert.equal(s.saves, 0, 'nothing written');
      assert.ok(x.appliedOperations.every(e => e.status !== OPERATION_STATUS.APPLIED));
      assert.match(JSON.stringify(x.appliedOperations.map(e => e.evidence)), /pending-revision-location-unproven/);
    });
  } else {
    test(`PRODUCT (fake transport): ${intent} on a 4-pending-revision document is APPLIED and L3 passes -- the revision set is unchanged`, async () => {
      const s = c.store();
      const { result, x } = await run(s, { id: 'u10.3', steps: [c.step] }, { trackChanges: PENDING_TC });
      assert.ok(x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(x.appliedOperations.map(e => [e.status, e.evidence])));
      assert.ok(x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(x.preservationVerification));
      assert.equal(result.editOk, true);
    });
  }
  test(`PRODUCT RED CONTROL: ${intent} on a TRACK-MODE-ON document writes nothing and names document-track-changes-on-unsupported`, async () => {
    const s = c.store();
    const { x } = await run(s, { id: 'u10.3', steps: [c.step] }, { trackChanges: TRACK_ON_TC });
    assert.equal(s.saves, 0);
    assert.ok(x.appliedOperations.every(e => e.status !== OPERATION_STATUS.APPLIED));
    assert.match(JSON.stringify(x.appliedOperations.map(e => e.evidence)), /document-track-changes-on-unsupported/);
  });
}
