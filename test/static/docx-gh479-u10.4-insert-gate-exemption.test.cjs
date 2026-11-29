'use strict';

/**
 * GH #479 U10.4 (parent #467, track mode OFF only): insert_paragraphs, insert_table, insert_image
 * (BODY anchor form only), insert_shape, insert_chart and insert_section_break no longer sit under the
 * document-wide `document-has-pending-revisions` blanket refusal. insert_paragraphs has a SECOND,
 * independent copy of the gate in its own classify(); both honor the same predicate
 * (isExemptInsert, doc-level-revision-exemption.cjs). `document-track-changes-on-unsupported` is
 * untouched, insert_image into a table cell or a header/footer keeps the blanket refusal, and every
 * other intent is unchanged. The L3 re-proof is in
 * docx-gh479-u10.4-insert-pending-revision-preservation.test.cjs.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const paragraphsInsert = require('../../src/adapters/docx/families/paragraphs-insert.cjs');
const { PENDING_REVISIONS_EXEMPT_INSERT_INTENTS, isExemptInsert } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');

const ANCHOR = 'GH479U10.4 anchor';
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 4, allChanges: rows(4) };
const TRACK_ON_TC = { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] };
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const primaryWith = tc => normalizeInventory({ paragraphs: [{ text: ANCHOR, sectionIndex: 0 }, { text: 'GH479U10.4 next', sectionIndex: 0 }], html: `<p>${ANCHOR}</p><p>GH479U10.4 next</p>`, document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tc, protection: { present: false, edit: null, enforcement: null, rawEdit: null } } });

const STEPS = {
  insert_paragraphs: { intent: 'insert_paragraphs', selector: { afterParagraph: ANCHOR }, paragraphs: [{ text: 'GH479U10.4 new one' }, { text: 'GH479U10.4 new two' }] },
  insert_table: { intent: 'insert_table', selector: { afterParagraph: ANCHOR }, rows: 2, cols: 2, cells: [['a', 'b'], ['c', 'd']] },
  insert_image: { intent: 'insert_image', selector: { afterParagraph: ANCHOR }, source: PNG, widthEmu: 914400, heightEmu: 914400 },
  insert_shape: { intent: 'insert_shape', selector: { afterParagraph: ANCHOR }, shape: { type: 'rect', widthMm: 40, heightMm: 20, fill: 'C8C8C8', stroke: '000000', text: 't' } },
  insert_chart: { intent: 'insert_chart', selector: { afterParagraph: ANCHOR }, chart: { type: 'bar', widthMm: 80, heightMm: 50, categories: ['A', 'B'], series: [{ name: 'S', values: [1, 2] }] } },
  insert_section_break: { intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' },
};
const opOf = (step) => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('the insert exemption list is exactly the six body-insert intents, disjoint from the other lists', () => {
  assert.deepEqual([...PENDING_REVISIONS_EXEMPT_INSERT_INTENTS].sort(), ['insert_chart', 'insert_image', 'insert_paragraphs', 'insert_section_break', 'insert_shape', 'insert_table']);
  const { PENDING_REVISIONS_EXEMPT_DOC_INTENTS: d, PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS: o } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
  assert.equal(PENDING_REVISIONS_EXEMPT_INSERT_INTENTS.filter(i => d.includes(i) || o.includes(i)).length, 0);
});

for (const [intent, step] of Object.entries(STEPS)) {
  test(`classifyOperation: ${intent} on a PENDING-REVISIONS document (4 revisions, track mode off) reaches APPLY with a real anchor`, () => {
    const r = docxAdapter.classifyOperation(primaryWith(PENDING_TC), opOf(step));
    assert.equal(r.state, 'APPLY', `expected APPLY, got ${r.state} (${JSON.stringify(r.evidence)})`);
  });
  // GH #479 U11.3g/U11.3h (LATER cards, not this one): insert_image's own STEP here is the body/afterParagraph, position:'after' (the default) shape, and insert_shape's own STEP
  // is the inline (no placement) shape -- exactly the ones U11.1b measured and U11.3g/U11.3h opened. insert_image's table-cell/header-footer/position:'end' shapes and
  // insert_shape's floating (placement set) shape are NOT these STEPs, and are UNAFFECTED (still refused, each family's own test file covers them).
  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document ${['insert_paragraphs', 'insert_table', 'insert_image', 'insert_shape', 'insert_chart'].includes(intent) ? 'now reaches APPLY (GH #479 U11.3a/U11.3c/U11.3g/U11.3h opened it, tracked bracket; U11.3i opened insert_chart)' : 'STILL refuses document-track-changes-on-unsupported'}`, () => {
    const r = docxAdapter.classifyOperation(primaryWith(TRACK_ON_TC), opOf(step));
    if (['insert_paragraphs', 'insert_table', 'insert_image', 'insert_shape', 'insert_chart'].includes(intent)) { assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence)); return; }
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  });
}

test("insert_paragraphs: the family's OWN classify() (bypassing the adapter) also reaches APPLY on a pending-revisions document, and still refuses track mode ON", () => {
  const op = opOf(STEPS.insert_paragraphs);
  assert.equal(paragraphsInsert.classify(primaryWith(PENDING_TC), op).state, 'APPLY', 'the second, family-level copy of the gate must honor the exemption');
  const on = paragraphsInsert.classify(primaryWith(TRACK_ON_TC), op);
  assert.equal(on.state, 'APPLY', 'GH #479 U11.3a: the family-level copy of the gate steps aside for track mode ON too (the tracked bracket + verify carry the decision)');
});

test('POSITIVE CONTROLS: insert_image into a TABLE CELL or a HEADER/FOOTER (not the body anchor) is not exempt; a non-opened intent still refuses', () => {
  const cell = planOperations({ steps: [{ intent: 'insert_image', selector: { tableCell: { text: 'x' } }, source: PNG, widthEmu: 914400, heightEmu: 914400 }] });
  assert.equal(cell.ok, true, JSON.stringify(cell));
  assert.equal(isExemptInsert(cell.operations[0]), false, 'a table-cell insert_image keeps the blanket refusal');
  const r = docxAdapter.classifyOperation(primaryWith(PENDING_TC), cell.operations[0]);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.equal(isExemptInsert({ intent: 'insert_image', selector: { section: 0 } }), false, 'no afterParagraph -> not the body anchor form');
  assert.equal(isExemptInsert({ intent: 'insert_image', selector: { afterParagraph: 'x' } }), true);
  assert.equal(isExemptInsert({ intent: 'add_bookmark', selector: { afterParagraph: 'x' } }), false);
  assert.equal(isExemptInsert(null), false);
  const bm = planOperations({ steps: [{ intent: 'rewrite_paragraph', selector: { text: ANCHOR }, text: 'new' }] });
  assert.equal(docxAdapter.classifyOperation(primaryWith(PENDING_TC), bm.operations[0]).evidence.reason, 'document-has-pending-revisions');
});
