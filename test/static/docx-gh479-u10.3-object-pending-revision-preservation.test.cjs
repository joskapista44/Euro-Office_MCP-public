'use strict';

/**
 * GH #479 U10.3 (parent #467): the verifyPreservation of the seven attribute-only object intents
 * folds in comments.cjs's pendingRevisionsExactlyUnchanged through the one shared wrapper
 * (doc-level-revision-exemption.cjs) -- the protective check that pairs the gate exemption in
 * docx-gh479-u10.3-object-gate-exemption.test.cjs. Per intent: GREEN (own checks pass AND the
 * revision set is unchanged), three RED shapes (count changed, clean doc gained a revision, same
 * count but a revision's content changed), UNMEASURED (own verdict, evidence attached), and the
 * rule that a failing OWN check is never rescued by an unchanged revision set. A still-closed
 * intent of another family (add_bookmark) must NOT get the revision check.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const shapeEdit = require('../../src/adapters/docx/families/shape-edit.cjs');
const chartEdit = require('../../src/adapters/docx/families/chart-edit.cjs');
const image = require('../../src/adapters/docx/families/image.cjs');
const tableFormat = require('../../src/adapters/docx/families/table-format.cjs');

const MM = 36000;
const ANCHOR = 'GH479U10.3 anchor';
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const tcOf = (n, author) => (n === undefined ? {} : { trackChanges: { trackModeOn: false, pendingRevisionCount: n, allChanges: rows(n, author) } });
const shapeRow = (over = {}) => ({ index: 0, text: 'txt', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous: ANCHOR, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, ...over });
const chartRow = (over = {}) => ({ index: 0, type: 'bar', cx: 90 * MM, cy: 60 * MM, paragraph: '', previous: ANCHOR, seriesJson: JSON.stringify([{ name: 'S', values: [1, 2] }]), categoriesJson: JSON.stringify(['A', 'B']), title: null, legend: null, ...over });
const img = (i, over = {}) => ({ index: i, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: `img-p${i}`, ...over });

const CASES = {
  resize_shape: { family: shapeEdit, step: { intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 40, heightMm: 20 },
    doc: after => ({ shapes: [shapeRow(after ? { cx: 40 * MM } : {})] }), html: `<p>${ANCHOR}</p>` },
  set_shape_fill: { family: shapeEdit, step: { intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: '00FF00' },
    doc: after => ({ shapes: [shapeRow(after ? { fill: { type: 'solid', color: { type: 'srgb', color: '00FF00' } } } : {})] }), html: `<p>${ANCHOR}</p>` },
  set_shape_line: { family: shapeEdit, step: { intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: 'ABCDEF' },
    doc: after => ({ shapes: [shapeRow(after ? { stroke: { widthEmu: 19050, color: { type: 'srgb', color: 'ABCDEF' } } } : {})] }), html: `<p>${ANCHOR}</p>` },
  resize_chart: { family: chartEdit, step: { intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 80, heightMm: 50 },
    doc: after => ({ charts: [chartRow(after ? { cx: 80 * MM, cy: 50 * MM } : {})] }), html: `<p>${ANCHOR}</p>` },
  set_image_size: { family: image, step: { intent: 'set_image_size', selector: { index: 1 }, widthEmu: 1000, heightEmu: 2000 },
    doc: after => ({ images: [img(0), img(1, after ? { cx: 1000, cy: 2000 } : {})] }), html: '<p>Body first.</p>' },
  set_image_wrap: { family: image, step: { intent: 'set_image_wrap', selector: { index: 1 }, wrap: 'square' },
    doc: after => ({ images: [img(0), img(1, after ? { drawingType: 'anchor', wrapType: 'square' } : {})] }), html: '<p>Body first.</p>' },
};
const state = (c, after, n, author) => ({ primary: normalizeInventory({ html: c.html, document: { ...c.doc(after), ...tcOf(n, author) } }) });

for (const [intent, c] of Object.entries(CASES)) {
  const planned = planOperations({ steps: [c.step] });
  const op = planned.operations && planned.operations[0];

  test(`${intent}: the step plans (fixture sanity)`, () => assert.equal(planned.ok, true, JSON.stringify(planned)));

  test(`GREEN: ${intent} verifyPreservation PASSes when its own checks pass AND the pending-revision set (4) is unchanged`, () => {
    const r = c.family.verifyPreservation(op, state(c, false, 4), state(c, true, 4));
    assert.equal(r.ok, true, JSON.stringify(r.evidence));
  });
  test(`RED: ${intent} FAILs when the revision count changed (4 -> 5), though its own checks alone pass`, () => {
    const own = c.family.verifyPreservation(op, state(c, false), state(c, true));
    assert.equal(own.ok, true, `precondition -- the family's own checks pass without a readable count: ${JSON.stringify(own.evidence)}`);
    const r = c.family.verifyPreservation(op, state(c, false, 4), state(c, true, 5));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });
  test(`RED: ${intent} FAILs when a clean document (0) gained a revision (0 -> 1)`, () => {
    const r = c.family.verifyPreservation(op, state(c, false, 0), state(c, true, 1));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });
  test(`RED: ${intent} FAILs when the count is unchanged but a revision's content changed (author A -> B)`, () => {
    const r = c.family.verifyPreservation(op, state(c, false, 4, 'A'), state(c, true, 4, 'B'));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });
  test(`UNMEASURED: ${intent} follows its own verdict when the count is unreadable, and attaches unmeasured:true`, () => {
    const r = c.family.verifyPreservation(op, state(c, false), state(c, true));
    assert.equal(r.ok, true, JSON.stringify(r.evidence));
    assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  });
  test(`${intent}: a failing OWN check is never rescued by an unchanged revision set`, () => {
    // an unrelated drawing appears in the AFTER state: the family's preserved-count checks must fail even though the revision set is unchanged
    const r = c.family.verifyPreservation(op, state(c, false, 4), { primary: normalizeInventory({ html: c.html, document: { ...c.doc(true), images: [img(0), img(1), img(2)], ...tcOf(4) } }) });
    assert.equal(r.ok, false, JSON.stringify(r.evidence));
  });
}

test('SCOPE: a still-closed intent (rewrite_paragraph) is selected by none of the wrappers\' predicates (its own family carries its own re-proof)', () => {
  const planned = planOperations({ steps: [{ intent: 'rewrite_paragraph', selector: { text: ANCHOR }, text: 'new' }] });
  assert.equal(planned.ok, true, JSON.stringify(planned));
  const { isExemptRemoval, isExemptObjectEdit, isExemptInsert, isExemptNote } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
  assert.deepEqual([isExemptRemoval(planned.operations[0]), isExemptObjectEdit(planned.operations[0]), isExemptInsert(planned.operations[0]), isExemptNote(planned.operations[0])], [false, false, false, false], 'the predicates the wrappers use do not select rewrite_paragraph');
});
