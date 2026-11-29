'use strict';

/**
 * GH #479 U10.4 (parent #467): the verifyPreservation of the six body-insert intents folds in the
 * pending-revision re-proof through the one shared wrapper (doc-level-revision-exemption.cjs).
 * These families' own L3 needs a real post-write document to pass, so this file tests the WIRING:
 * on an observation pair whose own checks cannot pass (a document with no readable anchor), a
 * changed revision count / signature is still reported by name (so the re-proof ran for that
 * intent), an unchanged set attaches its measured counts as evidence, an unreadable count is attached as
 * unmeasured, and an insert_image into a table cell (not exempt) gets NO revision evidence.
 * The end-to-end GREEN is the LIVE probe's job (docx-gh479-u10.4-inserts-on-revised-doc-probe.live.cjs).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const families = {
  insert_paragraphs: require('../../src/adapters/docx/families/paragraphs-insert.cjs'),
  insert_table: require('../../src/adapters/docx/families/table-insert.cjs'),
  insert_image: require('../../src/adapters/docx/families/image-insert.cjs'),
  insert_shape: require('../../src/adapters/docx/families/shape-insert.cjs'),
  insert_chart: require('../../src/adapters/docx/families/chart-insert.cjs'),
  insert_section_break: require('../../src/adapters/docx/families/section-break-insert.cjs'),
};

const ANCHOR = 'GH479U10.4 anchor';
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const tcOf = (n, author) => (n === undefined ? {} : { trackChanges: { trackModeOn: false, pendingRevisionCount: n, allChanges: rows(n, author) } });
// an observation whose own checks cannot pass: the anchor paragraph is not in it
const obs = (n, author) => ({ primary: normalizeInventory({ html: '<p>unrelated</p>', document: { ...tcOf(n, author) } }) });

const STEPS = {
  insert_paragraphs: { intent: 'insert_paragraphs', selector: { afterParagraph: ANCHOR }, paragraphs: [{ text: 'x' }] },
  insert_table: { intent: 'insert_table', selector: { afterParagraph: ANCHOR }, rows: 1, cols: 1 },
  insert_image: { intent: 'insert_image', selector: { afterParagraph: ANCHOR }, source: PNG, widthEmu: 914400, heightEmu: 914400 },
  insert_shape: { intent: 'insert_shape', selector: { afterParagraph: ANCHOR }, shape: { type: 'rect', widthMm: 40, heightMm: 20, fill: 'C8C8C8', stroke: '000000', text: 't' } },
  insert_chart: { intent: 'insert_chart', selector: { afterParagraph: ANCHOR }, chart: { type: 'bar', widthMm: 80, heightMm: 50, categories: ['A', 'B'], series: [{ name: 'S', values: [1, 2] }] } },
  insert_section_break: { intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' },
};

for (const [intent, step] of Object.entries(STEPS)) {
  const planned = planOperations({ steps: [step] });
  const op = planned.operations && planned.operations[0];
  const fam = families[intent];

  test(`${intent}: the step plans (fixture sanity)`, () => assert.equal(planned.ok, true, JSON.stringify(planned)));

  test(`WIRING: ${intent} verifyPreservation reports a changed revision count (4 -> 5) by name, even though its own checks fail`, () => {
    const own = fam.verifyPreservation(op, obs(4), obs(4));
    assert.equal(own.ok, false, 'precondition: the family own checks cannot pass on this observation');
    assert.equal(own.evidence.pendingRevisionPreservation.reason, 'pending-revisions-unchanged-by-signature', 'an unchanged set attaches its measured counts');
    assert.equal(own.evidence.pendingRevisionPreservation.beforeCount, own.evidence.pendingRevisionPreservation.afterCount);
    const r = fam.verifyPreservation(op, obs(4), obs(5));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });
  test(`WIRING: ${intent} reports a clean document (0) that gained a revision (0 -> 1) and a same-count content change (author A -> B)`, () => {
    assert.equal(fam.verifyPreservation(op, obs(0), obs(1)).evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
    assert.equal(fam.verifyPreservation(op, obs(4, 'A'), obs(4, 'B')).evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });
  test(`WIRING: ${intent} attaches unmeasured:true when the count is unreadable`, () => {
    const r = fam.verifyPreservation(op, obs(), obs());
    assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  });
}

test('SCOPE: insert_image into a TABLE CELL (not exempt) gets NO revision re-proof', () => {
  const planned = planOperations({ steps: [{ intent: 'insert_image', selector: { tableCell: { text: 'x' } }, source: PNG, widthEmu: 914400, heightEmu: 914400 }] });
  assert.equal(planned.ok, true, JSON.stringify(planned));
  const r = families.insert_image.verifyPreservation(planned.operations[0], obs(4), obs(5));
  assert.equal(r.evidence && r.evidence.pendingRevisionPreservation, undefined);
});
