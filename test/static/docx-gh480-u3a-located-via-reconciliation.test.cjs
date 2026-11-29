'use strict';

/**
 * GH #480 U3 A (parent #467, tracker #370): `locatedRevisionsOf`'s own raw-text
 * scan (`rawBlocks.some(b => typeof b.text === 'string' && ...)`) never sees a table/list block --
 * they carry no `.text` -- so a text-bearing pending change living ONLY inside a table cell or
 * list item was ALWAYS counted "not located" (`revisions-not-located`, forcing views.complete to
 * false document-wide), even after GH #480 U2 A reconciled that cell/item against the stored
 * package's own `<w:ins>`/`<w:del>` (`cellRevisions`/`itemRevisions`, attached by
 * table-list-revision-view-xml.cjs's own `attachTableListRevisionViews`, trusted enough for
 * `views.original`/`markup` there already). This unit reads that SAME reconciled data as a second
 * source for the located-count -- an UNRECONCILED table/list (no `cellRevisions`/`itemRevisions`
 * at all) keeps the old behaviour exactly.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { trackChangesContextOf, locatedRevisionsOf, DOCX_PROJECTIONS } = require('../../src/server/read-tools.cjs');

const tc = (TextAdd, TextRem) => ({ trackChanges: { trackModeOn: false, pendingRevisionCount: TextAdd.length + TextRem.length, textChanges: { TextAdd, TextRem } } });

test('locatedRevisionsOf: a TextAdd entry living ONLY in a RECONCILED table cell (cellRevisions) now counts as located', () => {
  const blocks = [
    { kind: 'paragraph', text: 'Nothing relevant here', runs: [] },
    { kind: 'table', rows: [['r0c0']], cellRevisions: [[[{ kind: 'ins', id: 'W1', author: 'A', date: 1000, text: 'CELLVAL' }]]] },
  ];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'CELLVAL' }], []), blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 1, pending: 1 });
});

test('locatedRevisionsOf: a TextRem entry living ONLY in a RECONCILED list item (itemRevisions) now counts as located', () => {
  const blocks = [
    { kind: 'list', ordered: false, items: ['item base'], itemRevisions: [[{ kind: 'del', id: 'W2', author: 'A', date: 1000, text: 'LISTVAL' }]] },
  ];
  const ctx = trackChangesContextOf(tc([], [{ author: 'A', text: 'LISTVAL' }]), blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 1, pending: 1 });
});

test('locatedRevisionsOf: the SAME value NOT located when the table/list is UNRECONCILED (no cellRevisions/itemRevisions at all) -- the v1 boundary is unchanged', () => {
  const blocks = [
    { kind: 'table', rows: [['r0c0']] },
    { kind: 'list', ordered: false, items: ['item base'] },
  ];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'CELLVAL' }], [{ author: 'A', text: 'LISTVAL' }]), blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 0, pending: 2 });
});

test('locatedRevisionsOf: a value present in cellRevisions/itemRevisions text but NOT matching this entry\'s own text is still not located (text equality, never a guess)', () => {
  const blocks = [
    { kind: 'table', rows: [['r0c0']], cellRevisions: [[[{ kind: 'ins', id: 'W1', author: 'A', date: 1000, text: 'SOMETHING-ELSE' }]]] },
  ];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'CELLVAL' }], []), blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 0, pending: 1 });
});

test('DOCX_PROJECTIONS.read_text end to end: views.complete is true once a reconciled table cell carries the matching cellRevisions entry -- no more document-wide revisions-not-located for it', () => {
  const doc = tc([{ author: 'A', text: 'CELLVAL' }], []);
  const blocks = [
    { kind: 'paragraph', text: 'Clean paragraph, nothing pending here', runs: [], locator: { fingerprint: 'p0' } },
    {
      kind: 'table', rows: [['base CELLVAL']],
      originalRows: [['base']], markupRows: [['base {+CELLVAL+}']],
      cellRevisions: [[[{ kind: 'ins', id: 'W1', author: 'A', date: 1000, text: 'CELLVAL' }]]],
      locator: { fingerprint: 't0' },
    },
  ];
  const r = DOCX_PROJECTIONS.read_text({ document: doc, blocks });
  assert.ok(r.views);
  assert.equal(r.views.complete, true, 'the reconciled cell is no longer named incomplete, AND the document-wide revisions-not-located sentinel no longer fires for it');
  assert.deepEqual(r.views.incompleteBlocks, []);
});

test('DOCX_PROJECTIONS.read_text end to end: an UNRECONCILED table (no cellRevisions) still forces complete:false, exactly as before U3', () => {
  const doc = tc([{ author: 'A', text: 'CELLVAL' }], []);
  const blocks = [
    { kind: 'table', rows: [['base CELLVAL']], locator: { fingerprint: 't0' } },
  ];
  const r = DOCX_PROJECTIONS.read_text({ document: doc, blocks });
  assert.equal(r.views.complete, false);
  assert.deepEqual(r.views.incompleteBlocks, [
    { index: null, reason: 'revisions-not-located', located: 0, pending: 1 },
    { index: 0, reason: 'table-not-revision-processed' },
  ]);
});
