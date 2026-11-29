'use strict';

/**
 * GH #479 U4 (Track Changes 10/10 follow-up, parent #467, internal tracker, kiosztva zero comment
 * #ref). Extends the U1/U3 pending-revisions narrowing mechanism to delete_paragraph and
 * move_paragraph_before/move_paragraph_after, track mode OFF only (this file's own scope) --
 * track mode ON stays the unconditional blanket refusal for move, durably (U5b, out of scope).
 * For delete_paragraph, track mode ON went through two reversals within this SAME card: U5a v1/v2
 * tried a narrowing (a whole-paragraph `ApiParagraph.Delete()`), MEASURED, LIVE, to be an
 * UNTRACKED physical delete, and REVERTED in v3 back to the blanket refusal; GH #479 U5c then
 * measured a DIFFERENT engine mechanism (a RANGE-level delete) that DOES produce the tracked
 * shape, and delete_paragraph is narrowed again, durably, as of U5c -- the one affected test
 * below is updated to match (full four-angle coverage for the track-mode-ON case lives in
 * test/static/docx-gh479-u5a-track-mode-insert-delete.test.cjs, not duplicated here). Reuses the
 * EXACT SAME mechanism
 * (inventory.cjs's own `pendingRevisionCarryAt`/`selectorTextOverlapsPendingChange`, exercised
 * via adapter.cjs's own `adapterTrackChangesGate`, generic by duck-typing on
 * `family.rewriteTargetCarriesPendingRevision`/`family.diagnosePendingRevisionGate`) -- not a new
 * gate. For delete, the target is the deleted paragraph. For move, BOTH the moved paragraph (the
 * source) AND the anchor (the destination) must be provably clean -- carrying either refuses.
 *
 * Fixture convention (run/para/chg/trackChanges/primaryWith helpers) copied from
 * docx-gh479-u3-format-insert-pending-revision-narrowing.test.cjs, with a THIRD block added for
 * move's own destination.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');

const run = (t, start, end) => ({ text: t, start, end, format: {} });
const para = (t, runs, engineInternalId, extra = {}) => ({
  kind: 'paragraph', text: t, runs,
  engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId,
  locator: { fingerprint: 'x' },
  ...extra,
});
const chg = (author, type, value, date, reviewedElement, authorSeq) => ({ author, type, value, date, reviewedElement, authorSeq });
const trackChanges = (allChanges, trackModeOn = false) => ({
  trackModeOn, pendingRevisionCount: allChanges.length,
  textChanges: {
    TextAdd: allChanges.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })),
    TextRem: allChanges.filter(e => e.type === 'TextRem').map(e => ({ author: e.author, text: e.value })),
  },
  allChanges,
});
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const ONE_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];

// GH #413's own closesSectionBoundary fail-closes ("cannot prove this is safe") whenever
// document.sections is entirely unread -- a single-section array (never the closer, length < 2)
// keeps that PRE-EXISTING, unrelated guard out of this file's own delete/move fixtures.
function primaryWith(blocks, allChanges, trackModeOn = false) {
  return { blocks, document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED, sections: [{}] } };
}

// ============================= delete_paragraph ====================================
// block 0 carries the pending insertion; block 1 is a clean MIDDLE paragraph (so delete never
// hits the GH #321 document-edge sentinel); block 2 is a trailing paragraph, keeping block 1
// away from the document's own end too.

const DEL_REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const DEL_CLEAN_MIDDLE = para('A clean paragraph to delete', [run('A clean paragraph to delete', 0, 28)], 'P2');
const DEL_TRAILING = para('A trailing paragraph', [run('A trailing paragraph', 0, 21)], 'P3');
const DEL_BLOCKS = [DEL_REVISION_BLOCK, DEL_CLEAN_MIDDLE, DEL_TRAILING];

test('delete_paragraph GREEN: deleting a paragraph that carries none of the document\'s pending revisions reaches APPLY', () => {
  const primary = primaryWith(DEL_BLOCKS, ONE_CHANGE);
  const op = { intent: 'delete_paragraph', selector: { text: DEL_CLEAN_MIDDLE.text } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('delete_paragraph RED CONTROL: deleting the target that carries the pending revision still refuses document-has-pending-revisions, named', () => {
  const primary = primaryWith(DEL_BLOCKS, ONE_CHANGE);
  const op = { intent: 'delete_paragraph', selector: { text: DEL_REVISION_BLOCK.text } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

test('delete_paragraph RED CONTROL: an unresolvable selector stays FAIL_CLOSED, named by the family\'s own reason', () => {
  const primary = primaryWith(DEL_BLOCKS, ONE_CHANGE);
  const op = { intent: 'delete_paragraph', selector: { text: 'this text does not exist anywhere in the document', before: 'nope', after: 'nope' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'delete-surviving-context-not-found');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
});

test('delete_paragraph GREEN (the overlap fallback): a selector naming a pending change\'s OWN span stays document-has-pending-revisions, named target-in-pending-change -- never the family\'s generic reason', () => {
  const primary = primaryWith(DEL_BLOCKS, ONE_CHANGE);
  const op = { intent: 'delete_paragraph', selector: { text: 'INSERTED', before: 'nope', after: 'nope' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'the TRUE cause -- never the family\'s generic reason');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
});

// GH #479 U5a v1/v2 tried a track-mode-ON narrowing for delete_paragraph (paragraph.cjs's own
// trackedDeleteBody, a whole-paragraph `ApiParagraph.Delete()`), and MEASURED, LIVE, to dispatch
// an UNTRACKED, physical delete -- REVERTED in v3, back to the unconditional blanket refusal this
// file originally asserted. GH #479 U5c (a LIVE finding): a DIFFERENT engine mechanism (a
// RANGE-level delete, `target.GetRange()` + `ApiRange.Delete()`) was measured to produce the
// "paragraph stays, pending-deleted" shape the card wanted all along -- delete_paragraph's own
// track-mode-ON case is narrowed again, this time durably (this file's own scope note above is
// updated to match: U4 covers track-mode-OFF; this ONE boundary test is kept here, updated,
// rather than duplicating the full four-angle coverage, which lives in
// test/static/docx-gh479-u5a-track-mode-insert-delete.test.cjs alongside the rest of U5c).
test('delete_paragraph GREEN (GH #479 U5c): track-changes mode ON + a CLEAN target now reaches APPLY (dispatched via trackedDeleteBody) -- the full four-angle coverage lives in docx-gh479-u5a-track-mode-insert-delete.test.cjs', () => {
  const primary = primaryWith(DEL_BLOCKS, [], true);
  const op = { intent: 'delete_paragraph', selector: { text: DEL_CLEAN_MIDDLE.text } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

// ============================= move_paragraph_before / move_paragraph_after ========
// block 0 carries the pending insertion; block 1 is the clean SOURCE (the paragraph to move);
// block 2 is the clean DESTINATION anchor. Both source and destination are checked -- carrying
// either refuses.

// Layout deliberately spreads SOURCE, REVISION and DESTINATION apart with fillers on every side
// (SOURCE at 1, REVISION at 3, DESTINATION at 5) -- so NO pairing used below (source/destination,
// either direction) is already adjacent, which would make classifyInner reach SATISFIED (0
// dispatch, the r5 rule steps the gate aside) instead of the APPLY/FAIL_CLOSED this file means to
// exercise.
const MOVE_FILLER_0 = para('Filler paragraph zero', [run('Filler paragraph zero', 0, 22)], 'F0');
const MOVE_CLEAN_SOURCE = para('A clean paragraph to move', [run('A clean paragraph to move', 0, 26)], 'P2');
const MOVE_FILLER_1 = para('Filler paragraph one', [run('Filler paragraph one', 0, 21)], 'F1');
const MOVE_REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const MOVE_FILLER_2 = para('Filler paragraph two', [run('Filler paragraph two', 0, 20)], 'F2');
const MOVE_CLEAN_DESTINATION = para('A clean destination anchor', [run('A clean destination anchor', 0, 27)], 'P3');
const MOVE_BLOCKS = [MOVE_FILLER_0, MOVE_CLEAN_SOURCE, MOVE_FILLER_1, MOVE_REVISION_BLOCK, MOVE_FILLER_2, MOVE_CLEAN_DESTINATION];

for (const intent of ['move_paragraph_before', 'move_paragraph_after']) {
  test(`${intent} GREEN: a move whose source AND destination carry none of the document's pending revisions reaches APPLY`, () => {
    const primary = primaryWith(MOVE_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: MOVE_CLEAN_SOURCE.text }, destinationSelector: { text: MOVE_CLEAN_DESTINATION.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });

  test(`${intent} RED CONTROL: a move whose SOURCE carries the pending revision still refuses document-has-pending-revisions, named (destination not even reached)`, () => {
    const primary = primaryWith(MOVE_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: MOVE_REVISION_BLOCK.text }, destinationSelector: { text: MOVE_CLEAN_DESTINATION.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 3 });
  });

  test(`${intent} RED CONTROL: a move whose DESTINATION carries the pending revision still refuses document-has-pending-revisions, named, even with a clean source`, () => {
    const primary = primaryWith(MOVE_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: MOVE_CLEAN_SOURCE.text }, destinationSelector: { text: MOVE_REVISION_BLOCK.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 3 });
  });

  test(`${intent} RED CONTROL: an unresolvable source selector stays FAIL_CLOSED, named by the family's own reason`, () => {
    const primary = primaryWith(MOVE_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: 'this source text does not exist anywhere in the document' }, destinationSelector: { text: MOVE_CLEAN_DESTINATION.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'move-target-not_found');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
  });

  test(`${intent} GREEN (the overlap fallback): a source selector naming a pending change's OWN span stays document-has-pending-revisions, named target-in-pending-change`, () => {
    const primary = primaryWith(MOVE_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: 'INSERTED' }, destinationSelector: { text: MOVE_CLEAN_DESTINATION.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'the TRUE cause -- never the family\'s generic reason');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
  });

  test(`${intent} RED CONTROL: track-changes mode ON stays the unconditional blanket refusal -- U4 is explicitly track-mode-OFF-only scope (U5)`, () => {
    const primary = primaryWith(MOVE_BLOCKS, [], true);
    const op = { intent, selector: { text: MOVE_CLEAN_SOURCE.text }, destinationSelector: { text: MOVE_CLEAN_DESTINATION.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  });
}

// ============================= named boundary: delete on a LIST ITEM ========================
// A list-item delete target never resolves to a top-level blockIndex (pendingRevisionCarryAt's
// own requirement) -- stays at the unconditional blanket refusal, same as before this round, not
// silently narrowed.

test('delete_paragraph RED CONTROL (named boundary, not narrowed): a LIST ITEM target stays the unconditional blanket refusal even when the item itself is clean', () => {
  const listBlock = { kind: 'list', items: [
    { kind: 'list_item', text: 'first item', prev: null, next: 'second item', node: { text: 'first item' } },
    { kind: 'list_item', text: 'second item', prev: 'first item', next: null, node: { text: 'second item' } },
  ] };
  const primary = primaryWith([DEL_REVISION_BLOCK, listBlock], ONE_CHANGE);
  const op = { intent: 'delete_paragraph', selector: { text: 'second item' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
});
