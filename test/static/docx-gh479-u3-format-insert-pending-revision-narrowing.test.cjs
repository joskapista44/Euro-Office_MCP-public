'use strict';

/**
 * GH #479 U3 (Track Changes 10/10 follow-up, parent #467, internal tracker, kiosztva zero comment
 * #ref). Extends the U1 pending-revisions narrowing mechanism (already live for
 * rewrite_paragraph, text.cjs) to two more write families, track mode OFF only AT THE TIME of
 * this card (format_text's own track-mode-ON case stayed the unconditional blanket refusal, and
 * still does -- U5b, out of scope; insert_paragraph_before/insert_paragraph_after's own
 * track-mode-ON case is narrowed too as of GH #479 U5a -- this file's one superseded test below is
 * updated in place rather than left teaching a stale rule):
 * format_text (formatting.cjs) and insert_paragraph_before/insert_paragraph_after
 * (paragraph.cjs). Reuses the EXACT SAME mechanism (inventory.cjs's own `pendingRevisionCarryAt`,
 * exercised via adapter.cjs's own `adapterTrackChangesGate`, generic by duck-typing on
 * `family.rewriteTargetCarriesPendingRevision`/`family.diagnosePendingRevisionGate`) -- not a new
 * gate, per a maintainer's own words ("nem uj mechanizmus").
 *
 * Fixture convention (run/para/chg/trackChanges/primaryWith helpers) copied, with minor
 * adaptation (a parametrized blocks array, since this file covers two families with two
 * different block shapes), from docx-gh479-u1-pending-revision-narrowing.test.cjs, so a
 * resolvable allChanges row is built the SAME way trackedChangesListOf's own tests already prove
 * it resolves.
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

function primaryWith(blocks, allChanges, trackModeOn = false) {
  return { blocks, document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED } };
}

// ============================= format_text (formatting.cjs) ====================================
// block 0 carries the pending insertion ("INSERTED", author A); block 1 is untouched by any
// pending revision -- the SAME two-paragraph shape U1's own fixture uses. format_text needs each
// block to carry a readable `format` object (formatting.cjs's own classifyInner: `if
// (!r.target.format) return FAIL_CLOSED 'format-state-unreadable'`), which U1's bare text.cjs
// fixture does not need at all.

const FMT_REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1', { format: { bold: false } });
const FMT_CLEAN_BLOCK = para('A clean paragraph to format', [run('A clean paragraph to format', 0, 28)], 'P2', { format: { bold: false } });
const FMT_BLOCKS = [FMT_REVISION_BLOCK, FMT_CLEAN_BLOCK];

test('format_text GREEN: a format_text op on a paragraph that carries none of the document\'s pending revisions reaches APPLY', () => {
  const primary = primaryWith(FMT_BLOCKS, ONE_CHANGE);
  const op = { intent: 'format_text', selector: { text: FMT_CLEAN_BLOCK.text }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('format_text RED CONTROL: a format_text op whose OWN target carries the pending revision still refuses document-has-pending-revisions, named', () => {
  const primary = primaryWith(FMT_BLOCKS, ONE_CHANGE);
  const op = { intent: 'format_text', selector: { text: FMT_REVISION_BLOCK.text }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

test('format_text RED CONTROL: an unresolvable selector stays FAIL_CLOSED, never a blind pass just because the target-unresolved branch cannot decide carries', () => {
  const primary = primaryWith(FMT_BLOCKS, ONE_CHANGE);
  const op = { intent: 'format_text', selector: { text: 'this text does not exist anywhere in the document' }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  // adapterTrackChangesGate's own r7 rule (reused verbatim): when the family's own classify()
  // independently names a different FAIL_CLOSED reason for this exact unresolved selector
  // (formatting.cjs's own resolveFormattable ambiguity), THAT is returned, not the generic
  // document-has-pending-revisions -- the pending revisions are not why this target is unresolved.
  assert.equal(r.evidence.reason, 'format-target-not_found');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
});

// ---- v3 (a maintainer's #ref KERES 3, a LIVE finding -- ROUND_H): a selector naming (or sitting
// inside) a pending revision's own span never resolves through resolveFormattable's own
// block-text match either (it is a SPAN inside a paragraph, not that paragraph's own standalone
// text) -- so it ALSO landed on target-unresolved, and the family-reason passthrough wrongly
// reported formatting.cjs's own generic not-found reason instead of the TRUE cause. Fixed by
// reusing inventory.cjs's own selectorTextOverlapsPendingChange (text.cjs's own r8/r9 fix,
// extracted), the SAME tests as docx-gh479-u1-pending-revision-narrowing.test.cjs's own r8/r9,
// adapted to format_text. -------------------------------------------------------------------

test('format_text v3 GREEN (the ROUND_H LIVE finding, reproduced): a selector naming a pending change\'s OWN span (not the whole paragraph\'s text) stays document-has-pending-revisions, named target-in-pending-change -- never the family\'s generic not-found reason', () => {
  const primary = primaryWith(FMT_BLOCKS, ONE_CHANGE);
  // 'INSERTED' is the pending change's own value -- a SPAN inside FMT_REVISION_BLOCK's text
  // ('Keep INSERTED end'), never that paragraph's own, standalone text.
  const op = { intent: 'format_text', selector: { text: 'INSERTED' }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'the TRUE cause -- never the family\'s generic not-found reason');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
});

test('format_text v3 GREEN: a selector naming text that falls INSIDE a revision-carrying block (but is not the change\'s own value) is ALSO target-in-pending-change, never the family\'s reason', () => {
  const primary = primaryWith(FMT_BLOCKS, ONE_CHANGE);
  const op = { intent: 'format_text', selector: { text: 'Keep' }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
});

test('format_text v3 RED CONTROL: a selector that overlaps NEITHER a pending change\'s own value NOR a revision-carrying block\'s text still reaches the family\'s own named reason -- v2\'s own test, unaffected by v3', () => {
  const primary = primaryWith(FMT_BLOCKS, ONE_CHANGE);
  const op = { intent: 'format_text', selector: { text: 'this text does not exist anywhere in the document' }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'format-target-not_found');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
});

test('format_text RED CONTROL: track-changes mode ON stays the unconditional blanket refusal for format_text -- U3 is explicitly track-mode-OFF-only scope (U4)', () => {
  const primary = primaryWith(FMT_BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: FMT_CLEAN_BLOCK.text }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

// ======================= insert_paragraph_before / insert_paragraph_after ======================
// block 0 carries the pending insertion; block 1 is the clean anchor. paragraph.cjs's own
// classifyInsert needs no `format` field at all (TARGET_KINDS-based resolution only), unlike
// formatting.cjs above.

const INS_REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const INS_CLEAN_ANCHOR = para('An anchor paragraph for insert', [run('An anchor paragraph for insert', 0, 30)], 'P2');
const INS_BLOCKS = [INS_REVISION_BLOCK, INS_CLEAN_ANCHOR];

for (const intent of ['insert_paragraph_before', 'insert_paragraph_after']) {
  test(`${intent} GREEN: an insert anchored on a paragraph that carries none of the document's pending revisions reaches APPLY`, () => {
    const primary = primaryWith(INS_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: INS_CLEAN_ANCHOR.text }, text: `Brand new ${intent} paragraph text, never seen elsewhere` };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });

  test(`${intent} RED CONTROL: an insert whose OWN anchor carries the pending revision still refuses document-has-pending-revisions, named`, () => {
    const primary = primaryWith(INS_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: INS_REVISION_BLOCK.text }, text: `Brand new ${intent} paragraph text, never seen elsewhere` };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
  });

  test(`${intent} RED CONTROL: an unresolvable anchor selector stays FAIL_CLOSED, named by the family's own anchor-resolution reason`, () => {
    const primary = primaryWith(INS_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: 'this anchor text does not exist anywhere in the document' }, text: `Brand new ${intent} paragraph text, never seen elsewhere` };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'insert-anchor-not-found');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
  });

  // v3 (a maintainer's #ref KERES 3, a LIVE finding -- ROUND_I): the SAME fix as format_text's own v3
  // tests above, for the insert family's own anchor resolution (reused via inventory.cjs's
  // selectorTextOverlapsPendingChange, never a second copy).
  test(`${intent} v3 GREEN (the ROUND_I LIVE finding, reproduced): an anchor selector naming a pending change's OWN span stays document-has-pending-revisions, named target-in-pending-change -- never the family's generic anchor-resolution reason`, () => {
    const primary = primaryWith(INS_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: 'INSERTED' }, text: `Brand new ${intent} paragraph text, never seen elsewhere` };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'the TRUE cause -- never the family\'s generic anchor-resolution reason');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
  });

  test(`${intent} v3 GREEN: an anchor selector naming text that falls INSIDE a revision-carrying block (but is not the change's own value) is ALSO target-in-pending-change`, () => {
    const primary = primaryWith(INS_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: 'Keep' }, text: `Brand new ${intent} paragraph text, never seen elsewhere` };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
  });

  test(`${intent} v3 RED CONTROL: an anchor selector overlapping NEITHER a pending change's own value NOR a revision-carrying block's text still reaches the family's own named reason -- v2's own test, unaffected by v3`, () => {
    const primary = primaryWith(INS_BLOCKS, ONE_CHANGE);
    const op = { intent, selector: { text: 'this anchor text does not exist anywhere in the document' }, text: `Brand new ${intent} paragraph text, never seen elsewhere` };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'insert-anchor-not-found');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
  });
}

// GH #479 U5a (superseding this test's own ORIGINAL U3 assertion, which read: "track-changes mode
// ON stays the unconditional blanket refusal -- paragraph.cjs's own TRACK_MODE_DEFERRED_TO_
// FAMILY_INTENTS is still rewrite_paragraph-only (U4 out of scope)"): insert_paragraph_before/
// insert_paragraph_after under track mode ON are now narrowed too (paragraph.cjs's own
// classifyUnderTrackMode, test/static/docx-gh479-u5a-track-mode-insert-delete.test.cjs has the
// full coverage) -- a provably clean anchor under track mode reaches APPLY, dispatched via this
// family's own trackedInsertBody, never the blanket refusal. This test's own scope note is
// updated in place rather than left teaching a now-superseded rule.
test('insert_paragraph_before GREEN (GH #479 U5a): track-changes mode ON, with a provably clean anchor, now reaches APPLY via this family\'s own classifyUnderTrackMode', () => {
  const primary = primaryWith(INS_BLOCKS, [], true);
  const op = { intent: 'insert_paragraph_before', selector: { text: INS_CLEAN_ANCHOR.text }, text: 'Brand new paragraph text, never seen elsewhere' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});
