'use strict';

/**
 * GH #479 U1 (Track Changes 10/10 follow-up, parent #467, incremental normal-write opening #1 of
 * N -- the owner's own principle: NOT a global gate shutoff, opened family-by-family). Today
 * EVERY normal write refuses document-has-pending-revisions as soon as ANY revision is pending,
 * regardless of which paragraph the write actually targets (GH #418). This card narrows that,
 * for rewrite_paragraph alone: a rewrite is let through when its OWN resolved target carries
 * none of the document's pending revisions; track-changes mode ON stays a blanket refusal
 * (out of scope, U2), and an UNRESOLVED target or an unresolved pending-change location stays
 * fail-closed (text.cjs's own rewriteTargetCarriesPendingRevision, adapter.cjs's own gate).
 *
 * Fixture convention (run/para/chg/doc helpers) copied verbatim from
 * docx-gh469-tracked-changes-list.test.cjs, so a resolvable allChanges row is built the SAME way
 * trackedChangesListOf's own tests already prove it resolves.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const text = require('../../src/adapters/docx/families/text.cjs');

const run = (t, start, end) => ({ text: t, start, end, format: {} });
const para = (t, runs, engineInternalId) => ({ kind: 'paragraph', text: t, runs, engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId, locator: { fingerprint: 'x' } });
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

// block 0 carries the pending insertion ("INSERTED", author A); block 1 is untouched by any
// pending revision -- the SAME two-paragraph shape the U1 LIVE probe itself targets ("a MASIK
// bekezdes rewrite_paragraph-ja").
const REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const CLEAN_BLOCK = para('A clean paragraph to rewrite', [run('A clean paragraph to rewrite', 0, 29)], 'P2');
const ONE_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];

function primaryWith(allChanges, trackModeOn = false) {
  return { blocks: [REVISION_BLOCK, CLEAN_BLOCK], document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED } };
}

// ---- case 1: a revision elsewhere, the target is CLEAN -> APPLY -------------------------------

test('GREEN: rewrite_paragraph on a paragraph that carries none of the document\'s pending revisions reaches APPLY', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

// ---- case 2: the target itself carries the pending revision -> named refusal, unchanged -------

test('RED CONTROL: rewrite_paragraph whose OWN target carries the pending revision still refuses document-has-pending-revisions', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// ---- case 3: track mode ON, U1-UPDATED by U2 -- U1 left this a blanket refusal ("out of this
// round's scope"); U2 (GH #479, Track Changes 10/10 follow-up #2) opens it: a clean target now
// dispatches as a TRACKED replace (the #476 primitive) instead of refusing. See
// docx-gh479-u2-track-mode-tracked-write.test.cjs for the full U2 test suite -- this one test is
// updated here, in place, because it is the EXACT case the U1-era comment above named as
// deliberately out of scope, now in scope. ------------------------------------------------------

test('U1-UPDATED by U2: track-changes mode ON with a CLEAN target now reaches APPLY (dispatched as a tracked replace), never the old blanket refusal', () => {
  const primary = primaryWith([], true);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('U2 RED CONTROL: track-changes mode ON with a target that CARRIES an existing pending revision still refuses, named document-has-pending-revisions -- the U1 rule, reused, unaffected by opening the clean-target case', () => {
  const primary = primaryWith(ONE_CHANGE, true);
  const op = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// ---- fail-closed edge cases: an unresolved target, or an unresolved change location -----------

test('RED CONTROL, r7-UPDATED: a selector that does not resolve to any block stays refused -- never treated as "no revision on an unresolvable target". r7: the public reason now names the family\'s own cause (op.text matches nothing either, anchored or not), not the generic pending-revisions reason', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'this text does not exist anywhere in the document' }, text: 'x' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
});

test('RED CONTROL: a pending change whose own location could not be resolved (value not found in any run) keeps the CLEAN target refused too -- its location is unknown, never assumed elsewhere', () => {
  const unresolvable = [chg('A', 'TextAdd', 'this-value-matches-no-run-anywhere', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const primary = primaryWith(unresolvable);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// ---- r2 (a LIVE finding on the harness itself): the refusal evidence names WHICH fail-closed
// branch fired -- the public `reason` stays `document-has-pending-revisions`, the diagnosis rides
// in `evidence.targetRevisionGate`, never re-derivable only from reading the source. ------------

test('r2 GREEN: diagnosePendingRevisionGate on a clean target returns {carries:false, reason:"target-clean"} directly', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  assert.deepEqual(text.diagnosePendingRevisionGate(primary, op), { carries: false, reason: 'target-clean' });
});

test('r2: case 2 (target carries the revision) names it in evidence.targetRevisionGate, with which change and which block matched', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

test('r2: an unresolved selector names target-unresolved in evidence.targetRevisionGate, r7-UPDATED: the public reason now names the family\'s own FAIL_CLOSED cause, the diagnosis stays alongside it', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'this text does not exist anywhere in the document' }, text: 'x' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
  assert.deepEqual(r.evidence.familyClassify, { state: 'FAIL_CLOSED', reason: 'rewrite-terminal-identity-insufficient-selector' });
});

test('r2: an unresolved pending-change location names revision-location-unresolved, WHICH index, in evidence.targetRevisionGate -- the exact ambiguity #ref\'s own report could not tell apart from a resolved-but-matching target', () => {
  const unresolvable = [chg('A', 'TextAdd', 'this-value-matches-no-run-anywhere', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const primary = primaryWith(unresolvable);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'revision-location-unresolved', unresolvedCount: 1, unresolvedIndexes: [0] });
});

test('r2 FINDING (likely root cause of #ref\'s own VERDICT FAIL), r4-UPDATED: a NON-text pending revision whose own reviewedElement does NOT match any top-level block\'s engineInternalId (this fixture\'s own "rev1" -- neither P1 nor P2) stays unresolved via revision-location-unresolved, making a genuinely clean target refuse too -- r4 (below) narrows this further for the case where reviewedElement DOES name a block', () => {
  const formattingChange = [chg('A', 'ParaPrChange', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const primary = primaryWith(formattingChange);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.equal(r.evidence.targetRevisionGate.reason, 'revision-location-unresolved');
});

// ---- r4 (GH #479 U1, card #ref comment #ref -- the LIVE finding that broke ROUND_A): a
// non-text revision's own reviewedElement, when it DOES equal a top-level block's engineInternalId,
// resolves that block's location -- narrowing the r2 FINDING above to the one case it can now
// prove clean. --------------------------------------------------------------------------------

test('r4 GREEN: a formatting revision whose reviewedElement names the REVISION_BLOCK (P1) resolves there, letting the CLEAN target (P2) reach APPLY', () => {
  const formattingOnRevisionBlock = [chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'P1', 0)];
  const primary = primaryWith(formattingOnRevisionBlock);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('r4 RED CONTROL: a formatting revision whose reviewedElement names the TARGET block itself (P2) still refuses, via target-carries-revision', () => {
  const formattingOnCleanBlock = [chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'P2', 0)];
  const primary = primaryWith(formattingOnCleanBlock);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 1 });
});

test('r4 RED CONTROL: a formatting revision whose reviewedElement matches NO top-level block (a table cell or header, simulated by an id no block carries) stays revision-location-unresolved, never guessed', () => {
  const formattingUnmatched = [chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'P-NOWHERE', 0)];
  const primary = primaryWith(formattingUnmatched);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'revision-location-unresolved', unresolvedCount: 1, unresolvedIndexes: [0] });
});

// ---- r5 (a LIVE finding on ROUND_D's own retry, the same task dispatched again right after the
// ROUND_A write landed): classify()'s own idempotent-retry contract (classifyInner, anchored
// terminal-selector path) can legitimately reach SATISFIED on a retry even while a pending
// revision exists ELSEWHERE in the document -- but diagnosePendingRevisionGate resolves its
// target through op.selector (the OLD text, already gone post-write), gets target-unresolved, and
// without this round's fix would override the correct SATISFIED with the SAME named refusal a
// genuinely unresolved target gets. ------------------------------------------------------------

test('r5 GREEN: a retry whose op.selector names text ALREADY GONE (post-write) but whose op.text already sits at the anchored terminal location reaches SATISFIED, even with a pending revision elsewhere in the document', () => {
  // CLEAN_BLOCK's CURRENT text is already op.text -- simulating the state right after ROUND_A's
  // own successful write landed. op.selector still names the OLD (pre-write) text, exactly as a
  // naive retry of the SAME task would resend it.
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'A clean paragraph BEFORE the write', kind: 'paragraph' }, text: CLEAN_BLOCK.text };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'SATISFIED', JSON.stringify(r.evidence));
});

test('r5 RED CONTROL, r7-UPDATED: the SAME retry shape, but classifyInner itself does not reach SATISFIED (op.text matches nothing, anchored or not) -- stays refused, named by the family\'s own terminal-target reason', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'A clean paragraph BEFORE the write', kind: 'paragraph' }, text: 'this text matches nothing anywhere in the document' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-target-not_found');
});

test('r5 RED CONTROL: an ordinary APPLY (first dispatch, not a retry) on a target that DOES carry the pending revision is unaffected -- the gate still refuses, named', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

// ---- r6 (a maintainer's own KERES 2, a LIVE finding on r5's own retry round): r5's own fix did NOT fire
// on the REAL LIVE harness, because ROUND_A/ROUND_D's own selector carries NO anchors at all
// (`{ text: h393.OUTSIDE }`, the SAME selector BOTH the first dispatch and the retry use -- a
// realistic client simply resends the identical step). Root cause, named: classifyInner's own
// "no anchors" branch (text.cjs, GH #425 U2v2) checks ONLY whether op.text already matches a
// LIST ITEM's own terminal state -- a plain PARAGRAPH is deliberately EXCLUDED, per that round's
// own acceptance test (test/acceptance/docx-rewrite-slice.test.cjs, "retry identity: without
// structural anchors a missing original is FAIL_CLOSED, never a blind SATISFIED") -- so
// classifyInner returns FAIL_CLOSED/rewrite-terminal-identity-insufficient-selector here, NEVER
// SATISFIED, and r5's own `family.classify(...).state === 'SATISFIED'` check never fires. This is
// NOT r5's bug: it is a PRE-EXISTING, deliberately tested safety boundary this card's own r5 fix
// correctly left untouched -- widening it would need its own, separate review (it governs every
// rewrite_paragraph retry, not just a pending-revisions one), out of THIS card's scope. -----------

test('r6 FINDING, r7-UPDATED: the REAL LIVE selector shape (no anchors at all) never reaches classifyInner\'s SATISFIED -- it hits the PRE-EXISTING, deliberately-tested GH #425 U2v2 boundary (plain paragraphs excluded from the unanchored terminal-identity check) instead, named here via the new familyClassify diagnostic', () => {
  const primary = primaryWith(ONE_CHANGE);
  // the EXACT shape the LIVE harness uses: selector = { text: <the pre-write text> } only, no
  // kind/before/after/headingPath -- CLEAN_BLOCK already holds op.text (post-write state).
  const op = { intent: 'rewrite_paragraph', selector: { text: 'A clean paragraph BEFORE the write' }, text: CLEAN_BLOCK.text };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED', 'r5\'s own fix correctly does NOT widen this -- classifyInner itself never said SATISFIED');
  // r7 (owner decision): the PUBLIC reason now names the TRUE cause -- the family's own
  // terminal-identity refusal, not the generic document-has-pending-revisions (the pending
  // revisions are not why this op's target is unresolved).
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' }, 'the diagnosis stays on the evidence even though the public reason changed');
  assert.deepEqual(r.evidence.familyClassify, { state: 'FAIL_CLOSED', reason: 'rewrite-terminal-identity-insufficient-selector' });
});

// ---- r7 (owner decision on this card's own r6 question, option (A) + the owner's own addition):
// target-unresolved + family FAIL_CLOSED -> the gate returns the FAMILY's own named reason (this
// test, above); target-unresolved + family SATISFIED -> SATISFIED (r5, unaffected, re-verified
// below); every OTHER targetRevisionGate reason (target-carries-revision, revision-count-mismatch,
// revision-location-unresolved, revision-list-unavailable) is UNCHANGED -- this round is scoped
// STRICTLY to target-unresolved. -------------------------------------------------------------

test('r7 RED CONTROL: target-unresolved + family SATISFIED still reaches SATISFIED (r5\'s own fix, unaffected by this round\'s addition)', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'A clean paragraph BEFORE the write', kind: 'paragraph' }, text: CLEAN_BLOCK.text };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'SATISFIED', JSON.stringify(r.evidence));
});

test('r7 RED CONTROL: target-carries-revision (the target DOES resolve, and DOES carry the revision) is UNCHANGED -- the public reason stays document-has-pending-revisions, never swapped for a family reason', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'this round is scoped to target-unresolved only');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

test('r7 RED CONTROL: revision-location-unresolved (an unresolved PENDING REVISION, not an unresolved TARGET) is UNCHANGED -- the public reason stays document-has-pending-revisions', () => {
  const unresolvable = [chg('A', 'TextAdd', 'this-value-matches-no-run-anywhere', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const primary = primaryWith(unresolvable);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'this round is scoped to target-unresolved only');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'revision-location-unresolved', unresolvedCount: 1, unresolvedIndexes: [0] });
});

// ---- r8 (a LIVE finding -- ROUND_B's own regression under r7's passthrough): a selector naming
// (or sitting inside) a pending revision's own span never resolves through the normal block-text
// path either (it is a SPAN inside a paragraph, not that paragraph's own standalone text) -- so it
// ALSO landed on `target-unresolved`, and r7's own passthrough wrongly reported the family's
// generic terminal-identity reason instead of the TRUE cause (the pending revision). Fixed with a
// new `target-in-pending-change` diagnosis, checked BEFORE the family-reason passthrough fires. ---

test('r8 GREEN (the EXACT ROUND_B regression, reproduced): a selector naming a pending change\'s OWN span (not the whole paragraph\'s text) stays document-has-pending-revisions, named target-in-pending-change -- never the family\'s generic terminal-identity reason', () => {
  const primary = primaryWith(ONE_CHANGE);
  // 'INSERTED' is the pending change's own value -- a SPAN inside REVISION_BLOCK's text ('Keep
  // INSERTED end'), never that paragraph's own, standalone text -- so it does NOT resolve through
  // the normal block-text selector path either (the SAME shape as ROUND_B's DELETEME selector).
  const op = { intent: 'rewrite_paragraph', selector: { text: 'INSERTED' }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'the TRUE cause -- never the family\'s generic terminal-identity reason');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
});

test('r8 GREEN: a selector naming text that falls INSIDE a revision-carrying block (but is not the change\'s own value) is ALSO target-in-pending-change, never the family\'s reason', () => {
  const primary = primaryWith(ONE_CHANGE);
  // 'Keep' is a substring of REVISION_BLOCK's own text ('Keep INSERTED end'), but not the pending
  // change's own value -- the SECOND of the two conditions (falls inside a revision-carrying
  // block's text), not the first (matches the change's own value).
  const op = { intent: 'rewrite_paragraph', selector: { text: 'Keep' }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
});

test('r8 RED CONTROL: a selector that overlaps NEITHER a pending change\'s own value NOR a revision-carrying block\'s text still reaches the family\'s own named reason -- r7\'s own fix, unaffected by r8', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'this text does not exist anywhere in the document' }, text: 'x' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
});

// ---- r9 (a LIVE finding -- r8's own fix did NOT fire on the LIVE ROUND_B): read_text's own
// documented contract (GH #418) EXCLUDES an unambiguous tracked-DELETED/inserted-and-matched run
// from a block's own `text` -- a selector built from a FRESH read_text (as ROUND_B's own harness
// does) therefore carries the CLEANED text (the pending change's own span removed, surrounding
// whitespace collapsed), which is NOT a plain substring of this primary's own (uncleaned)
// `block.text` -- r8's own `indexOf` check never fires on it. OFFLINE HYPOTHESIS, not yet
// LIVE-confirmed (flagged on the card; the r9 diagnostics above are what would confirm or refute
// it on the NEXT live run): simulate the SAME removal before comparing. -------------------------

test('r9 GREEN (offline hypothesis for the LIVE ROUND_B non-fix): a selector carrying the block\'s text WITH the pending change\'s own span removed (simulating read_text\'s own GH #418 cleaning) is ALSO target-in-pending-change, never the family\'s reason', () => {
  const primary = primaryWith(ONE_CHANGE);
  // REVISION_BLOCK's own (uncleaned) text is 'Keep INSERTED end'; the pending change's own value
  // is 'INSERTED'. A read_text-cleaned view would be 'Keep end' (the span removed, the
  // surrounding single spaces collapsed by norm()) -- NOT a substring of the uncleaned text
  // ('Keep INSERTED end'.indexOf('Keep end') === -1), the exact gap r8's own check missed.
  const op = { intent: 'rewrite_paragraph', selector: { text: 'Keep end' }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions', 'the TRUE cause -- never the family\'s generic terminal-identity reason');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-in-pending-change' });
});

test('r9 RED CONTROL: a selector that is NOT the block\'s cleaned text (just some other, unrelated short text) still reaches the family\'s own named reason -- the simulated-removal check does not over-match', () => {
  const primary = primaryWith(ONE_CHANGE);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'Keep the end' }, text: 'x' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-unresolved' });
});

test('r2 RED CONTROL: a revision-count mismatch between the document-level count and the list\'s own row count names revision-count-mismatch with both numbers, never silently treated as clean', () => {
  // the two independent engine reads are made to DISAGREE directly (the trackChanges() fixture
  // helper above always ties them together, so this is built by hand, on purpose).
  const mismatched = { trackModeOn: false, pendingRevisionCount: 3, allChanges: [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)] };
  const primary = { blocks: [REVISION_BLOCK, CLEAN_BLOCK], document: { trackChanges: mismatched, protection: UNPROTECTED } };
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'revision-count-mismatch', listChangesCount: 1, pendingRevisionCount: 3 });
});

test('r2: diagnosePendingRevisionGate standalone, called where trackedChangesListOf itself cannot derive a list (document.trackChanges undefined) -- names revision-list-unavailable, not re-derivable from the (unreachable, via classify()\'s own precondition) all-false boolean alone', () => {
  const primary = { blocks: [REVISION_BLOCK, CLEAN_BLOCK], document: { protection: UNPROTECTED } };
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  assert.deepEqual(text.diagnosePendingRevisionGate(primary, op), { carries: null, reason: 'revision-list-unavailable' });
});

test('r2: rewriteTargetCarriesPendingRevision stays a thin boolean/null wrapper -- adapter.cjs\'s own direct call site and the pre-existing contract are both unaffected by the richer diagnosis', () => {
  const primary = primaryWith(ONE_CHANGE);
  const cleanOp = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'x' };
  const carriesOp = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'x' };
  const unresolvedOp = { intent: 'rewrite_paragraph', selector: { text: 'nope' }, text: 'x' };
  assert.equal(text.rewriteTargetCarriesPendingRevision(primary, cleanOp), false);
  assert.equal(text.rewriteTargetCarriesPendingRevision(primary, carriesOp), true);
  assert.equal(text.rewriteTargetCarriesPendingRevision(primary, unresolvedOp), null);
});

// ---- the #477-style preservation comparator: content signature, not id/count/position ---------

test('GREEN: pendingRevisionPreservationCheck passes when every pending revision\'s author/date/value survives, even if the engine renumbers them', () => {
  const beforeDoc = { trackChanges: trackChanges(ONE_CHANGE) };
  const before = { primary: { document: beforeDoc, blocks: [REVISION_BLOCK, CLEAN_BLOCK] } };
  // the SAME signature, a different (renumbered) authorSeq -- #477's own measured finding is
  // that raw position/count churns across a save; the signature must not.
  const afterChanges = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 7)];
  const after = { primary: { document: { trackChanges: trackChanges(afterChanges) }, blocks: [REVISION_BLOCK, para('A rewritten paragraph', [run('A rewritten paragraph', 0, 22)], 'P2')] } };
  const r = text.pendingRevisionPreservationCheck(before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL: pendingRevisionPreservationCheck fails when a pending revision\'s own author/date/value changed', () => {
  const before = { primary: { document: { trackChanges: trackChanges(ONE_CHANGE) }, blocks: [REVISION_BLOCK, CLEAN_BLOCK] } };
  // a DIFFERENT author on the same-looking change -- a real disturbance of the pending revision,
  // not a renumbering artifact.
  const disturbed = [chg('SOMEONE-ELSE', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const after = { primary: { document: { trackChanges: trackChanges(disturbed) }, blocks: [REVISION_BLOCK, CLEAN_BLOCK] } };
  const r = text.pendingRevisionPreservationCheck(before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'pending-revisions-changed');
});

test('GREEN (vacuous): pendingRevisionPreservationCheck passes trivially when there is nothing pending on the before document', () => {
  const before = { primary: { document: { trackChanges: trackChanges([]) }, blocks: [CLEAN_BLOCK] } };
  const after = { primary: { document: { trackChanges: trackChanges([]) }, blocks: [para('A rewritten paragraph', [], 'P2')] } };
  const r = text.pendingRevisionPreservationCheck(before, after);
  assert.equal(r.ok, true);
  assert.equal(r.evidence.reason, 'no-pending-revisions-to-preserve');
});

// ---- verifyPreservation's own wrapper: additive, never masks a core preservation failure ------

test('verifyPreservation ANDs the revision check onto whatever the core preservation result already was', () => {
  const before = { primary: { document: { trackChanges: trackChanges(ONE_CHANGE) }, blocks: [REVISION_BLOCK, CLEAN_BLOCK] } };
  const disturbed = [chg('SOMEONE-ELSE', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const after = { primary: { document: { trackChanges: trackChanges(disturbed) }, blocks: [REVISION_BLOCK, para('A rewritten paragraph', [run('A rewritten paragraph', 0, 22, {})], 'P2')] } };
  const op = { selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = text.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});
