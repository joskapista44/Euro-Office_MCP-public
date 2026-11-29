'use strict';

/**
 * GH #470 (Track Changes 3/10): families/track-changes-accept.cjs's own plan/classify/resolve/
 * preDispatchCheck/lower/verify -- offline, no Bridge/DS needed (the family's identifier
 * resolution reuses inventory.cjs's trackedChangesListOf directly on synthetic primaries).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-changes-accept.cjs');
const { trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');

const ROW_A = Object.freeze({ type: 'insertion', author: 'ReviewerA', date: '2026-01-01', reviewedElement: 'p1', value: ' tracked-added' });
const ROW_B = Object.freeze({ type: 'deletion', author: 'ReviewerA', date: '2026-01-02', reviewedElement: 'p1', value: 'DELETEME' });

/** the identifier is DERIVED from a within-(author,paragraph) sequence counter
 * (inventory.cjs's own trackedChangesListOf) -- it depends on which OTHER rows share that
 * (author, blockIndex) with it, so it is never hand-computed here: read it back from the SAME
 * primary the test actually exercises, by matching on the row's own content fields. */
function idOf(primary, row) {
  const list = trackedChangesListOf(primary.document, primary.blocks);
  const hit = list.changes.find(c => c.type === row.type && c.value === row.value && c.date === row.date && c.reviewedElement === row.reviewedElement && c.author === row.author);
  assert.ok(hit && hit.identifier, `identifier for ${JSON.stringify(row)}`);
  return hit.identifier;
}

/** a minimal primary whose document.trackChanges.allChanges matches what trackedChangesListOf
 * expects, and whose blocks carry the SAME engineInternalId -- just enough for changeTarget()'s
 * own trackedChangesListOf(primary.document, primary.blocks) call to resolve ROW_A/ROW_B. */
function primaryWith(rows, { internalGate = {} } = {}) {
  const allChanges = rows.map((r, i) => ({ type: r.type === 'insertion' ? 'TextAdd' : 'TextRem', author: r.author, authorSeq: i, date: r.date, reviewedElement: r.reviewedElement, value: r.value }));
  // trackChangesContextOf's own addValueCount/remValueCount come from tc.textChanges.TextAdd/
  // TextRem (field name `text`), a SEPARATE structure from allChanges (field name `value`) -- both
  // must carry the same values for locateChangeBlock's uniqueness check to see a count of 1.
  const textChanges = {
    TextAdd: rows.filter(r => r.type === 'insertion').map(r => ({ author: r.author, text: r.value })),
    TextRem: rows.filter(r => r.type === 'deletion').map(r => ({ author: r.author, text: r.value })),
  };
  return {
    document: { trackChanges: { pendingRevisionCount: rows.length, allChanges, textChanges } },
    blocks: [{ kind: 'paragraph', text: 'x', engineInternalId: 'eid-1', runs: rows.map(r => ({ text: r.value })) }],
    internalGate,
  };
}

test('plan: valid selector', () => {
  const r = fam.plan({ intent: 'accept_change', selector: { identifier: 'abc123' } }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation.selector, { identifier: 'abc123' });
  assert.equal(r.operation.intent, 'accept_change');
});

test('plan: rejects a missing/blank/wrong-shaped selector', () => {
  for (const sel of [undefined, {}, { identifier: '' }, { identifier: 5 }, { identifier: 'x', extra: 1 }]) {
    const r = fam.plan({ intent: 'accept_change', selector: sel }, 0);
    assert.equal(r.ok, false, JSON.stringify(sel));
  }
});

test('plan: rejects an unsupported field', () => {
  const r = fam.plan({ intent: 'accept_change', selector: { identifier: 'abc' }, bogus: 1 }, 0);
  assert.equal(r.ok, false);
});

test('classify: refuses by name when the Bridge is not proven on this runtime (the default today)', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: false } });
  const idA = idOf(primary, ROW_A);
  const r = fam.classify(primary, { selector: { identifier: idA } });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
});

test('classify: on the (future) proven runtime, resolves and APPLYs for a unique identifier', () => {
  const primary = primaryWith([ROW_A, ROW_B], { internalGate: { revisionAcceptBridge: true } });
  const idA = idOf(primary, ROW_A);
  const r = fam.classify(primary, { selector: { identifier: idA } });
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
  assert.equal(r.evidence.identifier, idA);
  assert.equal(r.evidence.type, 'insertion');
  assert.equal(r.evidence.author, 'ReviewerA');
});

test('classify: a never-issued identifier refuses target-not-found, even with the Bridge proven', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const r = fam.classify(primary, { selector: { identifier: 'zzz-no-such-id' } });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'accept-change-target-not-found');
});

// GH #470 v12 (card comment #ref, zero LIVE finding on the the production host rev8-candidate; decision
// proposal condition (a)): the product no longer sends reviewedElement to the Bridge, so the
// Bridge's own match narrows to author+type+value+date. reviewedElementRequired() is the family's
// own pre-dispatch check for that narrower quartet colliding across TWO pending changes.
test('reviewedElementRequired: two changes sharing author+type+value+date (different reviewedElement) collide', () => {
  const target = { author: 'ReviewerA', type: 'insertion', value: ' tracked-added', date: '2026-01-01', reviewedElement: 'p1' };
  const sibling = { author: 'ReviewerA', type: 'insertion', value: ' tracked-added', date: '2026-01-01', reviewedElement: 'p2' };
  const list = { changes: [target, sibling] };
  assert.equal(fam.reviewedElementRequired(list, target), true);
});

test('reviewedElementRequired: RED CONTROL -- a differing date does not collide (date is still sent to the Bridge)', () => {
  const target = { author: 'ReviewerA', type: 'insertion', value: ' tracked-added', date: '2026-01-01', reviewedElement: 'p1' };
  const sibling = { author: 'ReviewerA', type: 'insertion', value: ' tracked-added', date: '2026-01-02', reviewedElement: 'p2' };
  const list = { changes: [target, sibling] };
  assert.equal(fam.reviewedElementRequired(list, target), false);
});

test('reviewedElementRequired: RED CONTROL -- a differing author/type/value does not collide', () => {
  const target = { author: 'ReviewerA', type: 'insertion', value: ' tracked-added', date: '2026-01-01', reviewedElement: 'p1' };
  const otherAuthor = { ...target, reviewedElement: 'p2', author: 'ReviewerB' };
  const otherType = { ...target, reviewedElement: 'p2', type: 'deletion' };
  const otherValue = { ...target, reviewedElement: 'p2', value: 'different' };
  for (const sibling of [otherAuthor, otherType, otherValue]) {
    assert.equal(fam.reviewedElementRequired({ changes: [target, sibling] }, target), false, JSON.stringify(sibling));
  }
});

test('reviewedElementRequired: a sole pending change never collides with itself', () => {
  const target = { author: 'ReviewerA', type: 'insertion', value: ' tracked-added', date: '2026-01-01', reviewedElement: 'p1' };
  assert.equal(fam.reviewedElementRequired({ changes: [target] }, target), false);
});

// Whether this guard is REACHABLE through the real #469 resolver today is a separate question from
// whether the guard itself is correct (proven above): inventory.cjs's own trackedChangesListOf
// requires a resolved row's `value` text to be GLOBALLY UNIQUE across every run in the document
// (locateChangeBlock's runTextCount check) before it assigns an identifier at all -- so two
// DIFFERENT paragraphs can never both carry the exact same tracked-change text and both resolve.
// This test proves that invariant directly (not assumed): two insertions, SAME author/value/date,
// different paragraphs -- NEITHER gets an identifier, both unresolved, 'ambiguous-or-absent-value-
// match'. The quartet collision reviewedElementRequired() guards against therefore cannot occur
// via this engine's current resolver; the guard is defense-in-depth against a future change to
// that invariant, not a scenario reachable today.
test('invariant: #469\'s own value-uniqueness rule already prevents two resolved rows from ever sharing a quartet', () => {
  const rows = [
    { type: 'insertion', author: 'ReviewerA', date: '2026-01-01', reviewedElement: 'p1', value: ' tracked-added' },
    { type: 'insertion', author: 'ReviewerA', date: '2026-01-01', reviewedElement: 'p2', value: ' tracked-added' },
  ];
  const allChanges = rows.map((r, i) => ({ type: 'TextAdd', author: r.author, authorSeq: i, date: r.date, reviewedElement: r.reviewedElement, value: r.value }));
  const textChanges = { TextAdd: rows.map(r => ({ author: r.author, text: r.value })), TextRem: [] };
  const primary = {
    document: { trackChanges: { pendingRevisionCount: rows.length, allChanges, textChanges } },
    // TWO distinct paragraph blocks, each carrying ONE of the colliding runs -- NOT one block
    // carrying both (the point is the SAME text appearing in two DIFFERENT paragraphs).
    blocks: [
      { kind: 'paragraph', text: 'x', engineInternalId: 'eid-1', runs: [{ text: rows[0].value }] },
      { kind: 'paragraph', text: 'y', engineInternalId: 'eid-2', runs: [{ text: rows[1].value }] },
    ],
    internalGate: { revisionAcceptBridge: true },
  };
  const list = trackedChangesListOf(primary.document, primary.blocks);
  assert.equal(list.changes.length, 2);
  for (const c of list.changes) {
    assert.equal(c.identifier, null, JSON.stringify(c));
    assert.equal(c.unresolvedReason, 'ambiguous-or-absent-value-match', JSON.stringify(c));
  }
});

test('resolve/preDispatchCheck: round-trip to a resolvable target', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const idA = idOf(primary, ROW_A);
  const op = { intent: 'accept_change', selector: { identifier: idA } };
  const r = fam.resolve(primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.kind, 'tracked_change_accept');
  assert.equal(fam.preDispatchCheck(op, r.target).ok, true);
});

test('resolve: not-found maps to a named TARGET_NOT_FOUND-style ambiguity string', () => {
  const primary = primaryWith([ROW_A], { internalGate: {} });
  const op = { intent: 'accept_change', selector: { identifier: 'nope' } };
  const r = fam.resolve(primary, op.selector, { operation: op });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'ACCEPT_CHANGE_TARGET_NOT_FOUND');
});

test('lower: the meta sent to the Bridge maps the #469 mapped type back to the raw engine Type string', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const idA = idOf(primary, ROW_A);
  const op = { intent: 'accept_change', selector: { identifier: idA } };
  const target = fam.resolve(primary, op.selector, { operation: op }).target;
  const cmd = fam.lower(op, target);
  assert.equal(cmd.kind, 'callCommand');
  assert.equal(cmd.meta.action, 'accept');
  assert.equal(cmd.meta.type, 'TextAdd', 'insertion -> TextAdd, never the mapped kind itself');
  assert.equal(cmd.meta.author, 'ReviewerA');
  assert.equal(cmd.meta.value, ' tracked-added');
  assert.equal(cmd.meta.bridgeRevisionSingleWrite, true);
  assert.match(cmd.body, /__eoGh470RevisionWrite/);
});

test('lower: a deletion row maps to TextRem', () => {
  const primary = primaryWith([ROW_B], { internalGate: { revisionAcceptBridge: true } });
  const idB = idOf(primary, ROW_B);
  const op = { intent: 'accept_change', selector: { identifier: idB } };
  const target = fam.resolve(primary, op.selector, { operation: op }).target;
  const cmd = fam.lower(op, target);
  assert.equal(cmd.meta.type, 'TextRem');
});

test('verifyPrimitive/verifyPreservation: the accepted identifier is gone, every other row is byte-identical', () => {
  const beforePrimary = primaryWith([ROW_A, ROW_B]);
  const idA = idOf(beforePrimary, ROW_A);
  const op = { selector: { identifier: idA } };
  const before = { primary: beforePrimary };
  const after = { primary: primaryWith([ROW_B]) }; // ROW_A accepted -- gone; ROW_B untouched
  const r1 = fam.verifyPrimitive(op, before, after);
  assert.equal(r1.ok, true, JSON.stringify(r1));
  const r2 = fam.verifyPreservation(op, before, after);
  assert.equal(r2.ok, true, JSON.stringify(r2));
});

test('verifyPrimitive: FAILS if the target identifier is still present after the write', () => {
  const beforePrimary = primaryWith([ROW_A, ROW_B]);
  const idA = idOf(beforePrimary, ROW_A);
  const op = { selector: { identifier: idA } };
  const before = { primary: beforePrimary };
  const after = { primary: primaryWith([ROW_A, ROW_B]) }; // nothing changed -- write not observed
  const r = fam.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.stillThere, true);
});

test('wholeTaskChecks: passes once the identifier is gone from the final observation', () => {
  const idA = idOf(primaryWith([ROW_A, ROW_B]), ROW_A);
  const op = { id: 's0', selector: { identifier: idA } };
  const finalObservation = { primary: primaryWith([ROW_B]) };
  const checks = fam.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
});

test('producedText: accept_change never names text a later step can refer to', () => {
  assert.equal(fam.producedText(), null);
});

// GH #471 (Track Changes 4/10, review): reject_change on the SAME family --
// actionOf/SUPPORTED_INTENTS/plan/classify/resolve/lower/wholeTaskChecks, mirroring the
// accept_change coverage above. Each reject-side assertion is ALSO its own RED CONTROL for
// actionOf: if actionOf ever regressed to always returning 'accept' (e.g. a careless edit
// dropping the op.intent check), these tests would fail on the exact string they assert
// ('reject', 'reject-change-...') -- there is no separate mock needed to prove that.

test('actionOf: accept_change -> accept, reject_change -> reject', () => {
  assert.equal(fam.actionOf({ intent: 'accept_change' }), 'accept');
  assert.equal(fam.actionOf({ intent: 'reject_change' }), 'reject');
});

test('SUPPORTED_INTENTS: exactly the two intents this family serves', () => {
  assert.deepEqual([...fam.SUPPORTED_INTENTS].sort(), ['accept_change', 'reject_change']);
});

test('plan: a reject_change step keeps its own intent (never silently normalised to accept_change)', () => {
  const r = fam.plan({ intent: 'reject_change', selector: { identifier: 'abc123' } }, 0);
  assert.equal(r.ok, true);
  assert.equal(r.operation.intent, 'reject_change');
  assert.deepEqual(r.operation.selector, { identifier: 'abc123' });
});

test('plan: an unsupported field on a reject_change step names reject_change, not accept_change, in the refusal', () => {
  const r = fam.plan({ intent: 'reject_change', selector: { identifier: 'abc' }, bogus: 1 }, 0);
  assert.equal(r.ok, false);
  assert.match(r.detail, /\(reject_change\)\.bogus/);
});

test('classify: a reject_change refusal is scoped reject-change-target-not-found, never accept-change-...', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const r = fam.classify(primary, { intent: 'reject_change', selector: { identifier: 'zzz-no-such-id' } });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'reject-change-target-not-found');
});

// GH #471 U3 point 7 (zero LIVE finding on prod /7, card comment #ref): the RUNTIME-GATE
// reason (classify()'s own FIRST check, before changeTarget() ever runs) must be action-scoped
// too -- a reject_change receipt on an unproven runtime previously named itself
// 'docx-revision-accept-bridge-write-runtime-not-proven', claiming to be about an accept. RED
// CONTROL: without actionScopedReason() wrapping this literal, the reject-side assertion below
// would see the accept-scoped string instead and fail (verified live against the pre-fix code,
// not assumed).
test('classify: the runtime-not-proven reason is scoped to reject_change too, never the accept-scoped string', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: false } });
  const idA = idOf(primary, ROW_A);
  const r = fam.classify(primary, { intent: 'reject_change', selector: { identifier: idA } });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'docx-revision-reject-bridge-write-runtime-not-proven');
});

test('classify: RED CONTROL -- accept_change on the SAME unproven runtime still names the accept-scoped reason, unchanged', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: false } });
  const idA = idOf(primary, ROW_A);
  const r = fam.classify(primary, { intent: 'accept_change', selector: { identifier: idA } });
  assert.equal(r.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
});

test('classify: RED CONTROL -- the SAME never-issued identifier on accept_change still names accept-change-target-not-found (unchanged, no cross-action leakage)', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const r = fam.classify(primary, { intent: 'accept_change', selector: { identifier: 'zzz-no-such-id' } });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'accept-change-target-not-found');
});

test('classify: reject_change resolves and APPLYs for a unique identifier, same as accept_change', () => {
  const primary = primaryWith([ROW_A, ROW_B], { internalGate: { revisionAcceptBridge: true } });
  const idA = idOf(primary, ROW_A);
  const r = fam.classify(primary, { intent: 'reject_change', selector: { identifier: idA } });
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
  assert.equal(r.evidence.identifier, idA);
});

test('resolve: reject_change is in SUPPORTED_INTENTS, so an invalid-op guard that only checked accept_change before would have wrongly refused it', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const idA = idOf(primary, ROW_A);
  const op = { intent: 'reject_change', selector: { identifier: idA } };
  const r = fam.resolve(primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.kind, 'tracked_change_accept');
});

test('resolve: reject_change not-found maps to REJECT_CHANGE_TARGET_NOT_FOUND, not the accept-scoped string', () => {
  const primary = primaryWith([ROW_A], { internalGate: {} });
  const op = { intent: 'reject_change', selector: { identifier: 'nope' } };
  const r = fam.resolve(primary, op.selector, { operation: op });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'REJECT_CHANGE_TARGET_NOT_FOUND');
});

test('preDispatchCheck: an unresolved reject_change names reject-change-target-unresolved, not accept-', () => {
  const op = { intent: 'reject_change', selector: { identifier: 'abc' } };
  const r = fam.preDispatchCheck(op, null);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'reject-change-target-unresolved');
});

test('lower: reject_change sends action:"reject" to the Bridge -- accept_change (above) sends "accept"', () => {
  const primary = primaryWith([ROW_A], { internalGate: { revisionAcceptBridge: true } });
  const idA = idOf(primary, ROW_A);
  const op = { intent: 'reject_change', selector: { identifier: idA } };
  const target = fam.resolve(primary, op.selector, { operation: op }).target;
  const cmd = fam.lower(op, target);
  assert.equal(cmd.meta.action, 'reject');
  assert.equal(cmd.meta.type, 'TextAdd');
  assert.equal(cmd.meta.value, ' tracked-added');
});

test('wholeTaskChecks: a rejected identifier reports "rejected" in its message and passes, same gone-check as accept', () => {
  const idA = idOf(primaryWith([ROW_A, ROW_B]), ROW_A);
  const op = { id: 's0', intent: 'reject_change', selector: { identifier: idA } };
  const finalObservation = { primary: primaryWith([ROW_B]) };
  const checks = fam.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.match(checks[0].name, /is rejected \(no longer pending\)/);
  assert.equal(checks[0].ok, true);
});

test('wholeTaskChecks: RED CONTROL -- an accept_change op still says "accepted", never "rejected"', () => {
  const idA = idOf(primaryWith([ROW_A, ROW_B]), ROW_A);
  const op = { id: 's0', intent: 'accept_change', selector: { identifier: idA } };
  const finalObservation = { primary: primaryWith([ROW_B]) };
  const checks = fam.wholeTaskChecks(op, finalObservation);
  assert.match(checks[0].name, /is accepted \(no longer pending\)/);
});

test('producedText: reject_change also names no text a later step can refer to', () => {
  assert.equal(fam.producedText(), null);
});
