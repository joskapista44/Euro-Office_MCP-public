'use strict';

/**
 * GH #472/#473 (Track Changes 5/10 + 6/10, cards 27608745 / c0906510): families/
 * track-changes-accept-all.cjs's own plan/classify/resolve/preDispatchCheck/lower/commandBody/
 * verify/wholeTaskChecks -- offline, no Bridge/DS needed (public Builder path, no identifier
 * resolution; see that file's own header comment for the U1 decision history, card comments
 * #ref/#ref, including why accept_all_changes and reject_all_changes share this ONE family
 * module). The accept_all_changes cases below are unchanged from #472; the reject_all_changes
 * cases at the bottom mirror them (the SAME pattern GH #471's reject_change tests already used,
 * appended to GH #470's own family test file rather than forking a new one).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-changes-accept-all.cjs');

/** a minimal primary with `n` pending changes -- content does not matter here (no identifier is
 * ever resolved by this family), only the COUNT (`allChanges.length`). */
function primaryWith(n) {
  const allChanges = Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author: 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: `v${i}` }));
  return { document: { trackChanges: { pendingRevisionCount: n, allChanges, textChanges: { TextAdd: [], TextRem: [] } } }, blocks: [] };
}

const UNREADABLE = { document: { trackChanges: undefined }, blocks: [] };

// ---- plan ---------------------------------------------------------------------------------------

test('plan: accept_all_changes { expectedCount } is accepted, PRIMITIVE_INTEGRAL', () => {
  const r = fam.plan({ intent: 'accept_all_changes', expectedCount: 3 }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'accept_all_changes', expectedCount: 3, preservationMode: 'PRIMITIVE_INTEGRAL' });
});

test('plan: a custom id and dependsOn pass through', () => {
  const r = fam.plan({ intent: 'accept_all_changes', id: 'my-step', expectedCount: 0, dependsOn: ['s0'] }, 1);
  assert.equal(r.ok, true);
  assert.equal(r.operation.id, 'my-step');
  assert.deepEqual(r.operation.dependsOn, ['s0']);
});

test('plan: refuses an unsupported field, named', () => {
  const r = fam.plan({ intent: 'accept_all_changes', expectedCount: 1, selector: { identifier: 'x' } }, 2);
  assert.equal(r.ok, false);
  assert.match(r.detail, /field-unsupported/);
});

test('plan: RED CONTROL -- refuses a missing / negative / non-integer expectedCount, named', () => {
  for (const bad of [undefined, -1, 1.5, '3', null]) {
    const r = fam.plan({ intent: 'accept_all_changes', expectedCount: bad }, 3);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /expectedCount/);
  }
});

test('plan: expectedCount: 0 is accepted (a caller asserting "no pending changes right now")', () => {
  const r = fam.plan({ intent: 'accept_all_changes', expectedCount: 0 }, 4);
  assert.equal(r.ok, true);
  assert.equal(r.operation.expectedCount, 0);
});

// ---- classify -------------------------------------------------------------------------------

test('classify: count === expectedCount (> 0) -> APPLY', () => {
  const r = fam.classify(primaryWith(3), { expectedCount: 3 });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.count, 3);
});

test('classify: RED CONTROL -- count !== expectedCount -> FAIL_CLOSED, named, before any dispatch', () => {
  const r = fam.classify(primaryWith(3), { expectedCount: 2 });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'docx-revision-accept-all-expected-count-mismatch');
  assert.equal(r.evidence.count, 3);
  assert.equal(r.evidence.expectedCount, 2);
});

test('classify: 0 pending -> SATISFIED, regardless of what expectedCount was originally sent (retry/idempotence)', () => {
  for (const expectedCount of [0, 1, 99]) {
    const r = fam.classify(primaryWith(0), { expectedCount });
    assert.equal(r.state, 'SATISFIED', `expectedCount=${expectedCount}`);
    assert.equal(r.evidence.count, 0);
  }
});

test('classify: tracked-changes state unreadable -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(UNREADABLE, { expectedCount: 1 });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'tracked-changes-unreadable');
});

// ---- resolve / preDispatchCheck -------------------------------------------------------------

test('resolve: a fresh matching count resolves the target', () => {
  const r = fam.resolve(primaryWith(2), {}, { operation: { intent: 'accept_all_changes', expectedCount: 2 } });
  assert.equal(r.ok, true);
  assert.deepEqual(r.target, { kind: 'tracked_changes_accept_all', count: 2 });
  assert.equal(r.ambiguity, null);
});

test('resolve: RED CONTROL -- a fresh count that no longer matches refuses, named (closes part of the classify-to-dispatch race window)', () => {
  const r = fam.resolve(primaryWith(1), {}, { operation: { intent: 'accept_all_changes', expectedCount: 2 } });
  assert.equal(r.ok, false);
  assert.equal(r.target, null);
  assert.equal(r.ambiguity, 'ACCEPT_ALL_CHANGES_EXPECTED_COUNT_MISMATCH');
  assert.equal(r.count, 1);
});

test('resolve: an unsupported intent / missing operation refuses INVALID_SELECTOR', () => {
  assert.equal(fam.resolve(primaryWith(1), {}, {}).ambiguity, 'INVALID_SELECTOR');
  assert.equal(fam.resolve(primaryWith(1), {}, { operation: { intent: 'accept_change' } }).ambiguity, 'INVALID_SELECTOR');
});

test('preDispatchCheck: ok only when the target kind and count match the operation', () => {
  const op = { intent: 'accept_all_changes', expectedCount: 2 };
  assert.deepEqual(fam.preDispatchCheck(op, { kind: 'tracked_changes_accept_all', count: 2 }), { ok: true });
  const bad = fam.preDispatchCheck(op, { kind: 'tracked_changes_accept_all', count: 3 });
  assert.equal(bad.ok, false);
  assert.equal(bad.dispatched, false);
});

// ---- lower / commandBody --------------------------------------------------------------------

test('lower: returns a callCommand with publicReceipt meta -- no Bridge, no runtime-gate field', () => {
  const r = fam.lower({ intent: 'accept_all_changes', expectedCount: 4 });
  assert.equal(r.kind, 'callCommand');
  assert.deepEqual(r.meta, { family: 'track-changes-accept-all', action: 'accept', expectedCount: 4, publicReceipt: true });
  assert.equal(typeof r.body, 'string');
  assert.doesNotMatch(r.body, /__eoGh470RevisionWrite|bridge\.write|Bridge/);
});

test('commandBody: the generated script re-counts via GetReviewReport BEFORE calling AcceptAllRevisionChanges, and the expectedCount it closes over is the one requested', () => {
  const body = fam.commandBody(7);
  assert.match(body, /GetReviewReport/);
  assert.match(body, /AcceptAllRevisionChanges/);
  assert.match(body, /\bexpected-count-mismatch\b/);
  // the recount-before-call ORDER, not just presence: the mismatch-refusal return must textually
  // precede the engine call, so a bad count never reaches it
  assert.ok(body.indexOf('expected-count-mismatch') < body.indexOf('AcceptAllRevisionChanges'), 'mismatch check must precede the engine call');
  assert.match(body, /\b7\b/);
});

// ---- verify -------------------------------------------------------------------------------------

test('verifyPrimitive: ok when the after-list is empty', () => {
  const r = fam.verifyPrimitive({ expectedCount: 2 }, { primary: primaryWith(2) }, { primary: primaryWith(0) });
  assert.equal(r.ok, true);
  assert.deepEqual(r.evidence, { beforeCount: 2, afterCount: 0, expectedCount: 2 });
});

// GH #479 U11.1b-9: a readable NON-ZERO in-session after-read is no longer a failure of the accept -- it is the same lagging read U6 measured for reject, so the DEFINITIVE check is deferred to a fresh session
// (docx-gh479-u11.1b9-accept-all-fresh-session-verify.test.cjs). The in-session count is carried as `inSessionAfterCount`, never as a proof of success.
test('verifyPrimitive: a pending change remaining in the IN-SESSION after-read defers to the fresh session (U11.1b-9) -- ok:true, named, never claimed as accepted', () => {
  const r = fam.verifyPrimitive({ expectedCount: 2 }, { primary: primaryWith(2) }, { primary: primaryWith(1) });
  assert.equal(r.ok, true);
  assert.equal(r.evidence.inSessionAfterCount, 1);
  assert.equal(r.evidence.verifiedBy, 'fresh-session-pending');
  assert.equal('afterCount' in r.evidence, false, 'the lagging count is NOT reported as the after-state');
});

test('verifyPrimitive: before/after unreadable refuses named, never guessed', () => {
  const r1 = fam.verifyPrimitive({ expectedCount: 1 }, { primary: UNREADABLE }, { primary: primaryWith(0) });
  assert.equal(r1.ok, false);
  assert.equal(r1.evidence.reason, 'before-tracked-changes-unreadable');
  const r2 = fam.verifyPrimitive({ expectedCount: 1 }, { primary: primaryWith(1) }, { primary: UNREADABLE });
  assert.equal(r2.ok, false);
  assert.equal(r2.evidence.reason, 'after-tracked-changes-unreadable');
});

test('verifyPreservation: PRIMITIVE_INTEGRAL -- reuses verifyPrimitive\'s own evidence, same placement as the sibling family', () => {
  const before = { primary: primaryWith(2) };
  const after = { primary: primaryWith(0) };
  assert.deepEqual(fam.verifyPreservation({ expectedCount: 2 }, before, after), fam.verifyPrimitive({ expectedCount: 2 }, before, after));
});

// ---- wholeTaskChecks / producedText -----------------------------------------------------------

test('wholeTaskChecks: ok when the final state has 0 pending changes', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', expectedCount: 2 }, { primary: primaryWith(0) });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
});

test('wholeTaskChecks: a pending change in the final in-session read is a named, deferred check (U11.1b-9: the fresh session decides); an UNREADABLE final read still fails', () => {
  const dirty = fam.wholeTaskChecks({ id: 's0', expectedCount: 2 }, { primary: primaryWith(1) });
  assert.equal(dirty[0].ok, true); assert.match(dirty[0].name, /fresh-session verify decides/);
  assert.equal(fam.wholeTaskChecks({ id: 's0', expectedCount: 2 }, { primary: UNREADABLE })[0].ok, false);
});

test('producedText: null -- the target is a count, not text', () => {
  assert.equal(fam.producedText(), null);
});

// ---- INTENTS ------------------------------------------------------------------------------------

test('INTENTS is exactly [accept_all_changes, reject_all_changes] -- a SEPARATE, action-parameterized family from the sibling\'s SUPPORTED_INTENTS', () => {
  assert.deepEqual([...fam.INTENTS], ['accept_all_changes', 'reject_all_changes']);
});

test('actionOf: accept_all_changes -> accept, reject_all_changes -> reject', () => {
  assert.equal(fam.actionOf({ intent: 'accept_all_changes' }), 'accept');
  assert.equal(fam.actionOf({ intent: 'reject_all_changes' }), 'reject');
});

// ---- GH #473 (Track Changes 6/10, internal tracker, mirror of #472): reject_all_changes, the SAME
// family module, action-parameterized. Mirrors every accept_all_changes case above exactly.

test('plan: reject_all_changes { expectedCount } is accepted, PRIMITIVE_INTEGRAL', () => {
  const r = fam.plan({ intent: 'reject_all_changes', expectedCount: 3 }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'reject_all_changes', expectedCount: 3, preservationMode: 'PRIMITIVE_INTEGRAL' });
});

test('plan: RED CONTROL -- refuses a missing/negative/non-integer expectedCount for reject_all_changes too, named', () => {
  for (const bad of [undefined, -1, 1.5, '3', null]) {
    const r = fam.plan({ intent: 'reject_all_changes', expectedCount: bad }, 3);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /expectedCount/);
  }
});

test('classify: count === expectedCount (> 0) -> APPLY, for reject_all_changes', () => {
  const r = fam.classify(primaryWith(3), { intent: 'reject_all_changes', expectedCount: 3 });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.count, 3);
});

test('classify: RED CONTROL -- count !== expectedCount -> FAIL_CLOSED, reject-scoped reason, before any dispatch', () => {
  const r = fam.classify(primaryWith(3), { intent: 'reject_all_changes', expectedCount: 2 });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'docx-revision-reject-all-expected-count-mismatch');
  assert.equal(r.evidence.count, 3);
  assert.equal(r.evidence.expectedCount, 2);
});

test('classify: RED CONTROL -- the SAME mismatch for accept_all_changes still names the accept-scoped reason, never reject- (no cross-action leakage)', () => {
  const r = fam.classify(primaryWith(3), { intent: 'accept_all_changes', expectedCount: 2 });
  assert.equal(r.evidence.reason, 'docx-revision-accept-all-expected-count-mismatch');
});

test('classify: 0 pending -> SATISFIED for reject_all_changes too, regardless of expectedCount (retry/idempotence)', () => {
  for (const expectedCount of [0, 1, 99]) {
    const r = fam.classify(primaryWith(0), { intent: 'reject_all_changes', expectedCount });
    assert.equal(r.state, 'SATISFIED', `expectedCount=${expectedCount}`);
    assert.equal(r.evidence.count, 0);
  }
});

test('resolve: a fresh matching count resolves the reject_all_changes target, kind scoped to reject', () => {
  const r = fam.resolve(primaryWith(2), {}, { operation: { intent: 'reject_all_changes', expectedCount: 2 } });
  assert.equal(r.ok, true);
  assert.deepEqual(r.target, { kind: 'tracked_changes_reject_all', count: 2 });
  assert.equal(r.ambiguity, null);
});

test('resolve: RED CONTROL -- a fresh count that no longer matches refuses, reject-scoped ambiguity', () => {
  const r = fam.resolve(primaryWith(1), {}, { operation: { intent: 'reject_all_changes', expectedCount: 2 } });
  assert.equal(r.ok, false);
  assert.equal(r.target, null);
  assert.equal(r.ambiguity, 'REJECT_ALL_CHANGES_EXPECTED_COUNT_MISMATCH');
  assert.equal(r.count, 1);
});

test('preDispatchCheck: ok only when the reject_all_changes target kind and count match the operation', () => {
  const op = { intent: 'reject_all_changes', expectedCount: 2 };
  assert.deepEqual(fam.preDispatchCheck(op, { kind: 'tracked_changes_reject_all', count: 2 }), { ok: true });
  const bad = fam.preDispatchCheck(op, { kind: 'tracked_changes_reject_all', count: 3 });
  assert.equal(bad.ok, false);
  assert.equal(bad.dispatched, false);
  // a stale accept_all target kind must not satisfy a reject_all operation either
  const wrongKind = fam.preDispatchCheck(op, { kind: 'tracked_changes_accept_all', count: 2 });
  assert.equal(wrongKind.ok, false);
});

test('lower: reject_all_changes returns a callCommand with action: reject in meta -- no Bridge, no runtime-gate field', () => {
  const r = fam.lower({ intent: 'reject_all_changes', expectedCount: 4 });
  assert.equal(r.kind, 'callCommand');
  assert.deepEqual(r.meta, { family: 'track-changes-accept-all', action: 'reject', expectedCount: 4, publicReceipt: true });
  assert.equal(typeof r.body, 'string');
  assert.doesNotMatch(r.body, /__eoGh470RevisionWrite|bridge\.write|Bridge/);
});

test('commandBody: action "reject" calls RejectAllRevisionChanges (never AcceptAllRevisionChanges), re-counts via GetReviewReport BEFORE the engine call, in order', () => {
  const body = fam.commandBody(7, 'reject');
  assert.match(body, /GetReviewReport/);
  assert.match(body, /RejectAllRevisionChanges/);
  assert.doesNotMatch(body, /AcceptAllRevisionChanges/);
  assert.match(body, /\breject-all-threw\b/);
  assert.match(body, /\breject-all-refused\b/);
  assert.match(body, /\bexpected-count-mismatch\b/);
  assert.ok(body.indexOf('expected-count-mismatch') < body.indexOf('RejectAllRevisionChanges'), 'mismatch check must precede the engine call');
  assert.match(body, /\b7\b/);
});

test('commandBody: default action (no second argument) is still "accept" -- the accept_all_changes call shape is unaffected by this card\'s change', () => {
  const body = fam.commandBody(7);
  assert.match(body, /AcceptAllRevisionChanges/);
  assert.doesNotMatch(body, /RejectAllRevisionChanges/);
});

test('verifyPrimitive/verifyPreservation: accept_all_changes UNCHANGED -- the after-list empty, same evidence shape as before this card', () => {
  const op = { intent: 'accept_all_changes', expectedCount: 2 };
  const before = { primary: primaryWith(2) };
  const after = { primary: primaryWith(0) };
  const r = fam.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true);
  assert.deepEqual(r.evidence, { beforeCount: 2, afterCount: 0, expectedCount: 2 });
  assert.deepEqual(fam.verifyPreservation(op, before, after), r);
});

// GH #479 U6 (owner-approved plan #ref, four conditions #ref, LIVE finding #ref/#ref):
// reject_all_changes's own in-session after-read is known-stale right after a genuinely
// successful dispatch -- verifyPrimitive must NOT consult it (condition 3: `afterCount`/
// `inSessionCount` absent, never a misleading 0 or a wrongly-failing non-zero), and must still
// report ok:true (the dispatch's own re-count-then-call already proved success). RED under the
// pre-card behaviour: the after-read below shows a STALE, non-zero count (2, not 0) -- the OLD
// code would have reported ok:false on a dispatch that actually succeeded.
test('verifyPrimitive/verifyPreservation: reject_all_changes defers to the fresh session -- ok:true, NO afterCount/inSessionCount, even when the in-session after-read is stale (non-zero)', () => {
  const op = { intent: 'reject_all_changes', expectedCount: 2 };
  const before = { primary: primaryWith(2) };
  const staleAfter = { primary: primaryWith(2) }; // the LIVE finding's own shape: still 2, not 0
  const r = fam.verifyPrimitive(op, before, staleAfter);
  assert.equal(r.ok, true);
  assert.deepEqual(r.evidence, { beforeCount: 2, expectedCount: 2, verifiedBy: 'fresh-session-pending' });
  assert.equal('afterCount' in r.evidence, false);
  assert.equal('inSessionCount' in r.evidence, false);
  assert.deepEqual(fam.verifyPreservation(op, before, staleAfter), r);
});

test('wholeTaskChecks: accept_all_changes -- a 0 final in-session count is the plain check (unchanged); a non-zero one is deferred to the fresh session (U11.1b-9); unreadable fails', () => {
  const acceptChecksClean = fam.wholeTaskChecks({ id: 's0', intent: 'accept_all_changes', expectedCount: 2 }, { primary: primaryWith(0) });
  assert.equal(acceptChecksClean[0].ok, true);
  assert.match(acceptChecksClean[0].name, /accepted/);
  const acceptChecksDirty = fam.wholeTaskChecks({ id: 's0', intent: 'accept_all_changes', expectedCount: 2 }, { primary: primaryWith(2) });
  assert.equal(acceptChecksDirty[0].ok, true); assert.match(acceptChecksDirty[0].name, /fresh-session verify decides/);
  assert.equal(fam.wholeTaskChecks({ id: 's0', intent: 'accept_all_changes', expectedCount: 2 }, { primary: UNREADABLE })[0].ok, false);
});

// GH #479 U6: reject_all_changes's own L2 check must not fail the whole task on the SAME
// known-stale in-session read verifyPrimitive's own test above names -- an always-true,
// named-deferred check (the SAME shape adapter.cjs's own toc-identifiability-after-task check
// already uses), proven here by feeding it a finalObservation that STILL shows the stale,
// non-zero count: the check stays ok:true regardless.
test('wholeTaskChecks: reject_all_changes always reports ok:true, named "fresh-session verify pending" -- even when the final in-session read is stale (non-zero)', () => {
  const rejectChecks = fam.wholeTaskChecks({ id: 's0', intent: 'reject_all_changes', expectedCount: 2 }, { primary: primaryWith(2) });
  assert.equal(rejectChecks.length, 1);
  assert.equal(rejectChecks[0].ok, true);
  assert.match(rejectChecks[0].name, /rejected/);
  assert.match(rejectChecks[0].name, /fresh-session verify pending/);
});
