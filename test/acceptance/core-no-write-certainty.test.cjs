'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { classifyDispatchAttempt } = require('../../src/core/execution/uncertainty.cjs');
const { OPERATION_STATUS, VERIFICATION, UNCERTAINTY_REASON } = require('../../src/core/execution/result.cjs');
const { VERDICT } = require('../../src/core/verification/layers.cjs');

/**
 * NAMED-NO-WRITE CERTAINTY (an owner-authorized core decision): classifyDispatchAttempt's own
 * pure-function behavior, direct unit tests -- no fake session/adapter, matching the SAME
 * granularity the function itself is written at (uncertainty.cjs's own header comment).
 *
 * The decision's own four cases, verbatim:
 *   (1) no-write reason, listed  + verify proves BEFORE-state (unchanged)       -> FAILED, CERTAIN_NONE
 *   (2) no-write reason, listed  + verify does NOT prove unchanged (differs)    -> DISPATCHED_OUTCOME_UNKNOWN
 *   (3) a reason NOT in the family's own list                                   -> DISPATCHED_OUTCOME_UNKNOWN
 *   (4) a "...-rolled-back" shaped reason (never a member of any family's list, by construction) -> DISPATCHED_OUTCOME_UNKNOWN
 *
 * Every case shares the SAME base input (a dispatch that reached the driver: generation
 * advanced, ok:true, not partiallyApplied) -- only `dispatchResult.reason`, `noWriteReasons` and
 * `verification` vary, so a green case can be contrasted against its own negative control by
 * changing exactly one input.
 */

const NO_WRITE_REASONS = Object.freeze(['example-family-live-no-write-reason', 'example-family-live-other-no-write-reason']);

/** orchestrate.cjs's own L1 envelope (runHook's `{ ...out, ...context }` spread): `.evidence` is
 * `{ ok, evidence, operationId }`, where the INNER `evidence` is the family's own verifyPrimitive()
 * return. A family's `unchanged` flag therefore lives at `verification.evidence.evidence.unchanged`
 * -- this helper builds that real shape so a mock here can never silently drift from it. */
function verificationOf(verdict, familyEvidence) {
  return { verdict, evidence: { ok: verdict === VERDICT.PASS, evidence: familyEvidence, operationId: 'probe' } };
}

function baseInput(overrides = {}) {
  return {
    generationBefore: 1,
    generationAfter: 2, // the generation DID advance -- the driver was called
    dispatchResult: { ok: true, reason: 'example-family-live-no-write-reason' },
    verification: verificationOf(VERDICT.FAIL, { unchanged: true }),
    noWriteReasons: NO_WRITE_REASONS,
    ...overrides,
  };
}

test('CASE 1 (the decision\'s own GREEN): a listed no-write reason + verify proves unchanged -> FAILED, CERTAIN_NONE, the reason surfaced', () => {
  const c = classifyDispatchAttempt(baseInput());
  assert.equal(c.certainty, 'CERTAIN_NONE');
  assert.equal(c.status, OPERATION_STATUS.FAILED);
  assert.equal(c.uncertainty, null);
  assert.equal(c.noWriteReason, 'example-family-live-no-write-reason');
  assert.equal(c.verification, VERIFICATION.DISPATCH_ONLY);
});

test('CASE 2: a listed no-write reason, but verify does NOT prove unchanged (evidence.unchanged is false/absent) -> still DISPATCHED_OUTCOME_UNKNOWN, the fail-safe direction', () => {
  const c = classifyDispatchAttempt(baseInput({ verification: verificationOf(VERDICT.FAIL, { unchanged: false }) }));
  assert.equal(c.certainty, 'UNCERTAIN');
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
  assert.equal(c.uncertainty.reason, UNCERTAINTY_REASON.VERIFY_CANNOT_PROVE_TERMINAL_STATE);
});

test('CASE 2b: a listed no-write reason, verify evidence present but no `unchanged` key at all (an older family that has not been wired yet) -> DISPATCHED_OUTCOME_UNKNOWN, never assumed true', () => {
  const c = classifyDispatchAttempt(baseInput({ verification: verificationOf(VERDICT.FAIL, { oldCount: 1, newCount: 0 }) }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
});

test('CASE 3: the dispatch reason is NOT a member of the family\'s own noWriteReasons -> DISPATCHED_OUTCOME_UNKNOWN', () => {
  const c = classifyDispatchAttempt(baseInput({ dispatchResult: { ok: true, reason: 'example-family-live-some-other-unlisted-reason' } }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
  assert.equal(c.uncertainty.reason, UNCERTAINTY_REASON.VERIFY_CANNOT_PROVE_TERMINAL_STATE);
});

test('CASE 4: a "...-rolled-back" shaped reason (by construction never listed in any family\'s own no-write reasons) -> DISPATCHED_OUTCOME_UNKNOWN, even though a write-like rollback happened and verify shows unchanged', () => {
  // the rolled-back reason is NOT in NO_WRITE_REASONS here, mirroring every real family's own
  // list (text.cjs/content-control-value.cjs both exclude every "...-rolled-back" shape, since
  // AddText/ClearContent already mutated the live document before such a reason can fire).
  const c = classifyDispatchAttempt(baseInput({ dispatchResult: { ok: true, reason: 'example-family-live-addtext-failed-rolled-back' } }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
});

test('NEGATIVE CONTROL: no noWriteReasons passed at all (a family that has not exported the field) -> DISPATCHED_OUTCOME_UNKNOWN, unchanged from before this decision', () => {
  const c = classifyDispatchAttempt(baseInput({ noWriteReasons: null }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
});

test('NEGATIVE CONTROL: no verification ran at all (L1 never executed) -> DISPATCHED_OUTCOME_UNKNOWN, never CERTAIN_NONE from the dispatch result alone', () => {
  const c = classifyDispatchAttempt(baseInput({ verification: null }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
});

test('NEGATIVE CONTROL: verification PASSED (the write actually landed correctly) -- the named-no-write branch never fires even if noWriteReasons/dispatchResult.reason happen to be set, since unchanged can never be true alongside a PASS by this guard\'s own construction', () => {
  const c = classifyDispatchAttempt(baseInput({ verification: verificationOf(VERDICT.PASS, { unchanged: true }) }));
  // a PASS verdict, with the generic generation-advanced path, is CERTAIN/APPLIED -- never FAILED.
  assert.equal(c.status, OPERATION_STATUS.APPLIED);
  assert.equal(c.certainty, 'CERTAIN');
});

test('NEGATIVE CONTROL: the dispatch threw -- DISPATCH_THREW wins over the named-no-write check, even with a listed reason left over from a previous op (stale dispatchResult is never trusted when threw is set)', () => {
  const c = classifyDispatchAttempt(baseInput({ threw: new Error('boom') }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
  assert.equal(c.uncertainty.reason, UNCERTAINTY_REASON.DISPATCH_THREW);
});

test('NEGATIVE CONTROL: dispatchResult.ok !== true -- DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH wins over the named-no-write check', () => {
  const c = classifyDispatchAttempt(baseInput({ dispatchResult: { ok: false, reason: 'example-family-live-no-write-reason' } }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
  assert.equal(c.uncertainty.reason, UNCERTAINTY_REASON.DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH);
});

test('NEGATIVE CONTROL: partiallyApplied -- ADAPTER_REPORTED_PARTIALLY_APPLIED wins over the named-no-write check', () => {
  const c = classifyDispatchAttempt(baseInput({ dispatchResult: { ok: true, partiallyApplied: true, reason: 'example-family-live-no-write-reason' } }));
  assert.equal(c.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
  assert.equal(c.uncertainty.reason, UNCERTAINTY_REASON.ADAPTER_REPORTED_PARTIALLY_APPLIED);
});

test('the pre-dispatch (generation unchanged) path is completely untouched by noWriteReasons -- still CERTAIN_NONE/FAILED regardless', () => {
  const c = classifyDispatchAttempt(baseInput({ generationAfter: 1, noWriteReasons: null, dispatchResult: null, verification: null }));
  assert.equal(c.certainty, 'CERTAIN_NONE');
  assert.equal(c.status, OPERATION_STATUS.FAILED);
});
