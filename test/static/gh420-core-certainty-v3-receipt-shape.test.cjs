'use strict';

/**
 * Core mutationCertainty v3 (an owner-authorized core decision's own v3, a LIVE finding on the v2 patch):
 * classifyDispatchAttempt's own CERTAIN_NONE/FAILED branch sets no `ev.stage` at all, and L1
 * genuinely ran and failed (one of the branch's own two required conditions) -- so failureOf()'s
 * generic `verdicts.l1 !== 'PASS'` fallback fired FIRST, reporting {stage:'VERIFICATION',
 * reason:'l1-fail'} instead of the family's own named no-write reason (e.g.
 * rewrite-live-control-paragraph-unresolved-target), which the caller actually needs to act on.
 *
 * Fixed in two places, together: executor.cjs folds `mutationCertainty: 'CERTAIN'` into this
 * evidence shape (alongside the already-folded `reason`); failureOf() checks for that marker
 * BEFORE its generic verdicts.l1/l3 fallback, named explicitly rather than inferred from the
 * absence of other fields.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

/** executor.cjs's own evidence shape for a CERTAIN_NONE/FAILED named-no-write dispatch: the
 * orchestrate.cjs L1 envelope ({ok, evidence, operationId}) spread, PLUS the family's own named
 * reason and the mutationCertainty marker -- exactly what the executor.cjs edit above produces. */
const certainFailedEntry = (reason, familyEvidence = { unchanged: true }) => ({
  status: 'FAILED',
  evidence: { ok: false, evidence: familyEvidence, operationId: 'op-0', reason, mutationCertainty: 'CERTAIN' },
  uncertainty: null,
});

test('v3 FIX: a named-no-write FAILED entry reaches failure.stage DISPATCH + the family\'s own reason, not the generic VERIFICATION/l1-fail', () => {
  const e = certainFailedEntry('rewrite-live-control-paragraph-unresolved-target');
  // L1 genuinely ran and failed -- the SAME verdicts shape a real executor run passes here; this
  // is the exact condition that let the generic fallback fire before the v3 fix.
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'rewrite-live-control-paragraph-unresolved-target');
  assert.equal(f.mutationCertainty, 'CERTAIN', 'visible on the per-operation failure object itself, not only the task-level receipt field');
});

test('v3 FIX: a different named reason reaches failure.reason the same way', () => {
  const e = certainFailedEntry('rewrite-live-range-text-mismatch');
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'rewrite-live-range-text-mismatch');
});

test('RED CONTROL: without the mutationCertainty marker, the SAME shape (reason set, L1 failed) still falls through to the generic VERIFICATION/l1-fail -- proves the new check is scoped to the marker, not just to "reason is a string"', () => {
  const e = { status: 'FAILED', evidence: { ok: false, evidence: { unchanged: true }, operationId: 'op-0', reason: 'rewrite-live-control-paragraph-unresolved-target' }, uncertainty: null };
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'VERIFICATION');
  assert.equal(f.reason, 'l1-fail');
});

test('RED CONTROL: mutationCertainty CERTAIN with no reason string still falls through to the generic fallback, never a crash or a blank reason', () => {
  const e = { status: 'FAILED', evidence: { ok: false, evidence: { unchanged: true }, operationId: 'op-0', mutationCertainty: 'CERTAIN' }, uncertainty: null };
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'VERIFICATION');
  assert.equal(f.reason, 'l1-fail');
});

test('unaffected: the pre-existing DISPATCHED_OUTCOME_UNKNOWN path (a different status entirely) is untouched by this check', () => {
  const e = { status: 'DISPATCHED_OUTCOME_UNKNOWN', evidence: { ok: true, reason: 'some-reason' }, uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', operationIndex: 0, dispatchAttempted: true, dispatchEvidence: { ok: true, reason: 'some-reason' }, mutationGeneration: 2, verificationOutcome: 'FAIL', integralPreservationOutcome: null } };
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
});
