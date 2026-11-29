'use strict';

/**
 * GH #470b U2 (card an internal branch):
 * a Bridge arg-validation refusal (e.g. BRIDGE:unsupported-property, zero mutation) for a
 * b18-routed DOCX family (track-changes-accept.cjs's accept_change/reject_change, and the four
 * siblings that share docx-driver.cjs's b18DispatchResult) lands on DISPATCHED_OUTCOME_UNKNOWN,
 * same as every other dispatch-reached-but-unproven case -- that status is unavoidable (it rests
 * on core/execution/uncertainty.cjs's generation-based proof, not touched here). What WAS missing:
 * ds-bridge.cjs's own write-client wrappers (__eoBridgeRevisionSingleWrite and its B18/S4/L7/GH378
 * siblings) already compute `mutation: 'NONE'` for exactly this shape (a refusal from their own
 * PRE-reason allowlist, before any write() call) -- but the value never reached the receipt,
 * because docx-driver.cjs's *DispatchResult wrappers (b18DispatchResult etc.) nest the raw
 * command-body result under `evidence`, never promoting `stage`/`mutation` to their OWN top
 * level the way xlsx-driver.cjs's plainDispatchResult() does (the GH #433/#434 precedent).
 *
 * Fixed in write-tools.cjs's failureOf() ONLY -- an additive, one-level-deeper read at
 * `dispatchEvidence.evidence` -- WITHOUT touching b18DispatchResult or uncertainty.cjs (the
 * card's own explicit constraint). gh434-dispatch-stage-reaches-receipt.test.cjs's own RED
 * CONTROL (a `stage`-only shape with no `mutation`) is left unmodified and still passes: the new
 * fallback requires BOTH `stage` AND `mutation` to be present together, the shape ds-bridge.cjs's
 * wrappers always produce, never the bare `stage`-only shape that fixture reproduces.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

/** docx-driver.cjs's b18DispatchResult(), on a refusal: `ok` is the TRANSPORT-level ok (the
 *  callCommand itself completed), `evidence` nests the raw command-body result verbatim --
 *  EXACTLY ds-bridge.cjs's __eoBridgeRevisionSingleWrite's own shape, as gh470BridgeWritePrelude's
 *  __eoGh470RevisionWrite returns it (Object.assign({stage:'bridge-write'}, w)). */
const b18Refusal = (reason, mutation, stage = 'bridge-write') => ({
  ok: false, dispatched: true, outcome: 'b18-bridge-write-failed',
  evidence: { ok: false, stage, reason: `BRIDGE:${reason}`, uncertain: mutation === 'UNKNOWN', mutation },
  error: null,
});

/** core/execution/uncertainty.cjs's `uncertain()` shape -- mirrors gh434-dispatch-stage-reaches-
 *  receipt.test.cjs's own `entry()` helper exactly, so the two files stay comparable. */
const entry = (reason, dispatchEvidence) => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: dispatchEvidence,
  uncertainty: { reason, operationIndex: 0, dispatchAttempted: true, dispatchEvidence, mutationGeneration: 2, verificationOutcome: null, integralPreservationOutcome: null },
});

test('GH #470b U2: a Bridge arg-validation refusal (unsupported-property, mutation NONE) surfaces failure.mutation === \'NONE\' and failure.dispatchStage === \'bridge-write\'', () => {
  const e = entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', b18Refusal('unsupported-property', 'NONE'));
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.mutation, 'NONE');
  assert.equal(f.dispatchStage, 'bridge-write');
});

test('GH #470b U2: an uncertain refusal (e.g. accept-threw) surfaces mutation === \'UNKNOWN\', never NONE', () => {
  const e = entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', b18Refusal('accept-threw', 'UNKNOWN'));
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal(f.mutation, 'UNKNOWN');
});

test('GH #470b U2: the bridge-write-gate refusal (before any write() call at all) surfaces the SAME way', () => {
  const e = entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', b18Refusal('ignored', 'NONE', 'bridge-write-gate'));
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal(f.mutation, 'NONE');
  assert.equal(f.dispatchStage, 'bridge-write-gate');
});

/**
 * RED CONTROL: before the fix, NEITHER field reached the receipt for this exact shape -- the
 * fallback below reproduces the OLD write-tools.cjs logic (only `de.stage`, never `de.evidence`)
 * against the SAME b18Refusal fixture the GREEN tests above use, proving the bug this unit fixes,
 * not just describing it.
 */
test('RED CONTROL: the pre-fix projection (de.stage only, never de.evidence) loses both fields on the real b18DispatchResult shape', () => {
  const de = b18Refusal('unsupported-property', 'NONE');
  const oldProjection = (typeof de === 'object' && typeof de.stage === 'string') ? { dispatchStage: de.stage } : {};
  assert.equal('dispatchStage' in oldProjection, false, 'b18DispatchResult never sets a top-level stage');
  assert.equal('mutation' in oldProjection, false, 'the old projection never read evidence.mutation at all');
});

test('no regression: gh434-dispatch-stage-reaches-receipt.test.cjs\'s own RED CONTROL shape (stage, no mutation) still carries no dispatchStage/mutation here', () => {
  const preV4Shape = { ok: true, dispatched: true, outcome: 'command-completed', error: null, reason: null, evidence: { stage: 'target-row-not-found' } };
  const e = entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', preV4Shape);
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal('dispatchStage' in f, false, 'stage alone, without mutation, must not trigger the new b18 fallback');
  assert.equal('mutation' in f, false);
});
