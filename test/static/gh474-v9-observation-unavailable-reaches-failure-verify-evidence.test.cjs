'use strict';

/**
 * GH #474 v9 review fix (prod LIVE, a maintainer's #ref, point 1): executor.cjs's own new
 * 'observation-unavailable' sub-reason (a dispatch that returned ok:true, but whose round's
 * post-dispatch fresh read then failed, so L1 never ran) reaches `evidence.evidence` with
 * `{ reason, outcome, detail? }` -- this test proves write-tools.cjs's failureOf() actually
 * surfaces `outcome` and `detail` into `failure.verifyEvidence`, the SAME whitelist mechanism
 * `expected` already used before this round (the v7 fix, comment above the whitelist array).
 *
 * This does NOT touch or re-implement executor.cjs's own change (proved separately, m3-executor
 * test 'GH474.') -- it proves failureOf() end to end on the EXACT evidence shape executor.cjs now
 * produces, the same convention gh434-dispatch-stage-reaches-receipt.test.cjs already uses for a
 * sibling field.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

/** executor.cjs's own appliedOperations.record() shape for this path: l1 stays null, and the
 *  evidence is the dispatch's own report with an additive `evidence` key. */
const entry = (dispatchResult, observationFailure) => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: observationFailure ? { ...dispatchResult, evidence: observationFailure } : dispatchResult,
  uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', operationIndex: 0, dispatchAttempted: true, dispatchEvidence: dispatchResult, mutationGeneration: 2, verificationOutcome: null },
});

test("GH #474 v9: observation-unavailable's outcome and detail reach failure.verifyEvidence", () => {
  const e = entry({ ok: true }, { reason: 'observation-unavailable', outcome: 'observation-live-read-failed', detail: 'empty live projection' });
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
  assert.deepEqual(f.verifyEvidence, { outcome: 'observation-live-read-failed', detail: 'empty live projection', reason: 'observation-unavailable' });
});

test('GH #474 v9: no detail on the observation failure (not every observe.cjs outcome carries one) -> verifyEvidence omits it, not null/empty', () => {
  const e = entry({ ok: true }, { reason: 'observation-unavailable', outcome: 'no-fresh-read-attempted' });
  const f = failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.verifyEvidence, { outcome: 'no-fresh-read-attempted', reason: 'observation-unavailable' });
  assert.equal('detail' in f.verifyEvidence, false);
});

test("RED CONTROL: without the v9 whitelist entries, outcome/detail would not reach verifyEvidence -- this test fails if 'outcome'/'detail' are ever removed from the pickScalars list", () => {
  const e = entry({ ok: true }, { reason: 'observation-unavailable', outcome: 'observation-live-read-failed', detail: 'empty live projection' });
  const f = failureOf(e, { l1: null, l3: null });
  assert.ok('outcome' in f.verifyEvidence, 'outcome must reach verifyEvidence');
  assert.ok('detail' in f.verifyEvidence, 'detail must reach verifyEvidence when the evidence carries one');
});

test('no regression: an unrelated verifyPrimitive FAIL (expected-shaped, GH #474 v7) still reports the SAME way, outcome/detail additive only', () => {
  const e = entry({ ok: true }, { reason: 'after-insertion-not-found', expected: ' GH474_TRACKED_INSERT', matchCount: 0, paragraphBound: true });
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.verifyEvidence.reason, 'after-insertion-not-found');
  assert.equal(f.verifyEvidence.expected, ' GH474_TRACKED_INSERT');
  assert.equal('outcome' in f.verifyEvidence, false);
  assert.equal('detail' in f.verifyEvidence, false);
});
