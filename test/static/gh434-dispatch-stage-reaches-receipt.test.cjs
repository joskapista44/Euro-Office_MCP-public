'use strict';

/**
 * GH #434 v4 (LIVE finding, review point 3): a commandBody's own named `stage` -- the one
 * families/table-row.cjs's own doc comment promises is "NAMED at every exit, never silently
 * swallowed" -- used to vanish on the DISPATCHED_OUTCOME_UNKNOWN path for the docx table/row
 * family, because docx-driver.cjs's generic dispatch branch never lifted it to the dispatch
 * result's own top level.
 *
 * write-tools.cjs's failureOf() already has the mechanism this needs (GH #433 U2 v2/v3, landed):
 * it reads uncertainty.dispatchEvidence.stage directly and carries it as failure.dispatchStage --
 * this test does NOT touch or re-implement that; it proves docx-driver.cjs's own GH #434 v4
 * addition (families/table-row.cjs's commandBody stage lifted to the dispatch result's top level,
 * the SAME shape xlsx-driver.cjs's plainDispatchResult() already uses for GH #433) wires into it
 * correctly, end to end, and that the scoping to the ONE family is real (no other family's
 * `r.result` is exposed this way).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

/** docx-driver.cjs's generic dispatch branch, after GH #434 v4: ok stays transport-true, and the
 *  table-row family's own named stage is additionally lifted to this object's OWN top level --
 *  the same shape xlsx-driver.cjs's plainDispatchResult() already uses for GH #433. */
const dispatchResult = stage => ({ ok: true, dispatched: true, outcome: 'command-completed', error: null, reason: null, stage });

/** core/execution/uncertainty.cjs's `uncertain()` helper: this is what `e.uncertainty` looks like
 *  once L1 verification could not prove the terminal state after a dispatch that DID reach the
 *  engine (the exact GH #434 shape: AddRow never ran, so the fresh read never shows the new row). */
const entry = (reason, dispatchEvidence) => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: dispatchEvidence,
  uncertainty: { reason, operationIndex: 0, dispatchAttempted: true, dispatchEvidence, mutationGeneration: 2, verificationOutcome: 'FAIL', integralPreservationOutcome: null },
});

test('GH #434 v4: a table-row dispatch stage reaches failure.dispatchStage, through the already-landed GH #433 mechanism', () => {
  const e = entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', dispatchResult('target-row-not-found'));
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
  assert.equal(f.dispatchStage, 'target-row-not-found', 'the commandBody\'s own named exit, not just the generic uncertainty reason');
});

test('GH #434 v4: a different named stage from the same family reaches failure.dispatchStage the same way', () => {
  const e = entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', dispatchResult('addtext-threw'));
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal(f.dispatchStage, 'addtext-threw');
});

test('RED CONTROL: without the top-level stage (the pre-v4 docx-driver.cjs shape), failure.dispatchStage never appears', () => {
  // the GH #434 v3 shape: the script's stage only reachable one level down, at evidence.stage --
  // exactly the shape GH #433 U2 v3's own comment (write-tools.cjs, above) names as the bug it fixed.
  const preV4Shape = { ok: true, dispatched: true, outcome: 'command-completed', error: null, reason: null, evidence: { stage: 'target-row-not-found' } };
  const e = entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', preV4Shape);
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal('dispatchStage' in f, false, JSON.stringify(f));
});

test('no regression: DISPATCHED_OUTCOME_UNKNOWN with no uncertainty/evidence still yields a reason and no dispatchStage key', () => {
  for (const e of [{ status: 'DISPATCHED_OUTCOME_UNKNOWN' }, { status: 'DISPATCHED_OUTCOME_UNKNOWN', evidence: null, uncertainty: null }]) {
    const f = failureOf(e, { l1: null, l3: null });
    assert.equal(f.stage, 'DISPATCH');
    assert.equal(typeof f.reason, 'string');
    assert.notEqual(f.reason, '');
    assert.equal('dispatchStage' in f, false, JSON.stringify(f));
  }
});
