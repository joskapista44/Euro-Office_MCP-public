'use strict';

/**
 * GH #453 "B" (internal tracker, LIVE finding): the GENERIC dispatch path's own return (docx-
 * driver.cjs dispatch(), the chart-format / showMarker route -- never wrapped by a
 * b18DispatchResult-style helper, so its fields sit directly on the dispatch result, not one
 * level down at `.evidence` the way the GH #470 U2 mutation/stage case does) carries `outcome`,
 * `error`, `reason`, `reasonDetail` and `showMarker`, and write-tools.cjs's failureOf() promoted
 * NONE of them to the receipt before this fix -- only `dispatchStage` (GH #434) and `mutation`
 * (GH #470 U2), both of which live one level down for the b18-style families, never for this one.
 * A DISPATCHED_OUTCOME_UNKNOWN receipt for a showMarker write therefore named only the generic
 * uncertainty reason and nothing about what the raw dispatch actually returned or whether the
 * command body ever reached the Bridge call at all.
 *
 * This test proves the additive fix: failureOf() now also promotes `dispatchOutcome`,
 * `dispatchError`, `dispatchReason`, `dispatchReasonDetail` (named apart from this object's own
 * top-level `reason`, the uncertainty classifier's generic code, so neither overwrites the
 * other) and `showMarker` (passed through as-is when it is a plain object with a boolean `ok`,
 * the exact shape docx-driver.cjs's own showMarkerLiftOf produces).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

/** docx-driver.cjs's generic dispatch branch return shape (the chart-format / showMarker route). */
const dispatchResult = over => ({ ok: true, dispatched: true, outcome: 'command-completed', error: null, reason: null, ...over });

const entry = (reason, de) => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: de,
  uncertainty: { reason, operationIndex: 0, dispatchAttempted: true, dispatchEvidence: de, mutationGeneration: 2, verificationOutcome: 'FAIL', integralPreservationOutcome: null },
});

test('GH #453 B: showMarker present on the dispatch result reaches failure.showMarker verbatim', () => {
  const de = dispatchResult({ showMarker: { ok: true, mutation: 'UNKNOWN' } });
  const f = failureOf(entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', de), { l1: 'FAIL', l3: null });
  assert.deepEqual(f.showMarker, { ok: true, mutation: 'UNKNOWN' });
});

test('GH #453 B: showMarker ABSENT (the command body never reached the Bridge call) names no showMarker key at all -- never a guessed false', () => {
  const de = dispatchResult({});
  const f = failureOf(entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', de), { l1: 'FAIL', l3: null });
  assert.equal('showMarker' in f, false, JSON.stringify(f));
});

test('GH #453 B: ok / outcome / error / reason / reasonDetail reach the receipt under dispatch-prefixed keys, never colliding with the generic top-level reason', () => {
  const de = dispatchResult({ ok: true, outcome: 'call-threw', error: 'boom', reason: 'BRIDGE:write-threw', reasonDetail: 'detail text' });
  const f = failureOf(entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', de), { l1: null, l3: null });
  assert.equal(f.reason, 'DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', 'the generic uncertainty reason is untouched');
  assert.equal(f.dispatchOk, true);
  assert.equal(f.dispatchOutcome, 'call-threw');
  assert.equal(f.dispatchError, 'boom');
  assert.equal(f.dispatchReason, 'BRIDGE:write-threw');
  assert.equal(f.dispatchReasonDetail, 'detail text');
});

test('RED CONTROL: a de.error of null (the generic path\'s own default, `r.error || null`) names no dispatchError key', () => {
  const de = dispatchResult({ error: null });
  const f = failureOf(entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', de), { l1: 'FAIL', l3: null });
  assert.equal('dispatchError' in f, false, JSON.stringify(f));
});

test('RED CONTROL: a malformed showMarker (no boolean ok) is dropped, not passed through', () => {
  for (const bad of [null, 'string', 42, true, [], { stage: 'x' }]) {
    const de = dispatchResult({ showMarker: bad });
    const f = failureOf(entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', de), { l1: 'FAIL', l3: null });
    assert.equal('showMarker' in f, false, JSON.stringify({ bad, f }));
  }
});

test('no regression: GH #434\'s own dispatchStage promotion is unaffected by this addition', () => {
  const de = { ok: true, dispatched: true, outcome: 'command-completed', error: null, reason: null, stage: 'target-row-not-found' };
  const f = failureOf(entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', de), { l1: 'FAIL', l3: null });
  assert.equal(f.dispatchStage, 'target-row-not-found');
  assert.equal(f.dispatchOutcome, 'command-completed');
});
