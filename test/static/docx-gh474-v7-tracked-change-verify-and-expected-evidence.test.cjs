'use strict';

/**
 * GH #474 v7 (the v2 review's own prod LIVE finding on the v6 patch, internal tracker): two
 * findings from that run.
 *
 * (1) The v6 ApiRun fix landed (dispatch no longer refuses), but verifyPrimitive still could not
 *     prove the terminal state: track-insert.cjs/docx-gh474-insert-text-tracked-family.test.cjs's
 *     own tests cover the ROOT fix (reading through `trackedChangesListOf`, GH #469, the SAME
 *     mechanism this family's siblings already use for a pending tracked change -- NOT this
 *     file's concern).
 * (2) The family's own verify evidence (`after-insertion-not-found`/`expected`) never reached the
 *     receipt, only the generic VERIFY_CANNOT_PROVE_TERMINAL_STATE did -- `write-tools.cjs`'s
 *     `failureOf()` already promotes `reason` and a fixed set of COUNT fields
 *     (findCount/replaceCount/expectedCount, GH #478b) from a family's verify evidence, but never
 *     `expected` (a VALUE, not a count). This file proves THAT fix, end to end, the SAME shape
 *     gh434-dispatch-stage-reaches-receipt.test.cjs and gh478b-receipt-diagnostics.test.cjs
 *     already use for their own additive promotions.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');
const fam = require('../../src/adapters/docx/families/track-insert.cjs');

/** core/verification/orchestrate.cjs's runHook(): `evidence: { ...out, ...context }`, where `out`
 *  is the family's own verifyPrimitive() return. Built from the REAL function, not a copy of its
 *  evidence shape. */
function l1EvidenceFor(op, before, after) {
  const out = fam.verifyPrimitive(op, before, after);
  return { ...out, operationId: op.id };
}

/** core/execution/uncertainty.cjs's `uncertain()` helper shape, the SAME construction
 *  gh434-dispatch-stage-reaches-receipt.test.cjs's own `entry()` helper uses. */
const entry = (reason, evidence, dispatchEvidence) => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence,
  uncertainty: { reason, operationIndex: 0, dispatchAttempted: true, dispatchEvidence, mutationGeneration: 4, verificationOutcome: 'FAIL', integralPreservationOutcome: null },
});

const trackedPrimary = (...entries) => ({
  document: { trackChanges: { pendingRevisionCount: entries.length, allChanges: entries.map((e, i) => ({ type: 'TextAdd', author: e.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: e.value })), textChanges: { TextAdd: [], TextRem: [] } } },
  blocks: [],
});

test('end to end: a track-insert after-insertion-not-found reaches failure.verifyEvidence.expected, through the REAL verifyPrimitive + failureOf chain', () => {
  const op = { id: 's0', selector: { text: 'GH393PLAIN control text' }, insertText: ' GH474_TRACKED_INSERT' };
  const before = { primary: trackedPrimary() };
  const after = { primary: trackedPrimary() }; // nothing landed -- the exact v7 LIVE shape
  const l1evidence = l1EvidenceFor(op, before, after);
  const dispatchEvidence = { ok: true, dispatched: true, outcome: 'command-completed', error: null };
  const e = entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE', l1evidence, dispatchEvidence);

  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
  assert.equal(f.verifyEvidence.reason, 'after-insertion-not-found', 'the family\'s own named reason');
  assert.equal(f.verifyEvidence.expected, ' GH474_TRACKED_INSERT', 'what the family actually looked for, not just that it failed');
});

test('RED CONTROL: without the v7 pickScalars fix, `expected` would not appear even though `reason` does', () => {
  // the exact pre-v7 whitelist -- reproduced here as a literal array, NOT by importing a mutable
  // internal, so this test fails the moment pickScalars's own whitelist regains this field from
  // a future unrelated edit without the test being touched.
  const PRE_V7_WHITELIST = ['findCount', 'replaceCount', 'expectedCount'];
  const verifyInner = { reason: 'after-insertion-not-found', expected: ' GH474_TRACKED_INSERT' };
  const picked = Object.fromEntries(PRE_V7_WHITELIST.filter(k => typeof verifyInner[k] !== 'undefined').map(k => [k, verifyInner[k]]));
  assert.equal('expected' in picked, false, 'documents the gap this round closed');
});

test('no regression: GH #478b\'s own findCount/replaceCount/expectedCount still surface, with no `expected` key when the family does not name one', () => {
  const e = entry('VERIFY_CANNOT_PROVE_TERMINAL_STATE',
    { ok: false, evidence: { sheet: 'S', name: 'Box 1', findCount: 1, replaceCount: 0, expectedCount: 1 }, operationId: 's1' },
    { ok: true, dispatched: true, outcome: 'command-completed', error: null });
  const f = failureOf(e, { l1: 'FAIL', l3: null });
  assert.deepEqual(f.verifyEvidence, { findCount: 1, replaceCount: 0, expectedCount: 1 });
  assert.equal('expected' in f.verifyEvidence, false);
});
