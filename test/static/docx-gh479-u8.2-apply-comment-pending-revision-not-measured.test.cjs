'use strict';

/**
 * GH #479 U8.2 v2 (code review): `applyCommentPendingRevisionNotMeasured` (docx-write-tools.cjs) --
 * the receipt-augmentation layer that surfaces comments.cjs's / comment-write.cjs's own
 * `pendingRevisionPreservation: {unmeasured: true, reason, ...}` L3 evidence (see
 * docx-gh479-u8-comment-pending-revision-preservation.test.cjs for the family-level checks) onto
 * the matched step's `operations[i].semanticsNotProven`, the SAME append/dedup discipline
 * `applyFreshSessionVerify` already uses (docx-gh479-u6-fresh-session-verify.test.cjs).
 *
 * `finalOf` builds the SAME double-nested shape `runHook` (core/verification/orchestrate.cjs)
 * produces for a real `exec.preservationVerification` entry: `{evidence: {operationId, ok,
 * evidence: <the family's own verifyPreservation() return.evidence>}}` -- the SAME convention
 * docx-gh422-v3-toc-may-be-stale.test.cjs's own `finalOf` already uses for `appliedOperations`.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { applyCommentPendingRevisionNotMeasured } = require('../../src/server/docx-write-tools.cjs');

function finalOf(entries) {
  const preservationVerification = entries.map(({ operationId, familyEvidence }) => ({
    evidence: { operationId, ok: true, evidence: familyEvidence },
  }));
  return { execution: { preservationVerification } };
}

const baseReceipt = (operations = [{ id: 's0', status: 'APPLIED' }]) => ({ ok: true, operations });

test('applyCommentPendingRevisionNotMeasured: no preservationVerification at all -- receipt unchanged', () => {
  const r = applyCommentPendingRevisionNotMeasured(baseReceipt(), { execution: {} });
  assert.deepEqual(r.operations, [{ id: 's0', status: 'APPLIED' }]);
});

test('applyCommentPendingRevisionNotMeasured: unmeasured -> adds the named marker to the MATCHED operation only', () => {
  const final = finalOf([{ operationId: 's0', familyEvidence: { pendingRevisionPreservation: { unmeasured: true, reason: 'pending-revision-count-unobservable' } } }]);
  const r = applyCommentPendingRevisionNotMeasured(baseReceipt([{ id: 's0', status: 'APPLIED' }, { id: 's1', status: 'SATISFIED' }]), final);
  assert.deepEqual(r.operations[0].semanticsNotProven, ['pending-revision-preservation-not-measured:pending-revision-count-unobservable']);
  assert.deepEqual(r.operations[1], { id: 's1', status: 'SATISFIED' }); // a sibling step is left byte-identical
});

test('applyCommentPendingRevisionNotMeasured: readable + unchanged (no pendingRevisionPreservation key at all) -- no marker added', () => {
  const final = finalOf([{ operationId: 's0', familyEvidence: { sameCount: true } }]); // the family's own evidence, no revision key
  const r = applyCommentPendingRevisionNotMeasured(baseReceipt(), final);
  assert.equal(r.operations[0].semanticsNotProven, undefined);
});

test('applyCommentPendingRevisionNotMeasured: readable + unmeasured:false (a confirmed, non-vacuous revision check) -- no marker added', () => {
  const final = finalOf([{ operationId: 's0', familyEvidence: { pendingRevisionPreservation: { reason: 'pending-revisions-unchanged-by-signature', beforeCount: 0, afterCount: 0 } } }]);
  const r = applyCommentPendingRevisionNotMeasured(baseReceipt(), final);
  assert.equal(r.operations[0].semanticsNotProven, undefined);
});

test('applyCommentPendingRevisionNotMeasured: appends to a PRE-EXISTING semanticsNotProven array, dedup-ing a repeated entry', () => {
  const final = finalOf([{ operationId: 's0', familyEvidence: { pendingRevisionPreservation: { unmeasured: true, reason: 'pending-revision-count-unobservable' } } }]);
  const r = applyCommentPendingRevisionNotMeasured(baseReceipt([{ id: 's0', status: 'APPLIED', semanticsNotProven: ['some-other-axis', 'pending-revision-preservation-not-measured:pending-revision-count-unobservable'] }]), final);
  assert.deepEqual(r.operations[0].semanticsNotProven, ['some-other-axis', 'pending-revision-preservation-not-measured:pending-revision-count-unobservable']);
});
