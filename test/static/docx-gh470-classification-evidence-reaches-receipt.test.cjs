'use strict';

/**
 * GH #470 (Track Changes 3/10, card comment #ref, zero LIVE finding): track-changes-accept.cjs's
 * own classify() FAIL_CLOSED evidence (runtime/revisionAcceptBridge/documentProtectionBridge,
 * added in v8/v9) never reached the LIVE receipt -- src/core/execution/executor.cjs wraps a
 * classify() refusal as `{ stage: 'classification', state, evidence: state.evidence }` before
 * recording it, and write-tools.cjs's failureOf() only forwards a NAMED WHITELIST of keys out of
 * that inner evidence object for the 'classification' stage (the SAME mechanism GH #428 B4 v2's
 * own 'editType' addition already uses, test/static/gh434-dispatch-stage-reaches-receipt.test.cjs
 * is the sibling proof for the DIFFERENT, DISPATCH-stage case) -- `runtime` and the two gate
 * booleans were simply not in that whitelist. This test checks the ASSEMBLED RECEIPT failure
 * object `failureOf()` produces, not classify()'s own return value, per a maintainer's own request.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');
const { classify } = require('../../src/adapters/docx/families/track-changes-accept.cjs');

/** src/core/execution/executor.cjs:183's own wrapping of a classify() refusal, verbatim shape --
 * the `e` failureOf() actually receives for a FAIL_CLOSED classification. */
const classificationFailure = state => ({ status: 'FAILED', evidence: { stage: 'classification', state: state.state, evidence: state.evidence || null } });

test('runtime-not-proven refusal: runtime + both gate booleans reach the assembled receipt failure, not just classify() own evidence', () => {
  const primary = { document: {}, blocks: [], internalGate: { runtime: '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8', revisionAcceptBridge: false, documentProtectionBridge: true } };
  const state = classify(primary, { intent: 'accept_change', selector: { identifier: 'any-id' } });
  assert.equal(state.state, 'FAIL_CLOSED');
  const f = failureOf(classificationFailure(state), { l1: null, l3: null });
  assert.equal(f.stage, 'CLASSIFICATION');
  assert.equal(f.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
  assert.equal(f.runtime, '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8');
  assert.equal(f.revisionAcceptBridge, false);
  assert.equal(f.documentProtectionBridge, true);
});

test('a null internalGate (no runtime observed at all): runtime is dropped (pickScalars excludes null), both booleans still false, nothing throws', () => {
  const primary = { document: {}, blocks: [], internalGate: null };
  const state = classify(primary, { intent: 'accept_change', selector: { identifier: 'any-id' } });
  assert.equal(state.evidence.runtime, null, 'classify() itself does carry an explicit null');
  const f = failureOf(classificationFailure(state), { l1: null, l3: null });
  assert.equal('runtime' in f, false, 'pickScalars() excludes null explicitly -- the key is absent, not null, on the assembled receipt');
  assert.equal(f.revisionAcceptBridge, false);
  assert.equal(f.documentProtectionBridge, false);
});

test('an UNRESOLVED-identifier refusal (runtime proven) carries NEITHER field -- they are specific to the runtime-not-proven reason, not every refusal from this family', () => {
  const primary = { document: { trackChanges: { pendingRevisionCount: 0, allChanges: [], textChanges: { TextAdd: [], TextRem: [] } } }, blocks: [], internalGate: { runtime: '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8', revisionAcceptBridge: true, documentProtectionBridge: true } };
  const state = classify(primary, { intent: 'accept_change', selector: { identifier: 'zz-not-a-real-identifier-zz' } });
  assert.equal(state.state, 'FAIL_CLOSED');
  assert.notEqual(state.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
  const f = failureOf(classificationFailure(state), { l1: null, l3: null });
  assert.equal('runtime' in f, false);
  assert.equal('revisionAcceptBridge' in f, false);
  assert.equal('documentProtectionBridge' in f, false);
});

test('RED CONTROL: a DIFFERENT family\'s classification refusal (no runtime/gate keys in its own evidence) never gains these fields -- the whitelist does not manufacture them', () => {
  const f = failureOf({ status: 'FAILED', evidence: { stage: 'classification', state: 'FAIL_CLOSED', evidence: { reason: 'some-other-family-reason', cell: 'B2' } } }, { l1: null, l3: null });
  assert.equal(f.cell, 'B2');
  assert.equal('runtime' in f, false);
  assert.equal('revisionAcceptBridge' in f, false);
  assert.equal('documentProtectionBridge' in f, false);
});
