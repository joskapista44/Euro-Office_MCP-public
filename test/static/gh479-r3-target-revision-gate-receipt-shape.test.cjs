'use strict';

/**
 * GH #479 U1 r3 (a maintainer's own LIVE finding): the narrowed pending-revisions gate's own named
 * diagnosis (text.cjs's diagnosePendingRevisionGate, carried as evidence.targetRevisionGate by
 * both adapter.cjs's adapterTrackChangesGate and text.cjs's own classify()) never reached the
 * receipt -- document-has-pending-revisions is one of the two reasons #418 v3's
 * `preflightDecisive` treats as decisive, so it ALWAYS reaches failureOf() through the
 * `case 'preflight'` branch, and that branch's own pickScalars() call silently drops any
 * object-valued field (the SAME gap GH #96/#377's own unsupportedOf/unobservableOf/drawingsOf/
 * noteRefMapOf helpers already exist to close for their own callers). LIVE-measured: the raw
 * receipt carried 0 occurrences of targetRevisionGate before this fix.
 *
 * The evidence shape mirrors EXACTLY what core/execution/executor.cjs's own preflight-decisive
 * branch builds (`evidence: { stage: 'preflight', state: st.state, evidence: st.evidence || null,
 * blocking: true }`), where `st.evidence` is adapterTrackChangesGate's own returned evidence
 * object -- never re-derived or simplified here.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const W = require('../../src/server/write-tools.cjs');

const preflightEvidence = (classifyEvidence, blocking = true) => ({
  status: 'FAILED',
  evidence: { stage: 'preflight', state: 'FAIL_CLOSED', evidence: classifyEvidence, blocking },
});

test('r3 GREEN: a target-carries-revision diagnosis survives into failure.targetRevisionGate, alongside the unchanged public reason/pendingRevisionCount/dispatched', () => {
  const e = preflightEvidence({
    reason: 'document-has-pending-revisions', pendingRevisionCount: 4,
    targetRevisionGate: { reason: 'target-carries-revision', matchIndex: 2, blockIndex: 6 },
  });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.equal(f.stage, 'PREFLIGHT');
  assert.equal(f.reason, 'document-has-pending-revisions', 'the caller\'s own contract -- unaffected by this fix');
  assert.equal(f.pendingRevisionCount, 4);
  assert.equal(f.dispatched, false);
  assert.deepEqual(f.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 2, blockIndex: 6 });
});

test('r3 GREEN: revision-location-unresolved carries unresolvedCount + unresolvedIndexes -- the exact ambiguity the LIVE report could not previously tell apart from a resolved-but-matching target', () => {
  const e = preflightEvidence({
    reason: 'document-has-pending-revisions', pendingRevisionCount: 4,
    targetRevisionGate: { reason: 'revision-location-unresolved', unresolvedCount: 1, unresolvedIndexes: [2] },
  });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.targetRevisionGate, { reason: 'revision-location-unresolved', unresolvedCount: 1, unresolvedIndexes: [2] });
});

test('r3 GREEN: revision-count-mismatch carries both numbers', () => {
  const e = preflightEvidence({
    reason: 'document-has-pending-revisions', pendingRevisionCount: 3,
    targetRevisionGate: { reason: 'revision-count-mismatch', listChangesCount: 1, pendingRevisionCount: 3 },
  });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.targetRevisionGate, { reason: 'revision-count-mismatch', listChangesCount: 1, pendingRevisionCount: 3 });
});

test('r3 GREEN: target-unresolved and revision-list-unavailable carry the bare reason, no numeric fields invented', () => {
  for (const reason of ['target-unresolved', 'revision-list-unavailable']) {
    const e = preflightEvidence({ reason: 'document-has-pending-revisions', pendingRevisionCount: 1, targetRevisionGate: { reason } });
    const f = W.failureOf(e, { l1: null, l3: null });
    assert.deepEqual(f.targetRevisionGate, { reason });
  }
});

test('r3 bounded: unresolvedIndexes is capped at 50 and non-number entries are filtered, never trusted as-is', () => {
  const many = Array.from({ length: 80 }, (_, i) => i);
  const e = preflightEvidence({ reason: 'document-has-pending-revisions', pendingRevisionCount: 80, targetRevisionGate: { reason: 'revision-location-unresolved', unresolvedCount: 80, unresolvedIndexes: [...many, 'not-a-number', null, {}] } });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.equal(f.targetRevisionGate.unresolvedIndexes.length, 50);
  assert.ok(f.targetRevisionGate.unresolvedIndexes.every(x => typeof x === 'number'));
});

test('r3 RED CONTROL: no targetRevisionGate key when the field is absent, malformed, or carries no string reason -- never a guessed shape', () => {
  for (const bad of [undefined, null, 'not-an-object', 42, {}, { matchIndex: 1 }, { reason: 42 }, { reason: '' }]) {
    const e = preflightEvidence({ reason: 'document-has-pending-revisions', pendingRevisionCount: 1, targetRevisionGate: bad });
    const f = W.failureOf(e, { l1: null, l3: null });
    assert.equal('targetRevisionGate' in f, false, JSON.stringify(bad));
  }
});

test('r3: the OTHER two decisive preflight reasons (track-mode-on, and a preflight refusal with no targetRevisionGate at all) are unaffected -- this fix is additive only', () => {
  const e1 = preflightEvidence({ reason: 'document-track-changes-on-unsupported' });
  const f1 = W.failureOf(e1, { l1: null, l3: null });
  assert.equal(f1.reason, 'document-track-changes-on-unsupported');
  assert.equal('targetRevisionGate' in f1, false);
});

test('r3: pre-existing GH #96 preflight carry-through (unsupported list) is unaffected by this change -- both can coexist on the same failure object', () => {
  const e = preflightEvidence({ reason: 'xlsx-observation-unreadable-getters', unsupported: [{ field: 'Data!C18.GetValidation', reason: 'Error: something' }] });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.unsupported, [{ field: 'Data!C18.GetValidation', reason: 'Error: something' }]);
  assert.equal('targetRevisionGate' in f, false);
});

// ---- r6 (a maintainer's own KERES 1, a LIVE finding on r5's own retry round): adapterTrackChangesGate's
// own `familyClassify` diagnostic (the family's classify() state+reason, named alongside
// targetRevisionGate, the SAME sibling-object-on-the-same-evidence shape, the SAME pickScalars gap) ----

test('r6 GREEN: familyClassify (state + reason) survives into failure.familyClassify, alongside the unchanged targetRevisionGate', () => {
  const e = preflightEvidence({
    reason: 'document-has-pending-revisions', pendingRevisionCount: 4,
    targetRevisionGate: { reason: 'target-unresolved' },
    familyClassify: { state: 'FAIL_CLOSED', reason: 'rewrite-terminal-identity-insufficient-selector' },
  });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.targetRevisionGate, { reason: 'target-unresolved' });
  assert.deepEqual(f.familyClassify, { state: 'FAIL_CLOSED', reason: 'rewrite-terminal-identity-insufficient-selector' });
});

test('r6 GREEN: familyClassify with no reason (e.g. a state carrying none) keeps just state, never an invented reason field', () => {
  const e = preflightEvidence({
    reason: 'document-has-pending-revisions', pendingRevisionCount: 1,
    targetRevisionGate: { reason: 'target-unresolved' },
    familyClassify: { state: 'APPLY' },
  });
  const f = W.failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.familyClassify, { state: 'APPLY' });
});

test('r6 RED CONTROL: no familyClassify key when the field is absent, malformed, or carries no string state -- never a guessed shape', () => {
  for (const bad of [undefined, null, 'not-an-object', 42, {}, { reason: 'x' }, { state: 42 }, { state: '' }]) {
    const e = preflightEvidence({ reason: 'document-has-pending-revisions', pendingRevisionCount: 1, targetRevisionGate: { reason: 'target-unresolved' }, familyClassify: bad });
    const f = W.failureOf(e, { l1: null, l3: null });
    assert.equal('familyClassify' in f, false, JSON.stringify(bad));
  }
});
