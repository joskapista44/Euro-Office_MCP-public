'use strict';

/**
 * GH #479 U11.1b-9: accept_all_changes gets the U6 fresh-session verify the reject branch already has. The LIVE finding (update_table_of_contents, prod /7): a genuinely successful AcceptAllRevisionChanges()
 * dispatch was followed by an IN-SESSION after-read of 1 (of 13) pending change while a fresh session read 0; the L1 failed, the operation ended DISPATCHED_OUTCOME_UNKNOWN, and "an uncertain-only task is
 * deliberately not saved" (lifecycle.cjs) -- the stored file kept all its pending revision elements (U11.1b-8: byte-identical before and after the accept). The user's acceptance never reached the file.
 *
 * Offline, with the MEASURED numbers: before 13, in-session after 1, fresh session 0. Every claim has a NEG / RED control:
 *   - the family defers a readable NON-ZERO in-session count (ok:true, `verifiedBy: fresh-session-pending`) and is BYTE-IDENTICAL for the ordinary zero-count accept and for unreadable reads;
 *   - the executor's OWN classifier turns that into APPLIED (so the barrier saves) where the old verdict was DISPATCHED_OUTCOME_UNKNOWN (so it did not);
 *   - the fresh-session verify runs for such an accept (VERIFIED on 0, MISMATCH on >0, UNCERTAIN on an unreadable session) and NEVER for an ordinary accept, and the reject branch is untouched;
 *   - FAIL-CLOSED: a fresh session that sees a remaining change, or cannot be read, makes the receipt ok:false with a named code.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-changes-accept-all.cjs');
const { classifyDispatchAttempt } = require('../../src/core/execution/uncertainty.cjs');
const { decidePersistence } = require('../../src/core/persistence/verified-writes.cjs');
const { PRESERVATION_MODE } = require('../../src/core/execution/plan.cjs');
const { VERDICT } = require('../../src/core/verification/layers.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');
const { runRejectAllFreshSessionVerify, applyFreshSessionVerify } = require('../../src/server/docx-write-tools.cjs');
const { WRITE_ERRORS } = require('../../src/server/write-tools.cjs');

const primaryWith = n => ({ document: { trackChanges: { pendingRevisionCount: n, allChanges: Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author: 'A', authorSeq: i, date: `2026-01-0${(i % 9) + 1}`, reviewedElement: null, value: `v${i}` })), textChanges: { TextAdd: [], TextRem: [] } } }, blocks: [] });
const UNREADABLE = { document: { trackChanges: undefined }, blocks: [] };
const ACCEPT_OP = { intent: 'accept_all_changes', expectedCount: 13 };

// ---- the family ------------------------------------------------------------------------------------------------------------------------
test('the MEASURED numbers: before 13, in-session after 1 -> the family DEFERS (ok:true, inSessionAfterCount 1, verifiedBy fresh-session-pending), at L1 and L3', () => {
  for (const verify of [fam.verifyPrimitive, fam.verifyPreservation]) {
    const r = verify(ACCEPT_OP, { primary: primaryWith(13) }, { primary: primaryWith(1) });
    assert.equal(r.ok, true);
    assert.deepEqual(r.evidence, { beforeCount: 13, inSessionAfterCount: 1, expectedCount: 13, verifiedBy: 'fresh-session-pending' });
  }
});

test('byte-identical where nothing is deferred: an ordinary accept (in-session 0), an unreadable after-read, an unreadable before-read, and reject_all_changes (always deferred, as U6)', () => {
  assert.deepEqual(fam.verifyPrimitive({ intent: 'accept_all_changes', expectedCount: 2 }, { primary: primaryWith(2) }, { primary: primaryWith(0) }), { ok: true, evidence: { beforeCount: 2, afterCount: 0, expectedCount: 2 } });
  assert.deepEqual(fam.verifyPrimitive(ACCEPT_OP, { primary: primaryWith(13) }, { primary: UNREADABLE }), { ok: false, evidence: { reason: 'after-tracked-changes-unreadable' } });
  assert.deepEqual(fam.verifyPrimitive(ACCEPT_OP, { primary: UNREADABLE }, { primary: primaryWith(0) }), { ok: false, evidence: { reason: 'before-tracked-changes-unreadable' } });
  const rej = fam.verifyPrimitive({ intent: 'reject_all_changes', expectedCount: 13 }, { primary: primaryWith(13) }, { primary: primaryWith(13) });
  assert.deepEqual(rej, { ok: true, evidence: { beforeCount: 13, expectedCount: 13, verifiedBy: 'fresh-session-pending' } });
});

// ---- the executor's OWN decision: APPLIED (saved) vs DISPATCHED_OUTCOME_UNKNOWN (not saved) -------------------------------------------------
const L1 = ok => ({ verdict: ok ? VERDICT.PASS : VERDICT.FAIL, evidence: { ok, evidence: {}, operationId: 's0' } });
const classify = (l1ok, l3ok) => classifyDispatchAttempt({ generationBefore: 0, generationAfter: 1, dispatchResult: { ok: true }, verification: L1(l1ok), preservationMode: PRESERVATION_MODE.PRIMITIVE_INTEGRAL, integralPreservation: { verdict: l3ok ? VERDICT.PASS : VERDICT.FAIL } });

test('the root cause, through the executor\'s own classifier: the OLD verdict (L1 fails on the lagging count) is DISPATCHED_OUTCOME_UNKNOWN and is NOT saved; the NEW verdict (L1+L3 defer to the fresh session) is APPLIED and IS saved', () => {
  const oldOutcome = classify(false, false);
  assert.equal(oldOutcome.status, 'DISPATCHED_OUTCOME_UNKNOWN');
  const oldDecision = decidePersistence({ appliedOperations: [{ status: oldOutcome.status, verification: oldOutcome.verification }] });
  assert.equal(oldDecision.barrierRequired, false, 'an uncertain-only task is deliberately not saved -- the stored file never changed');
  assert.equal(oldDecision.uncertain, true);
  // the NEW verdict is what the family now returns for the measured numbers
  const l1 = fam.verifyPrimitive(ACCEPT_OP, { primary: primaryWith(13) }, { primary: primaryWith(1) });
  const l3 = fam.verifyPreservation(ACCEPT_OP, { primary: primaryWith(13) }, { primary: primaryWith(1) });
  const newOutcome = classify(l1.ok, l3.ok);
  assert.equal(newOutcome.status, 'APPLIED');
  const newDecision = decidePersistence({ appliedOperations: [{ status: newOutcome.status, verification: newOutcome.verification }] });
  assert.equal(newDecision.barrierRequired, true, 'a verified write is persisted (the barrier saves) -- the user\'s acceptance reaches the file');
});

// ---- the fresh-session verify ---------------------------------------------------------------------------------------------------------------
const FILE = '1303626';
const doc = () => [{ text: 'Only paragraph.', props: {} }];
const noConfigSource = { kind: 'FAKE' };
const one = { trackModeOn: true, allChanges: [{ type: 'TextAdd', author: 'A', authorSeq: 0, date: '2026-01-01T00:00:00Z', reviewedElement: 'x', value: 'x' }] };
const none = { trackModeOn: false, allChanges: [] };
const driverFactory = (tc, counter) => () => { if (counter) counter.n += 1; return createFakeDocxDriver(createStore(doc()), { trackChanges: { pendingRevisionCount: (tc.allChanges || []).length, ...tc } }); };
const deferredEvidence = { ok: true, evidence: { beforeCount: 13, inSessionAfterCount: 1, expectedCount: 13, verifiedBy: 'fresh-session-pending' }, operationId: 's0' };
const plainEvidence = { ok: true, evidence: { beforeCount: 13, afterCount: 0, expectedCount: 13 }, operationId: 's0' };
const finalOf = (status, evidence, id = 's0') => ({ execution: { appliedOperations: [{ operationId: id, status, ...(evidence ? { evidence } : {}) }] } });
const acceptTask = { fileId: FILE, task: { steps: [{ intent: 'accept_all_changes', expectedCount: 13 }] } };
const run = (v, final, tc, counter) => runRejectAllFreshSessionVerify({ v, final, configSource: noConfigSource, createDriver: driverFactory(tc, counter), loadPlaywright: null, gate: createSessionGate() });

test('accept (deferred): the fresh session reading 0 -> VERIFIED (the measured TOC case); reading >0 -> MISMATCH; an unreadable session -> UNCERTAIN -- each carries intents and the operation id', async () => {
  const ok = await run(acceptTask, finalOf('APPLIED', deferredEvidence), none);
  assert.equal(ok.status, 'VERIFIED'); assert.equal(ok.freshSessionCount, 0); assert.deepEqual(ok.operationIds, ['s0']); assert.deepEqual(ok.intents, ['accept_all_changes']);
  const bad = await run(acceptTask, finalOf('APPLIED', deferredEvidence), one);
  assert.equal(bad.status, 'MISMATCH'); assert.equal(bad.freshSessionCount, 1); assert.equal(bad.failureReason, 'fresh-session-sees-remaining-tracked-changes');
  const threw = await runRejectAllFreshSessionVerify({ v: acceptTask, final: finalOf('APPLIED', deferredEvidence), configSource: noConfigSource, createDriver: () => { throw new Error('boom'); }, loadPlaywright: null, gate: createSessionGate() });
  assert.equal(threw.status, 'UNCERTAIN'); assert.equal(threw.failureReason, 'fresh-session-threw'); assert.deepEqual(threw.intents, ['accept_all_changes']);
});

test('NEG: an ORDINARY accept (L1 saw 0 in-session, no deferral), an accept that never reached APPLIED, and a task with no bulk step open NO fresh session at all', async () => {
  const counter = { n: 0 };
  assert.equal(await run(acceptTask, finalOf('APPLIED', plainEvidence), none, counter), null, 'ordinary accept: no deferral -> no extra session');
  assert.equal(await run(acceptTask, finalOf('APPLIED', null), none, counter), null, 'no evidence at all is not a deferral');
  assert.equal(await run(acceptTask, finalOf('DISPATCHED_OUTCOME_UNKNOWN', deferredEvidence), none, counter), null, 'only an APPLIED accept is verified');
  assert.equal(await run({ fileId: FILE, task: { steps: [{ intent: 'rewrite_paragraph' }] } }, finalOf('APPLIED', null), none, counter), null);
  assert.equal(counter.n, 0, 'createDriver was never called');
});

test('the reject branch is untouched: no `intents` key, always verified (even without evidence), the U6 result shape byte-identical', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const out = await run(v, finalOf('APPLIED', null), none);
  assert.equal(out.status, 'VERIFIED'); assert.equal('intents' in out, false); assert.deepEqual(out.operationIds, ['s0']);
  const mixed = await run({ fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }, { intent: 'accept_all_changes', expectedCount: 1 }] } }, { execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }, { operationId: 's1', status: 'APPLIED', evidence: deferredEvidence }] } }, none);
  assert.deepEqual(mixed.intents.sort(), ['accept_all_changes', 'reject_all_changes']); assert.deepEqual(mixed.operationIds.sort(), ['s0', 's1']);
});

// ---- the receipt: FAIL-CLOSED for accept, unchanged for reject --------------------------------------------------------------------------------
const receipt = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' }, operations: [{ id: 's0', status: 'APPLIED' }] };

test('applyFreshSessionVerify (accept): VERIFIED keeps ok; MISMATCH flips ok with FRESH_SESSION_ACCEPT_MISMATCH; UNCERTAIN is FAIL-CLOSED (ok:false, FRESH_SESSION_ACCEPT_UNPROVEN) and names the unproven step', () => {
  const base = { operationIds: ['s0'], intents: ['accept_all_changes'], overheadMs: 1 };
  const v = applyFreshSessionVerify(receipt, { status: 'VERIFIED', freshSessionCount: 0, failureReason: null, ...base });
  assert.equal(v.ok, true); assert.equal(v.persistence.freshSessionVerify.status, 'VERIFIED');
  const m = applyFreshSessionVerify(receipt, { status: 'MISMATCH', freshSessionCount: 3, failureReason: 'fresh-session-sees-remaining-tracked-changes', ...base });
  assert.equal(m.ok, false); assert.equal(m.code, WRITE_ERRORS.FRESH_SESSION_ACCEPT_MISMATCH); assert.equal(m.reason, 'fresh session sees 3 remaining tracked change(s) after accept_all_changes');
  const u = applyFreshSessionVerify(receipt, { status: 'UNCERTAIN', freshSessionCount: null, failureReason: 'open-failed', ...base });
  assert.equal(u.ok, false); assert.equal(u.code, WRITE_ERRORS.FRESH_SESSION_ACCEPT_UNPROVEN); assert.match(u.reason, /could not verify accept_all_changes: open-failed/);
  assert.deepEqual(u.operations[0].semanticsNotProven, ['accept-all-post-state-not-measured:open-failed']);
});

test('applyFreshSessionVerify (reject-only, no `intents`): EXACTLY the U6 behaviour -- the old message and code on MISMATCH, ok untouched on UNCERTAIN with the reject entry', () => {
  const base = { operationIds: ['s0'], overheadMs: 1 };
  const m = applyFreshSessionVerify(receipt, { status: 'MISMATCH', freshSessionCount: 2, failureReason: 'x', ...base });
  assert.equal(m.code, WRITE_ERRORS.FRESH_SESSION_REJECT_MISMATCH); assert.equal(m.reason, 'fresh session sees 2 remaining tracked change(s) after reject_all_changes');
  const u = applyFreshSessionVerify(receipt, { status: 'UNCERTAIN', freshSessionCount: null, failureReason: 'read-incomplete', ...base });
  assert.equal(u.ok, true, 'a reject UNCERTAIN leaves ok untouched (U6 condition 2), unlike the fail-closed accept'); assert.deepEqual(u.operations[0].semanticsNotProven, ['reject-all-post-state-not-measured:read-incomplete']);
  assert.equal(applyFreshSessionVerify(receipt, null), receipt);
});

test('the two new error codes are real, distinct, and named like the reject one', () => {
  assert.equal(WRITE_ERRORS.FRESH_SESSION_ACCEPT_MISMATCH, 'FRESH_SESSION_ACCEPT_MISMATCH');
  assert.equal(WRITE_ERRORS.FRESH_SESSION_ACCEPT_UNPROVEN, 'FRESH_SESSION_ACCEPT_UNPROVEN');
  assert.equal(new Set([WRITE_ERRORS.FRESH_SESSION_ACCEPT_MISMATCH, WRITE_ERRORS.FRESH_SESSION_ACCEPT_UNPROVEN, WRITE_ERRORS.FRESH_SESSION_REJECT_MISMATCH]).size, 3);
});
