'use strict';
// GH #479 U10.7: the post-save, fresh-session check of the pending-revision set for the exempt write families
// (runPendingRevisionFreshSessionVerify / applyPendingRevisionFreshSession in docx-write-tools.cjs), driven through the real read projection
// over the fake transport (the SAME pattern as the U6 reject_all check), plus the wrapper evidence it consumes.
const test = require('node:test');
const assert = require('node:assert/strict');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');
const { runPendingRevisionFreshSessionVerify, applyPendingRevisionFreshSession, taskHasPendingRevisionExemptStep } = require('../../src/server/docx-write-tools.cjs');
const { revisionSignatureOf, PENDING_REVISIONS_EXEMPT_ALL_INTENTS, withPendingRevisionPreservation } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

const FILE = '1303626';
const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const row = (i, date = 1795011506000 + i * 1000) => ({ type: 'TextAdd', author: 'A', authorSeq: i, date, reviewedElement: `e${i}`, value: `v${i}` });
const sigOf = r => revisionSignatureOf({ type: 'insertion', author: r.author, date: r.date, value: r.value });
const driverFactory = rows => () => createFakeDocxDriver(createStore([{ text: 'Only paragraph.', props: {} }]), { trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows } });
const stuckConfig = { getEditorConfig: async () => ({ document: { key: 'k1' } }) };
const quick = { timeoutMs: 0, pollMs: 0, wait: async () => {} };
const v = { fileId: FILE, task: { steps: [{ intent: 'set_core_properties', title: 'x' }] } };
const saved = { persistence: { state: 'FORCESAVE_CONFIRMED' }, operations: [{ id: 's0', status: 'APPLIED' }] };
const finalFor = (before, extra = {}) => ({ execution: {
  appliedOperations: [{ operationId: 's0', status: 'APPLIED' }],
  preservationVerification: [{ evidence: { operationId: 's0', evidence: { pendingRevisionPreservation: { reason: 'pending-revisions-unchanged-by-signature', beforeCount: before.length, afterCount: before.length, beforeSignatures: before.map(sigOf).sort(), ...extra } } } }],
} });
const run = (rows, before, over = {}) => runPendingRevisionFreshSessionVerify({ v, r: saved, final: finalFor(before), preKey: 'k0', configSource: { getEditorConfig: async () => ({ document: { key: 'k1' } }) }, createDriver: driverFactory(rows), loadPlaywright: null, gate: createSessionGate(), keyRotation: quick, ...over });

const BEFORE = [0, 1, 2, 3].map(i => row(i));

test('the exempt-intent list is the 46 intents of U10.2-U10.6, U10.9, U10.10 and U10.11 and the task predicate follows it', () => {
  assert.equal(PENDING_REVISIONS_EXEMPT_ALL_INTENTS.length, 46);
  assert.equal(taskHasPendingRevisionExemptStep({ steps: [{ intent: 'delete_table_row' }] }), true);
  assert.equal(taskHasPendingRevisionExemptStep({ steps: [{ intent: 'rewrite_paragraph' }] }), false);
  assert.equal(taskHasPendingRevisionExemptStep({}), false);
});

test('VERIFIED: the fresh session sees the same set; a ms vs whole-second date difference is not a change', async () => {
  const out = await run(BEFORE.map(r => ({ ...r, date: Math.floor(r.date / 1000) * 1000 + 259 })), BEFORE);
  assert.equal(out.status, 'VERIFIED', JSON.stringify(out));
  assert.equal(out.freshCount, 4);
  assert.equal(out.expectedCount, 4);
});

test('NEG. CONTROL (the 27 -> 25 shape): a fresh set that LOST revisions is a MISMATCH, named, with counts and a sample -- never UNCERTAIN', async () => {
  const out = await run(BEFORE.slice(0, 2), BEFORE);
  assert.equal(out.status, 'MISMATCH');
  assert.equal(out.freshCount, 2);
  assert.equal(out.missingCount, 2);
  assert.equal(out.addedCount, 0);
  assert.equal(out.failureReason, 'fresh-session-pending-revision-set-differs');
  assert.equal(out.missingSample.length, 2);
});

test('MISMATCH also for an ADDED revision', async () => {
  const out = await run([...BEFORE, row(9)], BEFORE);
  assert.equal(out.status, 'MISMATCH');
  assert.equal(out.addedCount, 1);
});

test('null when no step measured a non-empty before set (no behaviour change), and for a task without an exempt step', async () => {
  assert.equal(await run(BEFORE, BEFORE, { final: { execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }], preservationVerification: [{ evidence: { operationId: 's0', evidence: { pendingRevisionPreservation: { unmeasured: true, reason: 'pending-revision-count-unobservable' } } } }] } } }), null);
  assert.equal(await run(BEFORE, BEFORE, { v: { fileId: FILE, task: { steps: [{ intent: 'rewrite_paragraph' }] } } }), null);
  assert.equal(await run(BEFORE, BEFORE, { final: { execution: { appliedOperations: [{ operationId: 's0', status: 'FAILED' }], preservationVerification: [] } } }), null);
});

test('UNCERTAIN, each named: key never rotated | no pre-key | busy gate | unreadable fresh read; NOT_APPLICABLE without a confirmed save', async () => {
  assert.equal((await run(BEFORE, BEFORE, { configSource: stuckConfig, preKey: 'k1' })).failureReason, 'key-not-rotated');
  assert.equal((await run(BEFORE, BEFORE, { preKey: null })).failureReason, 'key-not-rotated');
  assert.equal((await run(BEFORE, BEFORE, { gate: { tryEnter: () => null } })).failureReason, 'open-failed');
  assert.equal((await run(BEFORE, BEFORE, { gate: { tryEnter: () => { throw new Error('boom'); } } })).failureReason, 'fresh-session-threw');
  const na = await run(BEFORE, BEFORE, { r: { persistence: { state: 'UNCERTAIN_MAY_PERSIST' } } });
  assert.equal(na.status, 'NOT_APPLICABLE');
  assert.match(na.failureReason, /^no-confirmed-save:/);
});

test('apply: MISMATCH flips ok and names the code; UNCERTAIN keeps ok and marks the covered step; VERIFIED is additive; null changes nothing', async () => {
  const mm = applyPendingRevisionFreshSession({ ok: true, ...saved }, await run(BEFORE.slice(0, 1), BEFORE));
  assert.equal(mm.ok, false);
  assert.equal(mm.code, 'FRESH_SESSION_REVISION_MISMATCH');
  assert.equal(mm.persistence.pendingRevisionFreshSession.status, 'MISMATCH');
  assert.equal('operationIds' in mm.persistence.pendingRevisionFreshSession, false);
  const un = applyPendingRevisionFreshSession({ ok: true, ...saved }, await run(BEFORE, BEFORE, { configSource: stuckConfig, preKey: 'k1' }));
  assert.equal(un.ok, true);
  assert.deepEqual(un.operations[0].semanticsNotProven, ['pending-revision-fresh-session-not-measured:key-not-rotated']);
  const ok = applyPendingRevisionFreshSession({ ok: true, ...saved }, await run(BEFORE, BEFORE));
  assert.equal(ok.ok, true);
  assert.equal(ok.persistence.pendingRevisionFreshSession.status, 'VERIFIED');
  const same = { ok: true, ...saved };
  assert.equal(applyPendingRevisionFreshSession(same, null), same);
});

test('wrapper: a measured, unchanged, non-empty set attaches beforeSignatures (internal); an empty set and an unmeasured one do not', () => {
  const tc = n => ({ trackModeOn: false, pendingRevisionCount: n, allChanges: Array.from({ length: n }, (_, i) => row(i)) });
  const prim = n => ({ primary: normalizeInventory({ html: '<p>a</p>', document: { trackChanges: tc(n), protection: PROT, shapes: [], charts: [], images: [] }, paragraphs: [{ text: 'a', engineInternalId: 'p' }] }) });
  const withSigs = withPendingRevisionPreservation({ ok: true, evidence: {} }, prim(3), prim(3));
  assert.equal(withSigs.evidence.pendingRevisionPreservation.beforeSignatures.length, 3);
  assert.equal(withPendingRevisionPreservation({ ok: true, evidence: {} }, prim(0), prim(0)).evidence.pendingRevisionPreservation.beforeSignatures, undefined);
  const lost = withPendingRevisionPreservation({ ok: true, evidence: {} }, prim(3), prim(1));
  assert.equal(lost.ok, false);
  assert.equal(lost.evidence.pendingRevisionPreservation.beforeSignatures, undefined);
});
