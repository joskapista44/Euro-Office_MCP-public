'use strict';

/**
 * GH #479 U6 (owner-approved plan #ref, four conditions #ref): the reject_all_changes
 * fresh-session-verify step -- `runRejectAllFreshSessionVerify`/`applyFreshSessionVerify` in
 * docx-write-tools.cjs.
 *
 * Drives these two functions DIRECTLY (not through the full MCP write tool): the write dispatch
 * itself (RejectAllRevisionChanges) is NOT simulated here -- by the time either function runs,
 * the write has already happened, and both functions only ever OPEN and READ a (fresh) driver.
 * The read side IS real: `createFakeDocxDriver`'s own `trackChanges` pass-through (GH #418) feeds
 * a real `document.trackChanges.allChanges` into the real `read_tracked_changes` projection via
 * the real `readOnce`/`validateReadRequest` -- this is the LIVE negative control condition 4
 * asks for, run through the fake transport rather than a real DS session (the "static test" half
 * of condition 4's own "no-op commandBody stub ... csak a statikus tesztben" option).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');
const { runRejectAllFreshSessionVerify, applyFreshSessionVerify } = require('../../src/server/docx-write-tools.cjs');

const FILE = '1303626';
const doc = () => [{ text: 'Only paragraph.', props: {} }];
const noConfigSource = { kind: 'FAKE' };

/** One pending TextAdd, `reviewedElement` deliberately unresolvable -- irrelevant here, since
 * only `changes.length` is read, never object/identifier. `authorSeq` is required (inventory.cjs's
 * own normalizeInventory drops any row without a non-negative-integer one). */
const onePendingChange = { trackModeOn: true, allChanges: [{ type: 'TextAdd', author: 'A', authorSeq: 0, date: '2026-01-01T00:00:00Z', reviewedElement: 'nonexistent', value: 'x' }] };
const noPendingChanges = { trackModeOn: false, allChanges: [] };

function driverFactory(trackChanges) {
  const store = createStore(doc());
  return () => createFakeDocxDriver(store, { trackChanges: { pendingRevisionCount: (trackChanges.allChanges || []).length, ...trackChanges } });
}

const finalWith = (operationId, status) => ({ execution: { appliedOperations: [{ operationId, status }] } });

test('returns null when the task carries no reject_all_changes step at all -- no behaviour change for any other task', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'rewrite_paragraph' }] } };
  const out = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource,
    createDriver: driverFactory(noPendingChanges), loadPlaywright: null, gate: createSessionGate(),
  });
  assert.equal(out, null);
});

test('returns null when the reject_all_changes step never reached APPLIED (e.g. FAILED) -- nothing to fresh-session-verify', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const out = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s0', 'FAILED'), configSource: noConfigSource,
    createDriver: driverFactory(noPendingChanges), loadPlaywright: null, gate: createSessionGate(),
  });
  assert.equal(out, null);
});

test('VERIFIED: a dispatched reject_all_changes step + a fresh read seeing 0 pending changes -> VERIFIED, freshSessionCount: 0', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const out = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource,
    createDriver: driverFactory(noPendingChanges), loadPlaywright: null, gate: createSessionGate(),
  });
  assert.equal(out.status, 'VERIFIED');
  assert.equal(out.freshSessionCount, 0);
  assert.equal(out.failureReason, null);
  assert.ok(out.overheadMs >= 0);
  assert.deepEqual(out.operationIds, ['s0']);
});

// GH #479 U6 condition 4's own LIVE negative control, reproduced here through the fake transport:
// a reject_all, where the fresh read SEES remaining changes (a new tracked write on the same
// copy, or -- as here -- a fixture deliberately left non-empty) -> MISMATCH, never VERIFIED.
test('MISMATCH (condition 4 negative control): a dispatched reject_all_changes step + a fresh read seeing 1 remaining pending change -> MISMATCH, freshSessionCount: 1, named failureReason', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const out = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource,
    createDriver: driverFactory(onePendingChange), loadPlaywright: null, gate: createSessionGate(),
  });
  assert.equal(out.status, 'MISMATCH');
  assert.equal(out.freshSessionCount, 1);
  assert.equal(out.failureReason, 'fresh-session-sees-remaining-tracked-changes');
  assert.deepEqual(out.operationIds, ['s0']);
});

test('reject_all_changes step id defaults to "s<index>" the SAME way plan() already does -- a caller-omitted id is still matched', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'rewrite_paragraph' }, { intent: 'reject_all_changes', expectedCount: 1 }] } };
  const out = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s1', 'APPLIED'), configSource: noConfigSource,
    createDriver: driverFactory(noPendingChanges), loadPlaywright: null, gate: createSessionGate(),
  });
  assert.equal(out.status, 'VERIFIED');
});

// condition 2: the fresh session could not be opened at all -> UNCERTAIN, named 'open-failed' --
// never promoted to VERIFIED and never demoted to a certain MISMATCH.
test('UNCERTAIN (condition 2): the session gate refuses a lease -> UNCERTAIN, never VERIFIED and never MISMATCH', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const busyGate = { tryEnter: () => null };
  const out = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource,
    createDriver: driverFactory(noPendingChanges), loadPlaywright: null, gate: busyGate,
  });
  assert.equal(out.status, 'UNCERTAIN');
  assert.equal(out.freshSessionCount, null);
  assert.equal(out.failureReason, 'open-failed');
  assert.deepEqual(out.operationIds, ['s0']); // review fix point 1: travels with the result even on the busy-gate path
});

test('UNCERTAIN (condition 2): driver.open() itself fails -> UNCERTAIN, named "open-failed"', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const gate = createSessionGate();
  const createDriver = () => ({ open: async () => ({ ok: false, detail: 'boom' }), close: async () => {}, dispatch: async () => ({ ok: false }) });
  const out = await runRejectAllFreshSessionVerify({ v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource, createDriver, loadPlaywright: null, gate });
  assert.equal(out.status, 'UNCERTAIN');
  assert.equal(out.failureReason, 'open-failed');
  assert.deepEqual(out.operationIds, ['s0']);
});

// review fix #ref point 2: a throwing createDriver/driver.open/readOnce must NOT escape this
// function (which would discard an already-successful write's own receipt entirely) -- it
// becomes UNCERTAIN, named 'fresh-session-threw', the raw error message never carried, and the
// lease is still released (the NEG. control below: a second call on the SAME gate still works).
test('UNCERTAIN (review fix #ref.2): driver.open() THROWS -> caught, UNCERTAIN, named "fresh-session-threw", no raw error text, lease released', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const gate = createSessionGate();
  const createDriver = () => ({ open: async () => { throw new Error('boom, a secret detail'); }, close: async () => {}, dispatch: async () => ({ ok: false }) });
  const out = await runRejectAllFreshSessionVerify({ v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource, createDriver, loadPlaywright: null, gate });
  assert.equal(out.status, 'UNCERTAIN');
  assert.equal(out.failureReason, 'fresh-session-threw');
  assert.doesNotMatch(JSON.stringify(out), /boom|secret detail/);
  // the lease WAS released despite the throw -- a later call on the same gate is not left BUSY
  const second = await runRejectAllFreshSessionVerify({
    v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource, createDriver: driverFactory(noPendingChanges), loadPlaywright: null, gate,
  });
  assert.equal(second.status, 'VERIFIED');
});

test('UNCERTAIN (review fix #ref.2): createDriver() itself THROWS (before any driver exists to close) -> still caught, UNCERTAIN, lease released', async () => {
  const v = { fileId: FILE, task: { steps: [{ intent: 'reject_all_changes', expectedCount: 1 }] } };
  const gate = createSessionGate();
  const createDriver = () => { throw new Error('boom'); };
  const out = await runRejectAllFreshSessionVerify({ v, final: finalWith('s0', 'APPLIED'), configSource: noConfigSource, createDriver, loadPlaywright: null, gate });
  assert.equal(out.status, 'UNCERTAIN');
  assert.equal(out.failureReason, 'fresh-session-threw');
});

// ---- applyFreshSessionVerify -------------------------------------------------------------------

const baseReceipt = (operations = [{ id: 's0', status: 'APPLIED' }]) =>
  ({ ok: true, persistence: { outcome: 'SUCCESS', state: 'EDITOR_CLEAN' }, operations });

test('applyFreshSessionVerify: fsv === null changes nothing', () => {
  const r = baseReceipt();
  assert.deepEqual(applyFreshSessionVerify(r, null), r);
});

test('applyFreshSessionVerify: VERIFIED is additive only -- ok/code/reason untouched, persistence.freshSessionVerify carries the result, operations UNTOUCHED', () => {
  const r = baseReceipt();
  const fsv = { status: 'VERIFIED', freshSessionCount: 0, overheadMs: 5, failureReason: null, operationIds: ['s0'] };
  const out = applyFreshSessionVerify(r, fsv);
  assert.equal(out.ok, true);
  assert.equal(out.code, undefined);
  assert.deepEqual(out.persistence.freshSessionVerify, fsv);
  // the original persistence fields survive the merge
  assert.equal(out.persistence.state, 'EDITOR_CLEAN');
  assert.deepEqual(out.operations, [{ id: 's0', status: 'APPLIED' }]); // VERIFIED touches nothing on operations[] at all
  assert.equal(out.preservation, undefined); // and never touches preservation either
});

// review fix (second pass, #ref): the FIRST placement (receipt.preservation.notProven) was on
// the wrong axis -- preservation is L3 ("did everything ELSE stay unchanged"), this is an
// L1/write-semantics gap ("was THIS step's own effect measured"). The named entry now goes on
// the reject_all_changes step's OWN `operations[i].semanticsNotProven` (matched by
// `fsv.operationIds`, the SAME X-O08-7 axis `mapExecutionResult` already uses for other
// families' whole-task-check gaps) -- `ok` stays untouched (condition 2: "SOHA sima ok:true" is
// satisfied by the named entry's PRESENCE, not by flipping the boolean).
test('applyFreshSessionVerify: UNCERTAIN leaves ok untouched (condition 2), adds a named entry to the MATCHED step\'s operations[].semanticsNotProven, and NEVER touches preservation', () => {
  const r = baseReceipt();
  const fsv = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: 3, failureReason: 'open-failed', operationIds: ['s0'] };
  const out = applyFreshSessionVerify(r, fsv);
  assert.equal(out.ok, true); // untouched -- the dispatch's own success still stands
  assert.equal(out.code, undefined);
  assert.equal(out.persistence.freshSessionVerify.status, 'UNCERTAIN');
  assert.deepEqual(out.operations[0].semanticsNotProven, ['reject-all-post-state-not-measured:open-failed']);
  assert.equal(out.preservation, undefined); // BAJTRA valtozatlan -- this axis is never touched
});

test('applyFreshSessionVerify: UNCERTAIN preserves any PRE-EXISTING operations[i].semanticsNotProven entries -- appends, never overwrites', () => {
  const r = baseReceipt([{ id: 's0', status: 'APPLIED', semanticsNotProven: ['some-other-axis'] }]);
  const fsv = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: 3, failureReason: 'fresh-session-threw', operationIds: ['s0'] };
  const out = applyFreshSessionVerify(r, fsv);
  assert.deepEqual(out.operations[0].semanticsNotProven, ['some-other-axis', 'reject-all-post-state-not-measured:fresh-session-threw']);
});

test('applyFreshSessionVerify: UNCERTAIN only touches the MATCHED operation -- a sibling step in the same receipt is left byte-identical', () => {
  const r = baseReceipt([{ id: 's0', status: 'APPLIED' }, { id: 's1', status: 'SATISFIED' }]);
  const fsv = { status: 'UNCERTAIN', freshSessionCount: null, overheadMs: 3, failureReason: 'open-failed', operationIds: ['s0'] };
  const out = applyFreshSessionVerify(r, fsv);
  assert.deepEqual(out.operations[0].semanticsNotProven, ['reject-all-post-state-not-measured:open-failed']);
  assert.deepEqual(out.operations[1], { id: 's1', status: 'SATISFIED' });
});

test('applyFreshSessionVerify: MISMATCH flips ok:false, sets the named code and a reason that carries the count', () => {
  const r = baseReceipt();
  const fsv = { status: 'MISMATCH', freshSessionCount: 3, overheadMs: 7, failureReason: 'fresh-session-sees-remaining-tracked-changes' };
  const out = applyFreshSessionVerify(r, fsv);
  assert.equal(out.ok, false);
  assert.equal(out.code, 'FRESH_SESSION_REJECT_MISMATCH');
  assert.match(out.reason, /3 remaining tracked change/);
  assert.deepEqual(out.persistence.freshSessionVerify, fsv);
});

test('applyFreshSessionVerify: MISMATCH on a receipt that was already ok:false stays ok:false and still carries the fresh-session evidence', () => {
  const r = { ok: false, code: 'OPERATION_FAILED', reason: 'something else failed', persistence: { outcome: 'SUCCESS', state: 'EDITOR_CLEAN' } };
  const fsv = { status: 'MISMATCH', freshSessionCount: 1, overheadMs: 2, failureReason: 'fresh-session-sees-remaining-tracked-changes' };
  const out = applyFreshSessionVerify(r, fsv);
  assert.equal(out.ok, false);
  assert.equal(out.code, 'FRESH_SESSION_REJECT_MISMATCH'); // the fresh-session finding is the one reported, the SAME override rule applyStoredContentVerify's own MISMATCH branch already follows
  assert.deepEqual(out.persistence.freshSessionVerify, fsv);
});
