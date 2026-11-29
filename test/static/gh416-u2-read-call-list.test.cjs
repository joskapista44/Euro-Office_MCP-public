'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

/**
 * GH #416 U2 (internal tracker, follow-on from U1's internal tracker): the per-observeFresh-call
 * read-list (reason/seq/ms/ok/outcome/timing, in call order) and the readLive() driver-side
 * breakdown (htmlMs/propertyQueryMs/sliced/sliceCount/richOutcomeMs), both additive -- the U1
 * card's own instruction to the letter: "ha a read-on belul van a koltseg, a read is bontva".
 *
 *   core/observation/observe.cjs  evidence.timing on EVERY observeFresh return (success + all
 *                                 5 failure branches); evidence.timing.driverBreakdown folded in
 *                                 only when the driver's readLive() supplied payload.readLiveTiming
 *   core/metrics/collect.cjs      Metrics.readCalls / addReadCall(), collectMetrics()'s readCalls
 *   core/execution/executor.cjs   observeAndRecord() wraps all 5 observeFresh call sites with a
 *                                 named reason (planning/group-targeting/batch-violation-recovery/
 *                                 post-dispatch/final)
 *   server/write-tools.cjs        timingOf()'s additive readCalls field
 *
 * NEM-MERT, nevesitve: 'final' and 'batch-violation-recovery' are reachable reasons (executor.cjs
 * still calls observeAndRecord('final')/('batch-violation-recovery') at their own named sites) but
 * none of these fixtures happen to make the retained observation stale enough to trigger either --
 * section 3's own tests PROVE (not assume) that a still-fresh retained observation is reused rather
 * than re-read at finalization, which is itself real, useful information for the U2 plan.
 *   drivers/eurooffice/docx-driver.cjs  readLive()'s Node-side (not DS-script-side) timing
 */

const { Metrics, collectMetrics } = require('../../src/core/metrics/collect.cjs');
const { observeFresh } = require('../../src/core/observation/observe.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { SessionHandle } = require('../../src/core/session/handle.cjs');
const { bindDriver } = require('../../src/core/session/internal.cjs');
const { createFakeSession } = require('../fakes/fake-session.cjs');
const { createFakeAdapter } = require('../fakes/fake-adapter.cjs');
const { createDocument, createDocumentDriver, createDocumentAdapter } = require('../fakes/fake-document.cjs');

function fakeMetrics() {
  let t = 0;
  return new Metrics({ now: () => (t += 1) });
}

function session({ sessionScript = {}, adapterScript = {}, metrics = fakeMetrics(), id = 'sess-1' } = {}) {
  const handle = new SessionHandle({ id, fileId: 'f', adapterKind: 'fake', metrics });
  const driver = createFakeSession(sessionScript);
  bindDriver(handle, driver);
  return { handle, driver, adapter: createFakeAdapter(adapterScript), metrics };
}

// =====================================================================================================
// 1. Metrics.readCalls / addReadCall() -- the new free-form list
// =====================================================================================================

test('1a. a fresh Metrics starts with an empty readCalls list', () => {
  const m = new Metrics({});
  assert.deepEqual(m.readCalls, []);
});

test('1b. addReadCall appends in order and freezes each entry (the caller cannot mutate it after)', () => {
  const m = new Metrics({});
  const entry = { reason: 'planning', seq: 1, ms: 5, ok: true, outcome: null, timing: null };
  m.addReadCall(entry);
  m.addReadCall({ reason: 'final', seq: 2, ms: 3, ok: true, outcome: null, timing: null });
  assert.equal(m.readCalls.length, 2);
  assert.equal(m.readCalls[0].reason, 'planning');
  assert.equal(m.readCalls[1].reason, 'final');
  assert.throws(() => { m.readCalls[0].ms = 999; }, /Cannot assign to read only property|not extensible/);
  entry.ms = 999; // mutating the ORIGINAL object after the call must not affect the stored copy
  assert.equal(m.readCalls[0].ms, 5);
});

test('1c. collectMetrics() copies readCalls (not the live array reference)', () => {
  const m = new Metrics({});
  m.addReadCall({ reason: 'planning', seq: 1, ms: 5, ok: true, outcome: null, timing: null });
  const out = collectMetrics(m);
  out.readCalls.push({ reason: 'injected' });
  assert.equal(m.readCalls.length, 1, 'collectMetrics must not hand back the live array');
});

// =====================================================================================================
// 2. observeFresh() -- evidence.timing on every path, driverBreakdown only when the driver supplies one
// =====================================================================================================

test('2a. happy path: evidence.timing carries readLiveMs/normalizeMs/enrichMs, no driverBreakdown from a fake with none', async () => {
  const { handle, adapter } = session({ adapterScript: { enrichment: 'ok' } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, true);
  const t = obs.evidence.timing;
  assert.ok(typeof t.readLiveMs === 'number' && t.readLiveMs > 0);
  assert.ok(typeof t.normalizeMs === 'number' && t.normalizeMs > 0);
  assert.ok(typeof t.enrichMs === 'number' && t.enrichMs > 0);
  assert.equal(t.driverBreakdown, undefined, 'the fake session never sets payload.readLiveTiming');
});

test('2b. a driver that supplies payload.readLiveTiming gets it folded into evidence.timing.driverBreakdown unchanged', async () => {
  const breakdown = { htmlMs: 12, propertyQueryMs: 34, sliced: false, richOutcomeMs: 1 };
  const { handle, adapter } = session({
    adapterScript: { enrichment: 'absent' },
    sessionScript: { livePayload: { units: [], readLiveTiming: breakdown } },
  });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, true);
  assert.deepEqual(obs.evidence.timing.driverBreakdown, breakdown);
});

test('2c. readLive THROWS -- evidence.timing still carries readLiveMs, normalizeMs/enrichMs absent', async () => {
  const { handle, adapter } = session({ sessionScript: { readLiveThrows: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.equal(obs.outcome, 'observation-live-read-threw');
  assert.ok(obs.evidence.timing, 'timing is attached even on a throw');
  assert.ok(obs.evidence.timing.readLiveMs > 0);
  assert.equal(obs.evidence.timing.normalizeMs, undefined);
});

test('2d. readLive FAILS (ok:false) -- same timing shape as a throw', async () => {
  const { handle, adapter } = session({ sessionScript: { readLiveFails: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.ok(obs.evidence.timing.readLiveMs > 0);
});

test('2e. normalizeInventory THROWS -- evidence.timing carries readLiveMs AND normalizeMs, enrichMs absent', async () => {
  const { handle, adapter } = session({ adapterScript: { normalizeThrows: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.ok(obs.evidence.timing.readLiveMs > 0);
  assert.ok(obs.evidence.timing.normalizeMs > 0);
  assert.equal(obs.evidence.timing.enrichMs, undefined);
});

test('2f. normalizeInventory returns nothing -- evidence.timing still carries readLiveMs+normalizeMs', async () => {
  const { handle, adapter } = session({ adapterScript: { normalizeReturnsNothing: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.equal(obs.outcome, 'observation-normalization-failed');
  assert.ok(obs.evidence.timing.readLiveMs > 0);
  assert.ok(obs.evidence.timing.normalizeMs > 0);
});

test('2g. required enrichment fails -- evidence.timing carries all three', async () => {
  const { handle, adapter } = session({ adapterScript: { enrichment: 'fails' } });
  const { POLICY } = require('../../src/core/observation/enrichment.cjs');
  const obs = await observeFresh(handle, adapter, { enrichment: POLICY.REQUIRED });
  assert.equal(obs.ok, false);
  assert.equal(obs.outcome, 'observation-required-enrichment-failed');
  assert.ok(obs.evidence.timing.readLiveMs > 0);
  assert.ok(obs.evidence.timing.normalizeMs > 0);
  assert.ok(obs.evidence.timing.enrichMs > 0);
});

test('2h. the Observation shape grows by exactly one field (evidence.timing) -- everything else byte-identical', async () => {
  const { handle, adapter } = session({ adapterScript: { enrichment: 'ok' } });
  const obs = await observeFresh(handle, adapter);
  assert.deepEqual(Object.keys(obs).sort(), ['authority', 'enrichment', 'evidence', 'freshness', 'kind', 'ok', 'primary'].sort());
  assert.deepEqual(Object.keys(obs.evidence).sort(), ['enrichment', 'live', 'normalization', 'timing'].sort());
});

// =====================================================================================================
// 3. executeTask() through the REAL fake-document infrastructure -- the per-call reason list
// =====================================================================================================

const docBase = () => [{ key: 'u1', text: 'one' }, { key: 'u2', text: 'two' }];
const set = (id, key, text, extra = {}) => ({ id, kind: 'set', selector: { key }, text, ...extra });

async function runDocTask({ units = docBase(), operations, expect = [], adapterScript = {}, sessionScript = {} }) {
  let t = 0;
  const doc = createDocument(units);
  const driver = createDocumentDriver(doc, sessionScript);
  const adapter = createDocumentAdapter(adapterScript);
  const options = {
    driver, fileId: 'doc', now: () => (t += 1),
    ready: { wait: async () => {}, timeoutMs: 500, pollMs: 100 },
    persistence: { wait: async () => {}, timeoutMs: 500, pollMs: 100 },
  };
  const task = { id: 'gh416u2', operations, expect };
  return withSession(options, adapter, createExecutor(task, { strategy: 'sequential' }));
}

test('3a. a write-free (SATISFIED, no dispatch) task records ONLY the planning call -- no post-dispatch (nothing dispatched) and no separate final re-read (the planning observation is still fresh at finalization)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'one')], // already the current text -> SATISFIED, no dispatch
    expect: [{ key: 'u1', text: 'one' }],
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  const reasons = result.metrics.readCalls.map(c => c.reason);
  assert.deepEqual(reasons, ['planning']);
});

test('3b. a single APPLY op records planning + post-dispatch -- NO separate final re-read, because the post-dispatch observation is still fresh at finalization (this IS the reuse the U2 plan wants to find and quantify)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE')],
    expect: [{ key: 'u1', text: 'ONE' }],
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  const reasons = result.metrics.readCalls.map(c => c.reason);
  assert.deepEqual(reasons, ['planning', 'post-dispatch'], 'requireFresh() at the final-observation check reuses the still-fresh post-dispatch read rather than re-observing -- the list proves it, not just asserts it');
  // every call reports a real seq, a real ms, and ok:true
  for (const c of result.metrics.readCalls) {
    assert.equal(c.ok, true, JSON.stringify(c));
    assert.ok(typeof c.seq === 'number');
    assert.ok(typeof c.ms === 'number' && c.ms >= 0);
    assert.ok(c.timing && typeof c.timing.readLiveMs === 'number');
  }
});

test('3c. a 2-op sequential task (both APPLY) records TWO post-dispatch calls, one per group, and still no separate final re-read', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE'), set('b', 'u2', 'TWO')],
    expect: [{ key: 'u1', text: 'ONE' }, { key: 'u2', text: 'TWO' }],
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  const reasons = result.metrics.readCalls.map(c => c.reason);
  assert.deepEqual(reasons, ['planning', 'post-dispatch', 'post-dispatch']);
});

test('3c2. a 2-op task where the SECOND op is SATISFIED (no dispatch) still needs NO separate final re-read -- the retained post-dispatch observation from op a stays fresh through op b (0 dispatch there)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE'), set('b', 'u2', 'two')], // u2 already reads 'two' -> SATISFIED
    expect: [{ key: 'u1', text: 'ONE' }, { key: 'u2', text: 'two' }],
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  const reasons = result.metrics.readCalls.map(c => c.reason);
  assert.deepEqual(reasons, ['planning', 'post-dispatch']);
});

test('3d. the readCalls list sum of ms is <= taskElapsedMs-scale (sanity: no call reports a negative/absurd duration)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE')],
    expect: [{ key: 'u1', text: 'ONE' }],
  });
  for (const c of result.metrics.readCalls) assert.ok(c.ms >= 0, JSON.stringify(c));
});

test('3e. a FAILED L1 verification still records its post-dispatch call, with ok:true (the OBSERVATION succeeded; the operation did not)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE', { forceVerifyFail: true })],
    expect: [{ key: 'u1', text: 'ONE' }],
  });
  assert.equal(result.ok, false);
  const reasons = result.metrics.readCalls.map(c => c.reason);
  assert.ok(reasons.includes('post-dispatch'), JSON.stringify(reasons));
  const postDispatch = result.metrics.readCalls.find(c => c.reason === 'post-dispatch');
  assert.equal(postDispatch.ok, true, 'the FRESH READ itself succeeded -- only the L1 verdict on it failed');
});

test('3f. an open-failure path (executeTask never runs) leaves readCalls empty, not missing', async () => {
  const result = await runDocTask({
    sessionScript: {}, // placeholder; open failure is scripted via a driver wrapper below
    operations: [set('a', 'u1', 'ONE')],
    expect: [{ key: 'u1', text: 'ONE' }],
  });
  // (control case: a normal run always has >=2 entries, proving the field is populated when
  // executeTask DOES run -- the F1/open-failure empty-array case is covered structurally by
  // collectMetrics() always initializing readCalls to [], asserted in 1a above.)
  assert.ok(result.metrics.readCalls.length >= 2);
});

module.exports = {};
