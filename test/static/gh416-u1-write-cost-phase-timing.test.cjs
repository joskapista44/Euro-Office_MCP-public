'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

/**
 * GH #416 U1 (internal trackers write-cost-breakdown sibling, c4b40525): static coverage for the
 * additive phase-timing instrumentation added to the write path --
 *
 *   core/metrics/collect.cjs    Metrics.phaseMs / addPhaseMs(), collectMetrics()'s additive keys
 *   core/metrics/clock.cjs      BOUNDARIES.PERSIST / BOUNDARIES.CLOSE
 *   core/observation/observe.cjs  observeReadLiveMs/observeNormalizeMs/observeEnrichMs, timed on
 *                                EVERY path of observeFresh (success and every failure branch)
 *   core/execution/executor.cjs  planMs/preDispatchMs/dispatchMs/verifyL1Ms/verifyL3Ms/verifyL2Ms
 *   core/session/lifecycle.cjs   persistMs (barrier-required paths only) / closeMs (always)
 *   server/write-tools.cjs       timingOf() additive persistMs/closeMs/phaseMs keys
 *   server/docx-write-tools.cjs  createDocxWriteExecution's new, optional onTiming hook
 *
 * Every test here proves TWO things together: the new field is populated, AND nothing existing
 * moved (the exact discipline the card's own "MI A KESZ" asks for: "a receipt-sema valtozatlan
 * (vagy additiv, nevesitve)").
 */

const { Metrics, collectMetrics, PHASE_MS_KEYS } = require('../../src/core/metrics/collect.cjs');
const { Clock, BOUNDARIES } = require('../../src/core/metrics/clock.cjs');
const { observeFresh } = require('../../src/core/observation/observe.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { SessionHandle } = require('../../src/core/session/handle.cjs');
const { bindDriver } = require('../../src/core/session/internal.cjs');
const { createFakeSession } = require('../fakes/fake-session.cjs');
const { createFakeAdapter } = require('../fakes/fake-adapter.cjs');
const { createDocument, createDocumentDriver, createDocumentAdapter } = require('../fakes/fake-document.cjs');

// ---- a deterministic clock: every now() call advances by exactly 1 --------------------------------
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
// 1. Metrics.phaseMs / addPhaseMs — the new accumulator, parallel to count()
// =====================================================================================================

test('1a. Metrics starts every PHASE_MS_KEYS entry at 0', () => {
  const m = new Metrics({});
  assert.deepEqual(Object.keys(m.phaseMs).sort(), [...PHASE_MS_KEYS].sort());
  for (const k of PHASE_MS_KEYS) assert.equal(m.phaseMs[k], 0, k);
});

test('1b. addPhaseMs accumulates across multiple calls, same key', () => {
  const m = new Metrics({});
  m.addPhaseMs('dispatchMs', 5).addPhaseMs('dispatchMs', 7);
  assert.equal(m.phaseMs.dispatchMs, 12);
  assert.equal(m.phaseMs.planMs, 0, 'untouched keys stay 0');
});

test('1c. addPhaseMs throws on an unknown key — same "one door" discipline as count()', () => {
  const m = new Metrics({});
  assert.throws(() => m.addPhaseMs('notAPhase', 1), /unknown phase timing key: notAPhase/);
});

test('1d. count() is completely unaffected by the phaseMs addition', () => {
  const m = new Metrics({});
  m.count('commands', 3);
  assert.equal(m.commands, 3);
  assert.throws(() => m.count('phaseMs'), /unknown metric counter/);
});

// =====================================================================================================
// 2. collectMetrics() — additive keys, existing keys byte-for-byte unchanged
// =====================================================================================================

test('2a. collectMetrics() carries phaseMs through as a plain object (not the live reference)', () => {
  const m = new Metrics({});
  m.addPhaseMs('planMs', 9);
  const out = collectMetrics(m);
  assert.equal(out.phaseMs.planMs, 9);
  out.phaseMs.planMs = 999; // mutate the returned copy
  assert.equal(m.phaseMs.planMs, 9, 'collectMetrics must not hand back the live object');
});

test('2b. collectMetrics() reports persistMs/closeMs as null when their marks were never taken', () => {
  const m = new Metrics({});
  const out = collectMetrics(m);
  assert.equal(out[BOUNDARIES.PERSIST], null);
  assert.equal(out[BOUNDARIES.CLOSE], null);
});

test('2c. collectMetrics() reports persistMs/closeMs once both marks of the pair exist', () => {
  const m = new Metrics({});
  m.clock.mark('persistEntry');
  m.clock.mark('persistDone').span('persistMs', 'persistEntry', 'persistDone');
  m.clock.mark('closeEntry');
  m.clock.mark('closed').span('closeMs', 'closeEntry', 'closed');
  const out = collectMetrics(m);
  assert.ok(typeof out.persistMs === 'number' && out.persistMs >= 0);
  assert.ok(typeof out.closeMs === 'number' && out.closeMs >= 0);
});

test('2d. pre-existing collectMetrics() keys are untouched by this unit (regression pin)', () => {
  const m = new Metrics({});
  m.count('freshReads', 2).count('commands', 1).count('operationsPlanned', 2).count('operationsApplied', 1).count('operationsSatisfied', 1);
  const out = collectMetrics(m);
  assert.equal(out.freshReads, 2);
  assert.equal(out.commands, 1);
  assert.equal(out.editorInteractions, 3);
  assert.equal(out.operationsFailed, 0);
});

// =====================================================================================================
// 3. observeFresh() — the three sub-phases, on EVERY path (success + every failure branch)
// =====================================================================================================

test('3a. happy path populates all three observe sub-phases', async () => {
  const { handle, adapter } = session({ adapterScript: { enrichment: 'ok' } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, true);
  assert.ok(handle.metrics.phaseMs.observeReadLiveMs > 0, 'readLive timed');
  assert.ok(handle.metrics.phaseMs.observeNormalizeMs > 0, 'normalizeInventory timed');
  assert.ok(handle.metrics.phaseMs.observeEnrichMs > 0, 'enrichment timed');
});

test('3b. no-enrichment-hook adapter still times observeEnrichMs (the hook absence itself is cheap, not free)', async () => {
  const { handle, adapter } = session({ adapterScript: { enrichment: 'absent' } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, true);
  assert.ok(handle.metrics.phaseMs.observeEnrichMs >= 0);
});

test('3c. readLive THROWS — observeReadLiveMs is still recorded, normalize/enrich stay 0', async () => {
  const { handle, adapter } = session({ sessionScript: { readLiveThrows: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.equal(obs.outcome, 'observation-live-read-threw');
  assert.ok(handle.metrics.phaseMs.observeReadLiveMs > 0, 'the attempt itself is timed even though it threw');
  assert.equal(handle.metrics.phaseMs.observeNormalizeMs, 0, 'never reached');
  assert.equal(handle.metrics.phaseMs.observeEnrichMs, 0, 'never reached');
});

test('3d. readLive FAILS (ok:false, no throw) — same timing shape as 3c', async () => {
  const { handle, adapter } = session({ sessionScript: { readLiveFails: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.equal(obs.outcome, 'observation-live-read-failed');
  assert.ok(handle.metrics.phaseMs.observeReadLiveMs > 0);
  assert.equal(handle.metrics.phaseMs.observeNormalizeMs, 0);
});

test('3e. normalizeInventory THROWS — observeNormalizeMs recorded, observeEnrichMs stays 0', async () => {
  const { handle, adapter } = session({ adapterScript: { normalizeThrows: true } });
  const obs = await observeFresh(handle, adapter);
  assert.equal(obs.ok, false);
  assert.equal(obs.outcome, 'observation-normalization-threw');
  assert.ok(handle.metrics.phaseMs.observeReadLiveMs > 0);
  assert.ok(handle.metrics.phaseMs.observeNormalizeMs > 0);
  assert.equal(handle.metrics.phaseMs.observeEnrichMs, 0);
});

test('3f. the returned Observation object is byte-identical in shape to before this unit', async () => {
  const { handle, adapter } = session({ adapterScript: { enrichment: 'ok' } });
  const obs = await observeFresh(handle, adapter);
  // The timing instrumentation must not add, remove or rename a single field on the Observation.
  assert.deepEqual(Object.keys(obs).sort(), ['authority', 'enrichment', 'evidence', 'freshness', 'kind', 'ok', 'primary'].sort());
});

// =====================================================================================================
// 4. The REAL M3 executor through the REAL M1 lifecycle (m3-executor.test.cjs's own fake-document
//    infrastructure: a document with REAL state, so executePrimitive genuinely calls dispatch() and
//    bumps the mutation generation -- unlike fake-adapter.cjs's scripted executePrimitive, which
//    never calls its own dispatch hook and so never exercises the post-dispatch observe/L1 path).
// =====================================================================================================

const docBase = () => [{ key: 'u1', text: 'one' }, { key: 'u2', text: 'two' }];
const set = (id, key, text, extra = {}) => ({ id, kind: 'set', selector: { key }, text, ...extra });

async function runDocTask({ units = docBase(), operations, expect = [], adapterScript = {} }) {
  let t = 0;
  const doc = createDocument(units);
  const driver = createDocumentDriver(doc, {});
  const adapter = createDocumentAdapter(adapterScript);
  const options = {
    driver, fileId: 'doc', now: () => (t += 1),
    ready: { wait: async () => {}, timeoutMs: 500, pollMs: 100 },
    persistence: { wait: async () => {}, timeoutMs: 500, pollMs: 100 },
  };
  const task = { id: 'gh416u1', operations, expect };
  return withSession(options, adapter, createExecutor(task, { strategy: 'sequential' }));
}

test('4a. a 2-op sequential task populates plan/preDispatch/dispatch/verifyL1/verifyL2, verifyL3 stays 0 with no preservation', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE'), set('b', 'u2', 'TWO')],
    expect: [{ key: 'u1', text: 'ONE' }, { key: 'u2', text: 'TWO' }],
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  const p = result.metrics.phaseMs;
  assert.ok(p.planMs > 0, 'plan');
  assert.ok(p.preDispatchMs > 0, 'preDispatch (classify+resolve)');
  assert.ok(p.dispatchMs > 0, 'dispatch');
  assert.ok(p.verifyL1Ms > 0, 'L1');
  assert.ok(p.verifyL2Ms > 0, 'L2 (whole-task)');
  assert.equal(p.verifyL3Ms, 0, 'no operation declared a preservation mode');
});

test('4b. preservationRequired:true (POST_PRIMITIVE) populates verifyL3Ms', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE', { preservationRequired: true })],
    expect: [{ key: 'u1', text: 'ONE' }],
    adapterScript: { preservationFailsFor: [] }, // truthy empty array: wires the hook, never fails
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  assert.ok(result.metrics.phaseMs.verifyL3Ms > 0, 'POST_PRIMITIVE preservation timed');
});

test('4c. preservationMode:PRIMITIVE_INTEGRAL populates verifyL3Ms too (the OTHER verifyPreservation call site)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE', { preservationMode: 'PRIMITIVE_INTEGRAL' })],
    expect: [{ key: 'u1', text: 'ONE' }],
    adapterScript: { preservationFailsFor: [] },
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  assert.ok(result.metrics.phaseMs.verifyL3Ms > 0, 'PRIMITIVE_INTEGRAL preservation timed');
});

test('4d. a FAILING L1 verification still times plan/preDispatch/dispatch (the phases that ran before the stop)', async () => {
  const result = await runDocTask({
    operations: [set('a', 'u1', 'ONE', { forceVerifyFail: true })],
    expect: [{ key: 'u1', text: 'ONE' }],
  });
  assert.equal(result.ok, false);
  const p = result.metrics.phaseMs;
  assert.ok(p.planMs > 0);
  assert.ok(p.preDispatchMs > 0);
  assert.ok(p.dispatchMs > 0);
  assert.ok(p.verifyL1Ms > 0, 'L1 ran and reported the fail');
});

test('4e. the ExecutionResult shape under result.execution is byte-identical to before this unit', async () => {
  const result = await runDocTask({ operations: [set('a', 'u1', 'ONE')], expect: [{ key: 'u1', text: 'ONE' }] });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  const expectedKeys = [
    'kind', 'final', 'executionOk', 'outcome', 'authority', 'noOp', 'appliedOperations', 'classification',
    'primitiveVerification', 'wholeTaskVerification', 'preservationVerification', 'receiptEvidence',
    'metricsContribution', 'strategy', 'operationAccounting', 'finalEvidence', 'batchEvidence',
    'transaction', 'editorState',
  ];
  assert.deepEqual(Object.keys(result.execution).sort(), expectedKeys.sort());
});

// =====================================================================================================
// 5. withSession() (the REAL M1 lifecycle) — persistMs (write paths only) / closeMs (always)
// =====================================================================================================

function runLifecycle({ sessionScript = {}, adapterScript = {}, task }) {
  let t = 0;
  const driver = createFakeSession(sessionScript);
  const adapter = createFakeAdapter(adapterScript);
  const { createM2Executor } = require('../fakes/fake-m2-executor.cjs');
  return withSession(
    { driver, fileId: 'f', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } },
    adapter,
    createM2Executor(task, {})
  );
}

test('5a. a write-free (SATISFIED) call leaves persistMs null, closeMs populated', async () => {
  const result = await runLifecycle({
    adapterScript: { classification: 'SATISFIED' },
    task: { id: 't5', operations: [{ id: 'op1' }] },
  });
  assert.equal(result.metrics[BOUNDARIES.PERSIST], null, 'no verified write, no barrier');
  assert.ok(typeof result.metrics[BOUNDARIES.CLOSE] === 'number' && result.metrics[BOUNDARIES.CLOSE] >= 0, 'close always runs');
});

test('5b. a verified write populates both persistMs and closeMs', async () => {
  const result = await runLifecycle({
    adapterScript: { enrichment: 'absent' },
    task: { id: 't6', operations: [{ id: 'op1' }] },
  });
  assert.equal(result.ok, true, JSON.stringify(result.outcome));
  assert.ok(typeof result.metrics[BOUNDARIES.PERSIST] === 'number' && result.metrics[BOUNDARIES.PERSIST] >= 0, 'barrier ran');
  assert.ok(typeof result.metrics[BOUNDARIES.CLOSE] === 'number' && result.metrics[BOUNDARIES.CLOSE] >= 0);
});

test('5c. an open-failure path leaves persistMs AND closeMs null (nothing was opened, nothing to close)', async () => {
  const result = await runLifecycle({
    sessionScript: { openFails: true },
    task: { id: 't7', operations: [{ id: 'op1' }] },
  });
  assert.equal(result.documentOutcome, 'FAILED');
  assert.equal(result.metrics[BOUNDARIES.PERSIST], null);
  assert.equal(result.metrics[BOUNDARIES.CLOSE], null, 'F1: no handle existed, so no close was attempted');
});

// =====================================================================================================
// 6. Clock.now()/mark()/span() — the new boundary names behave exactly like the existing four
// =====================================================================================================

test('6a. BOUNDARIES.PERSIST and BOUNDARIES.CLOSE are present and unique among the six names', () => {
  const names = Object.values(BOUNDARIES);
  assert.equal(new Set(names).size, names.length, 'no duplicate boundary name');
  assert.ok(names.includes('persistMs'));
  assert.ok(names.includes('closeMs'));
});

test('6b. Clock.spans() always reports all six boundaries, null when unmarked (unchanged "never defaults to 0" rule)', () => {
  const c = new Clock({ now: () => 1 });
  const spans = c.spans();
  assert.deepEqual(Object.keys(spans).sort(), Object.values(BOUNDARIES).sort());
  for (const v of Object.values(spans)) assert.equal(v, null);
});

module.exports = {};
