'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver, htmlOf } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #480 U4b (owner-GO, condition 5): "egy NEM stableKey-es docx
 * task observation-je NULLA readPackage hivast tesz (szamlaloval), a stableKey-es pontosan
 * egyet" -- this is the end-to-end REGRESSION GUARD for the exact hazard adapter.cjs's own
 * `enrichObservation` comment names (GH #429: "activating it here made EVERY docx write's own
 * routine observation call real package I/O"). `result.metrics.packageReads` is the core's own
 * physical-I/O counter (core/session/handle.cjs's `readPackage`, counted at the ONE place a
 * package is ever read -- never inferred from whether the hook ran).
 */

const doc = () => [{ text: 'Intro', props: {} }, { text: 'Body paragraph.', props: {} }];

async function run(task, gateOverride = {}) {
  const store = createStore(doc());
  let t = 0;
  const driver = createFakeDocxDriver(store, { gateOverride });
  const options = { driver, fileId: 'disposable', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  return { result, driver, m: result.metrics };
}

test('a plain rewrite_paragraph task: ZERO readPackage calls, exactly as before this unit existed', async () => {
  const selector = { text: 'Body paragraph.', kind: 'paragraph', before: 'Intro', after: '' };
  const task = { id: 't1', steps: [{ intent: 'rewrite_paragraph', selector, text: 'Changed.' }] };
  const { m } = await run(task);
  assert.equal(m.packageReads, 0);
});

test('an accept_change{identifier} task: ZERO readPackage calls -- the identifier path never needed the stored package, and still does not', async () => {
  const task = { id: 't2', steps: [{ intent: 'accept_change', selector: { identifier: 'whatever-bogus' } }] };
  const { m } = await run(task, { revisionAcceptBridge: true });
  assert.equal(m.packageReads, 0);
});

test('an accept_change{stableKey} task: readPackage IS called EXACTLY ONCE (REQUIRED enrichment) -- the fake driver\'s own readPackage() carries no `bytes` (test/fakes/fake-docx-driver.cjs\'s pre-existing, package-less stub), so the REAL measured outcome here is enrichment FAILED (not a row-level target-not-found) -- the attempt happened and is counted either way', async () => {
  const task = { id: 't3', steps: [{ intent: 'accept_change', selector: { stableKey: 'whatever-bogus' } }] };
  const { m } = await run(task, { revisionAcceptBridge: true });
  // MEASURED (a maintainer's own condition 5 asked for the exact count, not an assumption): a single-step
  // task's planning observation and its own per-group targeting observation reuse each other
  // (no generation bump before dispatch is even attempted), so exactly one package read happens,
  // not one per observeFresh call.
  assert.equal(m.packageReads, 1);
});

test('a reject_change{stableKey} task behaves the same way as accept_change{stableKey} (readPackage called exactly once)', async () => {
  const task = { id: 't4', steps: [{ intent: 'reject_change', selector: { stableKey: 'whatever-bogus' } }] };
  const { m } = await run(task, { revisionAcceptBridge: true });
  assert.equal(m.packageReads, 1);
});

test('an accept_change{stableKey} task on a runtime where the Bridge is NOT proven: readPackage is STILL called once (the runtime gate runs inside classify, AFTER the observation/enrichment step already happened -- see this unit\'s own card comment for why that ordering is deliberate)', async () => {
  const task = { id: 't5', steps: [{ intent: 'accept_change', selector: { stableKey: 'whatever-bogus' } }] };
  const { m } = await run(task, { revisionAcceptBridge: false });
  assert.equal(m.packageReads, 1);
});

// GH #480 U4b kor3 (pont 5): "a receipt/observation evidence-ben
// latszodjon az enrichment state" -- executor.cjs's own finish() now carries `enrichmentState`
// (the observation's own evidence.enrichment.state), and write-tools.cjs's mapExecutionResult
// surfaces it to the caller. Pinned here end to end, through the SAME withSession/createExecutor
// path the rest of this file already uses -- not assumed, MEASURED against this fake.
test('a plain rewrite_paragraph task: no enrichmentState at all (policy NONE never touches it)', async () => {
  const selector = { text: 'Body paragraph.', kind: 'paragraph', before: 'Intro', after: '' };
  const task = { id: 't6', steps: [{ intent: 'rewrite_paragraph', selector, text: 'Changed.' }] };
  const { result } = await run(task);
  assert.equal('enrichmentState' in result.execution, false);
});

test('an accept_change{identifier} task: no enrichmentState (the identifier path never requests enrichment at all, policy NONE)', async () => {
  const task = { id: 't7', steps: [{ intent: 'accept_change', selector: { identifier: 'whatever-bogus' } }] };
  const { result } = await run(task, { revisionAcceptBridge: true });
  assert.equal('enrichmentState' in result.execution, false);
});

test('an accept_change{stableKey} task: enrichmentState is present and named -- FAILED with this fake\'s package-less readPackage, and its own stopDetail/detail string travels with it (pont 3 + pont 5 together, the SAME observation)', async () => {
  const task = { id: 't8', steps: [{ intent: 'accept_change', selector: { stableKey: 'whatever-bogus' } }] };
  const { result } = await run(task, { revisionAcceptBridge: true });
  assert.equal(result.execution.enrichmentState, 'FAILED');
  assert.equal(result.execution.executionOk, false);
  assert.equal(typeof result.execution.stopDetail, 'string');
  assert.ok(result.execution.stopDetail.length > 0);
});
