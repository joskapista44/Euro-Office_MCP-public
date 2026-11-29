'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const { persist } = require('../../../src/core/persistence/barrier.cjs');
const { bindDriver } = require('../../../src/core/session/internal.cjs');
const { SessionHandle } = require('../../../src/core/session/handle.cjs');
const { Metrics } = require('../../../src/core/metrics/collect.cjs');
const { createFakeSession } = require('../../fakes/fake-session.cjs');

function handleWith(script) {
  let t = 0;
  const metrics = new Metrics({ now: () => (t += 1) });
  const handle = new SessionHandle({ id: 'h1', fileId: 'f1', adapterKind: 'fake', metrics });
  const driver = createFakeSession(script);
  bindDriver(handle, driver);
  return { handle, driver, metrics };
}

const opts = { wait: async () => {}, timeoutMs: 500, pollMs: 100 };

test('success: forceSave then canSave false — EDITOR_CLEAN, the driver confirmation carried, never PERSISTED', async () => {
  const { handle, driver } = handleWith({ canSaveSequence: [true, false] });
  const r = await persist(handle, opts);

  assert.equal(r.ok, true);
  assert.equal(r.outcome, 'forceSave-can-save-false');
  assert.equal(r.editorClean, true);
  assert.equal(r.authority, undefined, 'the barrier grants no authority: there is no general PERSISTED');
  assert.deepEqual(r.confirmation, { state: 'confirmed', reason: 'forcesave-confirmed' });
  // a driver without a save observer: nothing is invented for it
  const bare = handleWith({ canSaveSequence: [false], noSaveConfirmation: true });
  assert.deepEqual((await persist(bare.handle, opts)).confirmation, { state: 'unconfirmed', reason: 'driver-provides-no-save-confirmation' });
  assert.equal(driver.calls.forceSave, 1);
  assert.ok(r.reads >= 2, 'the before-probe and at least one poll are counted');
});

test('timeout: canSave never goes false — never reported as persisted', async () => {
  const { handle } = handleWith({ canSaveSequence: [true] });
  const r = await persist(handle, opts);

  assert.equal(r.ok, false);
  assert.equal(r.outcome, 'forceSave-timeout');
  assert.notEqual(r.authority, 'PERSISTED');
  assert.equal(r.authority, 'PRIMITIVE_LIVE_VERIFY_ONLY');
  assert.equal(r.writeAllowed, false);
});

test('unavailable: forceSave refused — fails closed before any polling', async () => {
  const { handle, driver } = handleWith({ forceSaveUnavailable: true });
  const r = await persist(handle, opts);

  assert.equal(r.ok, false);
  assert.equal(r.outcome, 'forceSave-unavailable');
  assert.equal(r.after, null);
  assert.equal(driver.calls.canSave, 1, 'only the before-probe ran');
  assert.equal(r.precondition, null, 'no save-ack observer behind this driver shape -- nothing invented');
});

// GH #478b (LIVE finding, priority U2): a driver WITH a save-ack observer whose OWN precondition
// check refused to even request a save -- distinct from forceSaveUnavailable above (no observer at
// all). confirmationOf() already folds this into its `reason` string; this is the SAME data,
// structured, with `waitedMs`, which confirmationOf() never carried.
test('unavailable (precondition failed): the driver\'s own save-ack precondition reason and waitedMs are carried separately from confirmation', async () => {
  const { handle } = handleWith({ forceSavePreconditionFailed: 'editor-has-unsent-changes' });
  const r = await persist(handle, opts);

  assert.equal(r.ok, false);
  assert.equal(r.outcome, 'forceSave-unavailable');
  assert.deepEqual(r.confirmation, { state: 'unconfirmed', reason: 'precondition:editor-has-unsent-changes' });
  assert.deepEqual(r.precondition, { state: 'unverified', reason: 'editor-has-unsent-changes', waitedMs: 1234 });
});

// GH #478b U7 (alice's root-cause candidate, card comment #ref): the five editor-session
// scalars save-ack.cjs's own readEditorState wiring adds are carried through preconditionOf()
// the SAME additive way saveLock/objectLock/participants already are.
test('precondition editor (alice\'s measured shape): autoSaveGap/canUnlockDocument/isViewMode/collaborative/customizationAutosave pass through unchanged', async () => {
  const editor = { autoSaveGap: 0, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set' };
  const { handle } = handleWith({ forceSavePreconditionFailed: 'editor-has-unsent-changes', forceSavePreconditionEditor: editor });
  const r = await persist(handle, opts);
  assert.deepEqual(r.precondition.editor, editor);
});

test('precondition editor: a failed reader surfaces as a single UNOBSERVABLE string, not a half-filled object -- contrasts the success case above', async () => {
  const { handle } = handleWith({ forceSavePreconditionFailed: 'editor-has-unsent-changes', forceSavePreconditionEditor: 'UNOBSERVABLE:no-editor-object' });
  const r = await persist(handle, opts);
  assert.equal(r.precondition.editor, 'UNOBSERVABLE:no-editor-object');
});

test('precondition editor: OMITTED when the driver never supplied one -- no `editor` key at all, not null or undefined-as-a-value', async () => {
  const { handle } = handleWith({ forceSavePreconditionFailed: 'editor-has-unsent-changes' });
  const r = await persist(handle, opts);
  assert.equal('editor' in r.precondition, false);
});

test('a broken canSave probe fails closed rather than being read as "nothing to save"', async () => {
  const { handle } = handleWith({ canSaveBroken: true });
  const r = await persist(handle, opts);
  assert.equal(r.ok, false);
  assert.equal(r.outcome, 'forceSave-timeout');
});

test('every canSave probe is counted as a persistencePoll', async () => {
  const { handle, metrics, driver } = handleWith({ canSaveSequence: [true, true, false] });
  await persist(handle, opts);
  assert.equal(metrics.persistencePolls, driver.calls.canSave);
  assert.ok(metrics.persistencePolls >= 3);
});

test('the timeout is bounded by attempts x pollMs, not by wall-clock sleeping', async () => {
  let waits = 0;
  const { handle } = handleWith({ canSaveSequence: [true] });
  const r = await persist(handle, { wait: async () => { waits += 1; }, timeoutMs: 500, pollMs: 100 });

  assert.equal(r.ok, false);
  assert.equal(waits, 4, 'five attempts, four waits between them — a bounded predicate loop');
});
