'use strict';

/**
 * GH #478b U9 (card comment #ref): persist()'s own viewModeAtReady/viewModeAfterDispatch
 * options -- additive, byte-identical to every pre-U9 caller when omitted.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { persist, viewModeTimelineOf } = require('../../../src/core/persistence/barrier.cjs');
const { bindDriver } = require('../../../src/core/session/internal.cjs');
const { SessionHandle } = require('../../../src/core/session/handle.cjs');
const { Metrics } = require('../../../src/core/metrics/collect.cjs');
const { createFakeSession } = require('../../fakes/fake-session.cjs');

function handleWith(script) {
  let t = 0;
  const metrics = new Metrics({ now: () => (t += 1) });
  const handle = new SessionHandle({ id: 'h1', fileId: 'f1', adapterKind: 'fake', metrics });
  bindDriver(handle, createFakeSession(script));
  return handle;
}

test('viewModeTimelineOf: omitted entirely when neither option is given', () => {
  assert.equal(viewModeTimelineOf(undefined, undefined, null), undefined);
});

test('viewModeTimelineOf: carries both caller points plus the barrier\'s own, when all three are known', () => {
  const forced = { forceSave: { precondition: { viewModeFirstTrueAtMs: 420 } } };
  assert.deepEqual(viewModeTimelineOf(false, true, forced), { atReady: false, afterDispatch: true, underBarrierFirstTrueAtMs: 420 });
});

test('viewModeTimelineOf: underBarrierFirstTrueAtMs is null when forced carries no precondition at all (e.g. forceSave never even reached that stage)', () => {
  assert.deepEqual(viewModeTimelineOf(false, false, null), { atReady: false, afterDispatch: false, underBarrierFirstTrueAtMs: null });
  assert.deepEqual(viewModeTimelineOf(false, false, {}), { atReady: false, afterDispatch: false, underBarrierFirstTrueAtMs: null });
});

test('viewModeTimelineOf: a caller passing only ONE of the two still gets a full object, the other point null', () => {
  assert.deepEqual(viewModeTimelineOf(true, undefined, null), { atReady: true, afterDispatch: null, underBarrierFirstTrueAtMs: null });
});

const opts = { wait: async () => {}, timeoutMs: 500, pollMs: 100 };

test('persist(): WITHOUT viewModeAtReady/viewModeAfterDispatch, no viewModeTimeline field appears at all -- byte-identical to every pre-U9 caller', async () => {
  const handle = handleWith({ canSaveSequence: [true, false] });
  const r = await persist(handle, opts);
  assert.equal('viewModeTimeline' in r, false);
});

test('persist(): WITH both options, a successful save carries the full three-point timeline', async () => {
  const handle = handleWith({ canSaveSequence: [true, false] });
  const r = await persist(handle, { ...opts, viewModeAtReady: false, viewModeAfterDispatch: false });
  assert.deepEqual(r.viewModeTimeline, { atReady: false, afterDispatch: false, underBarrierFirstTrueAtMs: null });
});

test('persist(): a precondition failure carries the barrier\'s own underBarrierFirstTrueAtMs point too, read off the driver\'s forceSave() result', async () => {
  const handle = handleWith({ forceSavePreconditionFailed: 'editor-switched-to-view-only', forceSavePreconditionViewModeFirstTrueAtMs: 55 });
  const r = await persist(handle, { ...opts, viewModeAtReady: false, viewModeAfterDispatch: true });
  assert.equal(r.ok, false);
  assert.equal(r.outcome, 'forceSave-unavailable');
  assert.deepEqual(r.viewModeTimeline, { atReady: false, afterDispatch: true, underBarrierFirstTrueAtMs: 55 });
});

test('persist(): a forceSave-timeout failure (no precondition info at all) still carries the two caller-known points, the third null', async () => {
  const handle = handleWith({ canSaveSequence: [true] });
  const r = await persist(handle, { ...opts, viewModeAtReady: true, viewModeAfterDispatch: true });
  assert.equal(r.outcome, 'forceSave-timeout');
  assert.deepEqual(r.viewModeTimeline, { atReady: true, afterDispatch: true, underBarrierFirstTrueAtMs: null });
});

test('RED CONTROL: the EARLIEST failure point (the initial canSave probe itself throws, before forceSave is ever called) still carries the two caller-known points', async () => {
  const handle = handleWith({ canSaveThrows: true });
  const r = await persist(handle, { ...opts, viewModeAtReady: false, viewModeAfterDispatch: false });
  assert.equal(r.outcome, 'canSave-threw');
  assert.deepEqual(r.viewModeTimeline, { atReady: false, afterDispatch: false, underBarrierFirstTrueAtMs: null });
});
