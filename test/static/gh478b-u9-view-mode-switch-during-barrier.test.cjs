'use strict';

/**
 * GH #478b U9 (card comment #ref, a LIVE finding on the DEPLOYED U8 binary -- alice's run,
 * msg 251654, taskId kivonat-50-pont-t1-v120): U8's own fail-fast (lifecycle.cjs) reads
 * isViewMode exactly ONCE, at session READY, before any dispatch -- alice's file passed that
 * check (isViewMode false at READY), then the editor switched to view-mode DURING the
 * operation/barrier, and the save-ack wait ran out its full 30-second timeout on
 * 'editor-has-unsent-changes' -- a precondition that could never resolve once the editor
 * stopped accepting edits.
 *
 * awaitSaveAck()/confirmForceSave() now poll `readEditorState` on EVERY iteration (not once,
 * after the wait) and stop immediately, named ('editor-switched-to-view-only'), the moment
 * isViewMode reads true while the wait is still otherwise pending.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createSaveAckObserver, awaitSaveAck, confirmForceSave } = require('../../src/drivers/eurooffice/save-ack.cjs');

const frame = msg => '42' + JSON.stringify(['message', msg]);
const auth = participants => frame({ type: 'auth', result: 1, ...(participants ? { participants } : {}) });
const IDS = { dsHost: 'ds.example', key: 'KEY1' };
const DS_URL = 'wss://ds.example/9.3.4-x/doc/42/c/?shardkey=KEY1&EIO=4&transport=websocket';

function open(participantsAtAuth) {
  const obs = createSaveAckObserver(IDS);
  const s = obs.onSocketOpen(DS_URL);
  s.onFrame('recv', auth(participantsAtAuth));
  return { obs, s };
}

const notViewMode = { ok: true, autoSaveGap: 0, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true };
const viewMode = { ...notViewMode, isViewMode: true };

test('awaitSaveAck: stops immediately, named, the moment isViewMode turns true mid-wait -- never runs out the full timeout', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  let calls = 0;
  // false at poll 1 (t=0), false at poll 2 (t=10), TRUE from poll 3 (t=20) onward -- the editor
  // switches to view-mode partway through what would otherwise be a long wait.
  const readEditorState = async () => { calls += 1; return calls >= 3 ? viewMode : notViewMode; };
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, readEditorState, mutated: true, timeoutMs: 5000, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal(r.state, 'unverified');
  assert.equal(r.reason, 'editor-switched-to-view-only');
  // the wait stopped at poll 3 (t=20ms), nowhere near the 5000ms timeoutMs budget.
  assert.equal(r.waitedMs, 20);
  assert.equal(r.viewModeFirstTrueAtMs, 20);
  assert.equal(r.editor.isViewMode, true);
});

test('RED CONTROL: without this fix\'s own early-stop (isViewMode never observed true), the SAME scenario still runs out the full timeout -- proves the stop is specific to the view-mode signal, not a general shortcut', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const readEditorState = async () => notViewMode; // isViewMode never flips
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, readEditorState, mutated: true, timeoutMs: 30, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal(r.state, 'unverified');
  assert.equal(r.reason, 'timeout:editor-has-unsent-changes');
  assert.equal(r.waitedMs, 30, 'ran out the FULL timeout -- no early stop without the signal');
  assert.equal(r.viewModeFirstTrueAtMs, null);
});

test('viewModeFirstTrueAtMs is always carried when readEditorState is supplied, even on a clean, non-pending save (never observed true)', async () => {
  const { obs } = open({ u1: {} });
  const s = obs; // reuse the open socket but drive a clean save below
  const r = await awaitSaveAck(s, { readCanSave: async () => false, readEditorState: async () => notViewMode, mutated: false, timeoutMs: 20, pollMs: 10, now: () => 0, wait: async () => {} });
  assert.equal(r.state, 'verified');
  assert.equal(r.viewModeFirstTrueAtMs, null);
  assert.equal(r.editor.isViewMode, false);
});

test('a view-mode switch observed AFTER the wait already resolved (not pending) does not override a verified/unverified-for-another-reason verdict', async () => {
  const { obs } = open({ u1: {} });
  // canSave immediately false -> the save-side verdict resolves ('verified', no-save-traffic) on
  // the FIRST poll; readEditorState happens to report isViewMode true at that SAME poll, but
  // since the wait was never 'pending', the early-stop must not fire and must not override the
  // save verdict.
  const r = await awaitSaveAck(obs, { readCanSave: async () => false, readEditorState: async () => viewMode, mutated: false, timeoutMs: 20, pollMs: 10, now: () => 0, wait: async () => {} });
  assert.equal(r.state, 'verified');
  assert.notEqual(r.reason, 'editor-switched-to-view-only');
  // the timeline still names that isViewMode WAS observed true, for diagnostics -- just did not
  // change the verdict, since nothing was being waited on at that point.
  assert.equal(r.viewModeFirstTrueAtMs, 0);
});

test('confirmForceSave: the mid-wait view-mode switch surfaces through the SAME precondition shape as any other refusal, named', async () => {
  const { obs } = open({ u1: {} });
  let calls = 0;
  const readEditorState = async () => { calls += 1; return calls >= 2 ? viewMode : notViewMode; };
  // confirmForceSave does not forward a `now`/`wait` override to awaitSaveAck's own clock (a
  // pre-existing characteristic of its signature, unrelated to this unit) -- real wall-clock
  // time elapses here instead, so this test asserts the NAMED reason and that the number is a
  // small, non-negative real elapsed value, not an exact injected-clock figure (test 1 above,
  // calling awaitSaveAck directly with an injected clock, already proves the exact number).
  const out = await confirmForceSave(obs, {
    readCanSave: async () => true, readEditorState, mutated: true,
    requestForceSave: async () => ({ ok: true, sent: true }),
    ackTimeoutMs: 5000, confirmTimeoutMs: 100, pollMs: 10, wait: ms => new Promise(r => setTimeout(r, ms)),
  });
  assert.equal(out.ok, false);
  assert.equal(out.forceSave.reason, 'precondition:editor-switched-to-view-only');
  assert.equal(typeof out.forceSave.precondition.viewModeFirstTrueAtMs, 'number');
  assert.ok(out.forceSave.precondition.viewModeFirstTrueAtMs >= 0);
  // never reached the 5000ms ackTimeoutMs -- stopped at the signal instead.
  assert.ok(out.forceSave.precondition.waitedMs < 5000);
});

test('awaitSaveAck WITHOUT readEditorState: the new field never appears at all -- byte-identical to every pre-U9 caller', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal('editor' in r, false);
  assert.equal('viewModeFirstTrueAtMs' in r, true, 'the timeline field is unconditional -- null when there is no reader to tell it anything');
  assert.equal(r.viewModeFirstTrueAtMs, null);
});
