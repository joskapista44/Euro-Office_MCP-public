'use strict';

/**
 * GH #478b U5 (LIVE finding, card's own KOD-LELET + KERES): why a save never even started, beyond
 * the precondition's own reason string (e.g. 'timeout:editor-has-unsent-changes'). Three counted-
 * only diagnostics, added to save-ack.cjs's observer and surfaced through awaitSaveAck() ->
 * confirmForceSave()'s `precondition` -> barrier.cjs's preconditionOf() -> the receipt's
 * `persistence.precondition` (whole-object passthrough, unchanged by this unit):
 *
 *   saveLock    requested/responded/granted/denied/deniedWithError -- the KOD-LELET fix: a
 *               DENIED save-lock used to be dropped SILENTLY (no counter, no anomaly at all).
 *   objectLock  requested/requestedBlocks/responded/respondedBlocks/heldBlocks/availableBlocks --
 *               the DS's own `getLock` mechanism (object-level, separate from the save-lock
 *               cycle above). Deliberately does NOT distinguish "held by us" from "held by
 *               someone else" -- that needs reconstructing the client's own userId formula from a
 *               local editor-config value never sent on the wire in a verifiable form; see
 *               save-ack.cjs's own comment on receivedGetLock().
 *   participants  the `auth`/`connectState` messages' own `participants` field, counted
 *               (`Object.keys(...).length`) plus `waitAuth`, never read per-entry.
 *
 * Every assertion here is PAIRED with its own contrasting case (the RED control the card asked
 * for): a GRANTED save-lock next to a DENIED one, an all-available getLock response next to one
 * with held blocks, a session with participants observed next to one where the message never
 * arrived -- proving the counters actually discriminate, not just that they exist.
 *
 * No block identity, participant id, username or document content is read by any of this -- only
 * counts and booleans, per the card's own redaction requirement.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createSaveAckObserver, awaitSaveAck, confirmForceSave } = require('../../src/drivers/eurooffice/save-ack.cjs');

const frame = msg => '42' + JSON.stringify(['message', msg]);
const auth = (participants) => frame({ type: 'auth', result: 1, ...(participants ? { participants } : {}) });
const isSaveLock = sync => frame({ type: 'isSaveLock', syncChangesIndex: sync });
const saveLock = (granted, error) => frame({ type: 'saveLock', saveLock: !granted, ...(error ? { error } : {}) });
const getLockReq = blocks => frame({ type: 'getLock', block: blocks });
const getLockResp = locks => frame({ type: 'getLock', locks });
const connectState = (participants, waitAuth) => frame({ type: 'connectState', participants, waitAuth: !!waitAuth });
const saveChanges = (start, end) => frame({ type: 'saveChanges', changes: '[]', startSaveChanges: start, endSaveChanges: end, isExcel: true });
const unSaveLock = (sync, time = 1) => frame({ type: 'unSaveLock', index: sync, time, syncChangesIndex: sync });

const IDS = { dsHost: 'ds.example', key: 'KEY1' };
const DS_URL = 'wss://ds.example/9.3.4-x/doc/42/c/?shardkey=KEY1&EIO=4&transport=websocket';

function open(participantsAtAuth) {
  const obs = createSaveAckObserver(IDS);
  const s = obs.onSocketOpen(DS_URL);
  s.onFrame('recv', auth(participantsAtAuth));
  return { obs, s };
}

// ---- save-lock: requested/responded/granted/denied -- the KOD-LELET fix ----

test('save-lock GRANTED: requested/responded/granted count, denied stays zero', () => {
  const { obs, s } = open();
  s.onFrame('sent', isSaveLock(0));
  s.onFrame('recv', saveLock(true)); // granted=true -> saveLock:false on the wire
  assert.deepEqual(obs.evidence().saveLock, { requested: 1, responded: 1, granted: 1, denied: 0, deniedWithError: 0 });
});

test('save-lock DENIED (the KOD-LELET case): counted, not silently dropped -- contrasts the GRANTED case above', () => {
  const { obs, s } = open();
  s.onFrame('sent', isSaveLock(0));
  s.onFrame('recv', saveLock(false)); // denied -> saveLock:true on the wire
  assert.deepEqual(obs.evidence().saveLock, { requested: 1, responded: 1, granted: 0, denied: 1, deniedWithError: 0 });
});

test('save-lock DENIED WITH an error field: deniedWithError counts it too, without reading the error text', () => {
  const { obs, s } = open();
  s.onFrame('sent', isSaveLock(0));
  s.onFrame('recv', saveLock(false, 'some DS-internal reason'));
  const sl = obs.evidence().saveLock;
  assert.equal(sl.denied, 1);
  assert.equal(sl.deniedWithError, 1);
});

test('save-lock: two requests, one granted one denied -- the counters sum across the session', () => {
  const { obs, s } = open();
  s.onFrame('sent', isSaveLock(0)); s.onFrame('recv', saveLock(true));
  s.onFrame('sent', saveChanges(true, true)); s.onFrame('recv', unSaveLock(10));
  s.onFrame('sent', isSaveLock(10)); s.onFrame('recv', saveLock(false));
  assert.deepEqual(obs.evidence().saveLock, { requested: 2, responded: 2, granted: 1, denied: 1, deniedWithError: 0 });
});

// ---- object-lock (getLock): held vs available, no identity ----

test('getLock: a response where every requested block is AVAILABLE -- heldBlocks stays zero', () => {
  const { obs, s } = open();
  s.onFrame('sent', getLockReq(['b1', 'b2']));
  s.onFrame('recv', getLockResp({ b1: null, b2: null }));
  assert.deepEqual(obs.evidence().getLock, { requested: 1, requestedBlocks: 2, responded: 1, respondedBlocks: 2, heldBlocks: 0, availableBlocks: 2 });
});

test('getLock: a response where a block is HELD (by someone -- never identified) -- contrasts the all-available case above', () => {
  const { obs, s } = open();
  s.onFrame('sent', getLockReq(['b1', 'b2']));
  s.onFrame('recv', getLockResp({ b1: { user: 'u7', time: 123 }, b2: null }));
  assert.deepEqual(obs.evidence().getLock, { requested: 1, requestedBlocks: 2, responded: 1, respondedBlocks: 2, heldBlocks: 1, availableBlocks: 1 });
});

test('getLock: a malformed response (no locks object) is an anomaly, not a silent miscount', () => {
  const { obs, s } = open();
  s.onFrame('sent', getLockReq(['b1']));
  s.onFrame('recv', frame({ type: 'getLock' }));
  assert.equal(obs.evidence().getLock.responded, 0);
  assert.ok(obs.evidence().anomalies.includes('get-lock-response-malformed'));
});

// ---- participants: counted only, from EITHER auth or connectState ----

test('participants: present at auth time -- counted, no id/name read', () => {
  const { obs } = open({ u1: { x: 1 }, u2: { x: 2 } });
  assert.deepEqual(obs.evidence().participants, { count: 2, waitAuth: false });
});

test('participants: NEVER observed (no auth-level participants, no connectState) -- stays null, not a guessed zero', () => {
  const { obs } = open();
  assert.equal(obs.evidence().participants, null);
});

test('participants: a LATER connectState updates the count and waitAuth -- contrasts the never-observed case above', () => {
  const { obs, s } = open();
  assert.equal(obs.evidence().participants, null);
  s.onFrame('recv', connectState({ u1: {}, u2: {}, u3: {} }, true));
  assert.deepEqual(obs.evidence().participants, { count: 3, waitAuth: true });
});

// ---- canSave timeline (awaitSaveAck's own poll record) ----

test('canSave timeline: always true across every poll -- alwaysTrue is true, polls counts every read', async () => {
  const { obs } = open();
  let t = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, mutated: true, timeoutMs: 35, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal(r.canSave.polls, 5); // t=0,10,20,30,40 -- the loop re-checks the pre-wait condition, so it polls once more at t=40 before the 35ms deadline is seen as passed
  assert.equal(r.canSave.alwaysTrue, true);
});

test('canSave timeline: ONE false among the polls -- alwaysTrue is false -- contrasts the always-true case above', async () => {
  const { obs } = open();
  let t = 0; let n = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => (n++ === 1 ? false : true), mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal(r.canSave.alwaysTrue, false);
});

// ---- end to end: confirmForceSave's own precondition object carries the whole bundle together ----

test('confirmForceSave: a precondition failure (editor-has-unsent-changes) carries the whole diagnostic bundle -- saveLock denied, an object lock held, participants present', async () => {
  const { obs, s } = open({ u1: {} });
  s.onFrame('sent', isSaveLock(0));
  s.onFrame('recv', saveLock(false)); // denied
  s.onFrame('sent', getLockReq(['shapeA']));
  s.onFrame('recv', getLockResp({ shapeA: { user: 'other', time: 1 } })); // held by someone
  let t = 0;
  const out = await confirmForceSave(obs, {
    readCanSave: async () => true, mutated: true, requestForceSave: async () => ({ ok: true, sent: true }),
    ackTimeoutMs: 20, confirmTimeoutMs: 100, pollMs: 10, wait: async ms => { t += ms; },
  });
  assert.equal(out.ok, false);
  assert.match(out.forceSave.reason, /^precondition:timeout:/);
  const pre = out.forceSave.precondition;
  assert.equal(pre.canSave.alwaysTrue, true);
  assert.deepEqual(pre.saveLock, { requested: 1, responded: 1, granted: 0, denied: 1, deniedWithError: 0 });
  assert.deepEqual(pre.objectLock, { requested: 1, requestedBlocks: 1, responded: 1, respondedBlocks: 1, heldBlocks: 1, availableBlocks: 0 });
  assert.deepEqual(pre.participants, { count: 1, waitAuth: false });
});

test('confirmForceSave: no save traffic at all (nothing-saved session) -- the bundle is still present, all-an internal branch, not a crash', async () => {
  const { obs } = open();
  const out = await confirmForceSave(obs, {
    readCanSave: async () => false, mutated: false, requestForceSave: async () => ({ ok: true, sent: true }),
    ackTimeoutMs: 20, confirmTimeoutMs: 100, pollMs: 10, wait: async () => {},
  });
  assert.equal(out.forceSave.reason, 'nothing-saved-in-session');
  assert.deepEqual(out.forceSave.precondition.saveLock, { requested: 0, responded: 0, granted: 0, denied: 0, deniedWithError: 0 });
  assert.equal(out.forceSave.precondition.participants, null);
});
