'use strict';

/**
 * GH #478b U7 (alice's root-cause candidate, card comment #ref, from maintainer's DocsCoApi excerpt
 * #ref, card comment #ref): WHY a save can time out with `editor-has-unsent-changes` and
 * ZERO saveLock requests, beyond the U5 diagnostics already surfacing WHAT the DS traffic looked
 * like. baseEditorsApi.prototype._autoSave's own gate (maintainer's excerpt):
 *
 *   !this.canSave || this.isViewMode && !this.isLiveViewer() || !this.canUnlockDocument && 0===this.autoSaveGap || (...)
 *
 * -- a single-person session (canUnlockDocument false) with autosave OFF (autoSaveGap 0) never
 * calls asc_Save() on its own: the editor's own autosave loop refuses before ever asking for a
 * save-lock, matching alice's measured T1 diagnostic EXACTLY (participants.count:1, saveLock.
 * requested:0, reason:'timeout:editor-has-unsent-changes').
 *
 * This unit adds `readEditorState` as an OPTIONAL third reader, threaded through
 * awaitSaveAck()/confirmForceSave() the SAME way readCanSave already is -- read ONCE, after the
 * wait ends (these are session-level settings, not a changing save condition), never per-poll.
 * `pre.editor` is OMITTED entirely when no reader is supplied: every existing test/caller in
 * gh478b-u5-lock-participant-diagnostics.test.cjs stays byte-identical, which that file's own
 * tests (unchanged by this unit) already prove by continuing to pass.
 *
 * Offline only -- `readEditorState` is a plain injectable async function here, the SAME style
 * `readCanSave: async () => true` already uses in the U5 test file; the real in-browser
 * implementations (xlsx-driver.cjs/docx-driver.cjs's own `readEditorState`) need a live page and
 * are measured by the LIVE harness, not here.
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

// GH #478b U9: configMode/configPermissionsEdit added -- the real readEditorState() (docx-driver.cjs/
// xlsx-driver.cjs) already returns these (the NC-issued open config, read on the Node side, merged
// in regardless of the page-side read's own success), but awaitSaveAck()'s own mapping silently
// dropped them before this unit -- a bug, not an absent source.
const MONA_STATE = { ok: true, autoSaveGap: 0, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true };
const AUTOSAVE_ON_STATE = { ok: true, autoSaveGap: 300, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true };

// ---- awaitSaveAck: readEditorState is additive and optional -----------------------------------

test('awaitSaveAck WITHOUT readEditorState: no `editor` field at all -- byte-identical to pre-U7 output', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal('editor' in r, false);
});

test('awaitSaveAck WITH readEditorState: the five scalars pass through, unmodified -- contrasts the omitted case above', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, readEditorState: async () => MONA_STATE, mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.deepEqual(r.editor, { autoSaveGap: 0, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true });
});

test('awaitSaveAck: readEditorState returning ok:false -- a single UNOBSERVABLE string, never a half-filled object', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, readEditorState: async () => ({ ok: false, detail: 'no-editor-object' }), mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal(r.editor, 'UNOBSERVABLE:no-editor-object');
});

test('awaitSaveAck: a THROWING readEditorState is absorbed, never crashes the whole wait -- contrasts the clean-failure case above', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, readEditorState: async () => { throw new Error('page closed'); }, mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  assert.equal(r.editor, 'UNOBSERVABLE:page closed');
  assert.equal(r.state, 'unverified'); // the rest of the verdict is unaffected by the editor-state failure
});

test('awaitSaveAck: a NON-BOOLEAN/NON-PRIMITIVE readEditorState shape is passed through as the driver already sanitized it -- this layer never re-guesses it', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const weird = { ok: true, autoSaveGap: 'UNOBSERVABLE:non-primitive', canUnlockDocument: false, isViewMode: false, collaborative: 'UNOBSERVABLE:no-such-getter', customizationAutosave: 'UNOBSERVABLE:not-set' };
  const r = await awaitSaveAck(obs, { readCanSave: async () => true, readEditorState: async () => weird, mutated: true, timeoutMs: 15, pollMs: 10, now: () => t, wait: async ms => { t += ms; } });
  // this fixture omits configMode/configPermissionsEdit on purpose (it is testing the FIVE
  // original scalars' own non-primitive handling) -- they come through undefined, unguessed.
  assert.deepEqual(r.editor, { autoSaveGap: 'UNOBSERVABLE:non-primitive', canUnlockDocument: false, isViewMode: false, collaborative: 'UNOBSERVABLE:no-such-getter', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: undefined, configPermissionsEdit: undefined });
});

// ---- the alice SCENARIO, end to end through confirmForceSave -----------------------------------

test('confirmForceSave: single-session + autosave-off (alice\'s measured shape) -- editor-has-unsent-changes, ZERO saveLock requests, AND the editor-state names why', async () => {
  const { obs } = open({ u1: {} }); // participants.count:1, matching alice's own T1 measurement
  let t = 0;
  const out = await confirmForceSave(obs, {
    readCanSave: async () => true, readEditorState: async () => MONA_STATE, mutated: true,
    requestForceSave: async () => ({ ok: true, sent: true }),
    ackTimeoutMs: 20, confirmTimeoutMs: 100, pollMs: 10, wait: async ms => { t += ms; }, now: () => t,
  });
  assert.equal(out.ok, false);
  assert.match(out.forceSave.reason, /^precondition:timeout:editor-has-unsent-changes/);
  const pre = out.forceSave.precondition;
  assert.deepEqual(pre.saveLock, { requested: 0, responded: 0, granted: 0, denied: 0, deniedWithError: 0 }); // the send never even started
  assert.deepEqual(pre.participants, { count: 1, waitAuth: false }); // alone -- not a second editor blocking it
  assert.deepEqual(pre.editor, { autoSaveGap: 0, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true });
});

test('confirmForceSave: the SAME single-session shape but autosave ON (autoSaveGap > 0) -- editor-state still carried, contrasting alice\'s off case above (this test does not change confirmForceSave\'s own verdict, which depends on readCanSave/the DS traffic, not on the editor-state reader)', async () => {
  const { obs } = open({ u1: {} });
  let t = 0;
  const out = await confirmForceSave(obs, {
    readCanSave: async () => true, readEditorState: async () => AUTOSAVE_ON_STATE, mutated: true,
    requestForceSave: async () => ({ ok: true, sent: true }),
    ackTimeoutMs: 20, confirmTimeoutMs: 100, pollMs: 10, wait: async ms => { t += ms; }, now: () => t,
  });
  assert.deepEqual(out.forceSave.precondition.editor, { autoSaveGap: 300, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true });
});

test('confirmForceSave: nothing-saved session WITH readEditorState supplied -- editor is still carried (the field is unconditional whenever a reader is supplied, not gated on there being a precondition failure)', async () => {
  const { obs } = open();
  const out = await confirmForceSave(obs, {
    readCanSave: async () => false, readEditorState: async () => AUTOSAVE_ON_STATE, mutated: false,
    requestForceSave: async () => ({ ok: true, sent: true }),
    ackTimeoutMs: 20, confirmTimeoutMs: 100, pollMs: 10, wait: async () => {},
  });
  assert.equal(out.forceSave.reason, 'nothing-saved-in-session');
  assert.deepEqual(out.forceSave.precondition.editor, { autoSaveGap: 300, canUnlockDocument: false, isViewMode: false, collaborative: 'strict', customizationAutosave: 'UNOBSERVABLE:not-set', configMode: 'edit', configPermissionsEdit: true });
});
