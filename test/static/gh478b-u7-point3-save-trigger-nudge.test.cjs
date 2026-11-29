'use strict';

/**
 * GH #478b U7 point 3 (owner GO, 2026-11-11 -- see direct-internal-rules.cjs's own
 * EDITOR_SESSION entry and the fix's own doc comment in
 * xlsx-driver.cjs/docx-driver.cjs's forceSave() for the full story). Offline RED/GREEN on the
 * XLSX driver's forceSave() nudge, using the SAME fake Playwright/DS-socket environment the
 * GH #100 release tests already use (test/fakes/fake-xlsx-session-env.cjs) -- never a
 * re-implementation of the save-ack state machine here.
 *
 * RED: a single-person, autosave-off session (canSave stays true, nothing ever sent) times out
 * exactly as alice's T1 diagnostic and a maintainer's U7 REPRO round measured LIVE
 * (precondition timeout:editor-has-unsent-changes, saveLock.requested 0) -- WITHOUT the nudge
 * firing (the four conditions deliberately not all met).
 * GREEN: the SAME setup, but with all four conditions met (canSave true, saveLock.requested 0,
 * autoSaveGap 0 AND canUnlockDocument false) -- the nudge calls asc_Save(true, true), the fake
 * simulates the editor actually sending and then reporting nothing left (canSave flips to
 * false, mirroring a real completed save), and the existing forceSave/confirm sequence reaches
 * FORCESAVE_CONFIRMED.
 *
 * v3 fix (a maintainer's own LIVE finding, card #ref): v2's condition used OR
 * (`autoSaveGap===0 || canUnlockDocument===false`) -- in a solo session canUnlockDocument is
 * ALWAYS false, so the OR fired on every single-person write regardless of autoSaveGap,
 * including CONTROL (autoSaveGap 60), where the editor sends on its own and the nudge must stay
 * out of the way. The editor's own refusal formula is an AND
 * (`!canUnlockDocument && 0===autoSaveGap`), so the nudge's own gate is now the matching AND:
 * BOTH autoSaveGap===0 AND canUnlockDocument===false, never either alone.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const drv = require('../../src/drivers/eurooffice/xlsx-driver.cjs');
const { F, fakeDriverEnv, openFakeDriver, saveCycle, answerOk } = require('../fakes/fake-xlsx-session-env.cjs');

test('RED: single-person/autosave-off, no nudge condition met -- unconfirmed, precondition times out on editor-has-unsent-changes, saveTriggered false', async () => {
  // canSave stays true and autoSaveGap/canUnlockDocument are left unset (neither nudge
  // condition is satisfied) -- this is the pre-fix bug shape exactly: alice's T1 diagnostic and
  // a maintainer's own U7 REPRO LIVE run (card comments #ref/#ref) both measured this precondition.
  const env = fakeDriverEnv({ canSave: true });
  const d = await openFakeDriver(drv, env, { forceSaveAckTimeoutMs: 100, pollMs: 5 });
  const r = await d.forceSave();
  assert.equal(r.saveTriggered, false, 'no nudge condition was met -- the nudge must not fire');
  assert.equal(r.saveTriggerReason, null, 'no reason when the nudge never fired');
  assert.equal(r.confirmed, false);
  assert.equal(r.forceSave.state, 'unconfirmed');
  assert.match(r.forceSave.reason, /^precondition:/);
  assert.equal(r.forceSave.precondition.reason, 'timeout:editor-has-unsent-changes');
  assert.equal(r.forceSave.precondition.saveLock.requested, 0);
  assert.equal(env.ctl.log.includes('asc_Save'), false, 'the nudge body was never even run');
  await d.close();
});

test('GREEN: autoSaveGap 0 AND canUnlockDocument false -- the nudge calls asc_Save, the editor saves and reports clean, FORCESAVE_CONFIRMED', async () => {
  const env = fakeDriverEnv({ canSave: true, autoSaveGap: 0, canUnlockDocument: false });
  const d = await openFakeDriver(drv, env, { forceSaveAckTimeoutMs: 1000, forceSaveConfirmTimeoutMs: 1000, pollMs: 5 });
  // the nudge's own asc_Save(true, true) call -- simulate the editor actually sending (the SAME
  // saveCycle() helper GH #100's own release tests use for an autonomous editor save) and then
  // reporting nothing left, mirroring a real completed save (never simulated by this fake on its
  // own -- a test that wants it ON must say so, the SAME discipline onForceSave already follows).
  // the forceSave confirmation's own startTime must match the LAST send's saveTime -- the SAME
  // numeric time on both sides, the same discipline GH #100's own release tests follow.
  env.ctl.onAscSave = () => { saveCycle(env.ctl.ws, 0, 1, { time: 900 }); env.ctl.canSave = false; };
  env.ctl.onForceSave = () => answerOk(env.ctl.ws, 900);
  const r = await d.forceSave();
  assert.equal(r.saveTriggered, true, 'all four conditions were met -- the nudge must fire');
  assert.equal(r.saveTriggerReason, 'autosave-off-single-session');
  assert.equal(env.ctl.log.includes('asc_Save'), true);
  assert.equal(r.confirmed, true);
  assert.equal(r.forceSave.precondition.state, 'verified');
  assert.equal(r.forceSave.precondition.reason, 'last-save-acked');
  await d.close();
});

test('the nudge does not fire when a save cycle has already been requested (saveLock.requested > 0) -- never re-triggers a save in flight', async () => {
  const env = fakeDriverEnv({ canSave: true, autoSaveGap: 0 });
  const d = await openFakeDriver(drv, env, { forceSaveAckTimeoutMs: 100, pollMs: 5 });
  // a save-lock request already happened in this session (e.g. a prior forceSave or the
  // editor's own autosave loop firing once) -- saveLock.requested is now 1, not 0.
  env.ctl.ws.emit('framesent', F.isSaveLock(0));
  const r = await d.forceSave();
  assert.equal(r.saveTriggered, false, 'a save cycle was already requested -- the nudge must not fire again');
  assert.equal(env.ctl.log.includes('asc_Save'), false);
  await d.close();
});

test('the nudge does not fire when canSave is false -- nothing to nudge', async () => {
  const env = fakeDriverEnv({ canSave: false, autoSaveGap: 0 });
  const d = await openFakeDriver(drv, env, { forceSaveAckTimeoutMs: 100, pollMs: 5 });
  const r = await d.forceSave();
  assert.equal(r.saveTriggered, false);
  assert.equal(env.ctl.log.includes('asc_Save'), false);
  // canSave:false with no mutation/send is itself a valid, confirmed-nothing-to-save outcome --
  // not the scenario under test here, just confirming the nudge stayed out of the way.
  await d.close();
});

test('CONTROL shape (zero\'s own #ref LIVE finding): canUnlockDocument false ALONE (autoSaveGap 60, the editor sends on its own) must NOT fire the nudge', async () => {
  // this is the single-person/positive-autoSaveGap case that v2's OR got wrong: a solo session
  // has canUnlockDocument false REGARDLESS of autoSaveGap, so a bare OR fired here too -- LIVE
  // on both xlsx and docx (card #ref). The AND fix must keep the nudge out of the way.
  const env = fakeDriverEnv({ canSave: true, autoSaveGap: 60, canUnlockDocument: false });
  const d = await openFakeDriver(drv, env, { forceSaveAckTimeoutMs: 100, pollMs: 5 });
  const r = await d.forceSave();
  assert.equal(r.saveTriggered, false, 'autoSaveGap is not 0 -- even with canUnlockDocument false, the nudge must not fire');
  assert.equal(r.saveTriggerReason, null);
  assert.equal(env.ctl.log.includes('asc_Save'), false);
  await d.close();
});

test('the mirror case: autoSaveGap 0 ALONE (canUnlockDocument not false, a multi-person session) must NOT fire the nudge either', async () => {
  const env = fakeDriverEnv({ canSave: true, autoSaveGap: 0, canUnlockDocument: true });
  const d = await openFakeDriver(drv, env, { forceSaveAckTimeoutMs: 100, pollMs: 5 });
  const r = await d.forceSave();
  assert.equal(r.saveTriggered, false, 'canUnlockDocument is not false -- even with autoSaveGap 0, the nudge must not fire');
  assert.equal(r.saveTriggerReason, null);
  assert.equal(env.ctl.log.includes('asc_Save'), false);
  await d.close();
});
