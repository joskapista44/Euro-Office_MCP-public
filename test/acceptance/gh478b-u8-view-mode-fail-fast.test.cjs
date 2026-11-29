'use strict';

/**
 * GH #478b U8 (card an internal branch,
 * comment #ref + the input #ref): a document the DS editor itself opened in view mode
 * (`isViewMode: true`) must be refused BEFORE any step dispatch -- fail-fast, named, zero
 * mutation attempted -- instead of the 30s editor-has-unsent-changes precondition timeout a
 * production run measured (card comment #ref, alice's file).
 *
 * lifecycle.cjs's own gate: right after READY, before EXECUTING, calls the driver's
 * `readEditorState()` (the SAME U7 diagnostic read, now additionally exposed on the driver and
 * carrying `mode` -- see docx-driver.cjs/xlsx-driver.cjs's own header comment on that field).
 * `isViewMode !== true` (including when the driver cannot be read at all, or does not implement
 * `readEditorState`) falls through to the ordinary EXECUTING path, unchanged.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createFakeSession } = require('../fakes/fake-session.cjs');
const { createFakeAdapter } = require('../fakes/fake-adapter.cjs');
const { createFakeExecutor } = require('../fakes/fake-executor.cjs');

const READY_FAIL_TRACE = ['CREATED', 'OPENING', 'READY', 'CLOSING', 'CLOSED', 'FINALIZED'];
const FULL_WRITE_TRACE = ['CREATED', 'OPENING', 'READY', 'OBSERVING', 'EXECUTING', 'VERIFYING', 'PERSISTING', 'CLOSING', 'CLOSED', 'FINALIZED'];

function run({ sessionScript = {}, task = { id: 'task-1', operations: [{ id: 'op1' }] } }) {
  let t = 0;
  const now = () => (t += 1);
  const driver = createFakeSession(sessionScript);
  const adapter = createFakeAdapter({});
  const options = { driver, fileId: 'fake-file', now,
    ready: { wait: async () => {}, timeoutMs: 500, pollMs: 100 },
    persistence: { wait: async () => {}, timeoutMs: 500, pollMs: 100 } };
  return withSession(options, adapter, createFakeExecutor(task, {})).then(result => ({ result, driver }));
}

test('view-mode true: refused before any dispatch, named outcome, PLAN_ONLY, no barrier', async () => {
  const { result, driver } = await run({ sessionScript: { readEditorState: { ok: true, isViewMode: true, mode: 'view', autoSaveGap: 1000, canUnlockDocument: false, collaborative: 'UNOBSERVABLE:not-set', customizationAutosave: true } } });

  assert.equal(result.ok, false);
  assert.equal(result.documentOutcome, 'FAILED');
  assert.equal(result.execution.outcome, 'document-opened-view-only');
  assert.equal(result.authority, 'PLAN_ONLY');
  assert.equal(result.persistenceOutcome, 'NOT_REQUIRED');
  assert.equal(result.cleanupOutcome, 'SUCCESS');
  assert.equal(driver.calls.forceSave, 0, 'no barrier may run -- zero mutation attempted');
  assert.deepEqual(result.lifecycleTrace, READY_FAIL_TRACE);
});

test('view-mode true: the editor diagnostic scalars (including the new `mode` field) ride on execution.editorState', async () => {
  const { result } = await run({ sessionScript: { readEditorState: { ok: true, isViewMode: true, mode: 'view', autoSaveGap: 1000, canUnlockDocument: false, collaborative: 'UNOBSERVABLE:not-set', customizationAutosave: true } } });

  assert.deepEqual(result.execution.editorState, { ok: true, isViewMode: true, mode: 'view', autoSaveGap: 1000, canUnlockDocument: false, collaborative: 'UNOBSERVABLE:not-set', customizationAutosave: true });
});

test('view-mode false: the ordinary EXECUTING path runs unchanged, editorState stays null', async () => {
  const { result, driver } = await run({ sessionScript: { readEditorState: { ok: true, isViewMode: false, mode: 'edit' } } });

  assert.equal(result.ok, true);
  assert.equal(result.documentOutcome, 'SUCCESS');
  assert.equal(result.execution.editorState, null);
  assert.equal(driver.calls.forceSave, 1);
  assert.deepEqual(result.lifecycleTrace, FULL_WRITE_TRACE);
});

test('isViewMode UNOBSERVABLE (not a boolean true) is NOT a refusal -- never guessed as one', async () => {
  const { result, driver } = await run({ sessionScript: { readEditorState: { ok: true, isViewMode: 'UNOBSERVABLE:no-editor-object', mode: 'UNOBSERVABLE:not-set' } } });

  assert.equal(result.ok, true);
  assert.equal(driver.calls.forceSave, 1, 'an unreadable isViewMode falls through to the ordinary path, never refuses on a guess');
});

test('readEditorState not implemented at all (an older/other test double): falls through, unchanged behaviour', async () => {
  const { result, driver } = await run({ sessionScript: {} });

  assert.equal(result.ok, true);
  assert.equal(driver.calls.forceSave, 1);
  assert.equal(result.execution.editorState, null);
});

test('readEditorState throws: fails OPEN on the gate (never refuses on an unmeasurable state), ordinary path runs', async () => {
  const { result, driver } = await run({ sessionScript: { readEditorState: {}, readEditorStateThrows: true } });

  assert.equal(result.ok, true);
  assert.equal(driver.calls.forceSave, 1);
});

test('readEditorState ok:false (the driver itself reported a read failure): same fail-OPEN, ordinary path runs', async () => {
  const { result, driver } = await run({ sessionScript: { readEditorState: { ok: false, detail: 'no-editor-object' } } });

  assert.equal(result.ok, true);
  assert.equal(driver.calls.forceSave, 1);
});

// RED CONTROL: the new gate's outcome string is its OWN name, not an accidental reuse of the
// pre-existing F2 ('session-ready-failed') branch this gate sits right next to in lifecycle.cjs
// -- a naive copy-paste of that branch would have left the outcome string unchanged.
test('RED CONTROL: document-opened-view-only is its OWN outcome string, not session-ready-failed', async () => {
  const { result } = await run({ sessionScript: { readEditorState: { ok: true, isViewMode: true, mode: 'view' } } });
  assert.equal(result.execution.outcome, 'document-opened-view-only');
  assert.notEqual(result.execution.outcome, 'session-ready-failed');
});
