'use strict';

/**
 * GH #478b U2 (LIVE finding, priority-swapped to FIRST once the real-file repro narrowed the root
 * cause to the save, not the write): the receipt's own `mapExecutionResult` is a pure function of
 * (final, v) -- this test builds `final` by hand, matching the shape core/session/lifecycle.cjs's
 * `finalize()` actually produces (never a fresh run), to prove the additive gaps from the card's
 * own mert eset are closed:
 *
 *   1. a DISPATCHED_OUTCOME_UNKNOWN operation whose L1 ran and failed used to carry NOTHING of the
 *      fresh-read verify evidence in its `failure` (only the generic `stage`/`reason` pair) --
 *      findCount/replaceCount/expectedCount now ride along as `failure.verifyEvidence`.
 *   2. a FAILED persistence (e.g. forceSave-unavailable) used to carry only `outcome`/`state`/
 *      `reason` -- the barrier's own forceSave confirmation (confirmed/unconfirmed + its reason)
 *      now rides along as `persistence.confirmation`.
 *   3. the SAME failure used to carry nothing about WHY the forceSave was never even requested --
 *      save-ack.cjs's own precondition check (barrier.cjs's preconditionOf()) now rides along as
 *      `persistence.precondition` ({state, reason, waitedMs}), the one piece of evidence that
 *      names WHICH of save-ack.cjs's own precondition reasons blocked the save on the real file.
 *
 * None of these additions change `ok`/`editOk`/`stage`/the top-level `reason`: all are read-outs
 * of data `final` already carried (write-tools.cjs's failureOf()/mapExecutionResult never computed
 * anything new), so an existing caller reading only the pre-existing keys is unaffected.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { mapExecutionResult } = require('../../src/server/write-tools.cjs');

const v = { fileId: 'f1', task: { id: 't1', steps: [{}] } };

test('GH #478b: a DISPATCHED_OUTCOME_UNKNOWN operation with a failed L1 carries findCount/replaceCount/expectedCount under failure.verifyEvidence', () => {
  const final = {
    openFailure: null,
    ok: false, editOk: false, outcome: 'task-save-not-confirmed', documentOutcome: 'FAILED', mutationCertainty: 'UNCERTAIN', authority: 'DISPATCH_ONLY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: null, cleanupOutcome: 'SUCCESS',
    persistence: { ok: true, outcome: 'forceSave-can-save-false', editorClean: true },
    execution: {
      appliedOperations: [{
        operationId: 's1', status: 'DISPATCHED_OUTCOME_UNKNOWN',
        // exactly what core/verification/orchestrate.cjs's runHook() builds: { ...out, ...context }
        // where out = shape-text-replace.cjs's own verifyPrimitive() return
        evidence: { ok: false, evidence: { sheet: 'S', name: 'Box 1', findCount: 1, replaceCount: 0, expectedCount: 1, proof: 'fresh-live-drawing.text.read' }, operationId: 's1' },
        uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', dispatchEvidence: { ok: true, dispatched: true, outcome: 'command-completed', error: null, reason: null } },
      }],
      primitiveVerification: [{ evidence: { operationId: 's1' }, verdict: 'FAIL' }],
      preservationVerification: [],
      wholeTaskVerification: null,
      operationAccounting: null,
    },
  };
  const r = mapExecutionResult(final, v);
  const op = r.operations[0];
  assert.equal(op.status, 'DISPATCHED_OUTCOME_UNKNOWN');
  assert.equal(op.l1, 'FAIL');
  assert.ok(op.failure, JSON.stringify(op));
  assert.equal(op.failure.stage, 'DISPATCH');
  assert.equal(op.failure.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', 'the generic uncertainty reason is unchanged, not overwritten');
  assert.deepEqual(op.failure.verifyEvidence, { findCount: 1, replaceCount: 0, expectedCount: 1 });
});

test('GH #478b: the verify evidence\'s OWN reason (a gate failure, not a count mismatch) lands as verifyEvidence.reason, never overwriting the top-level reason', () => {
  const final = {
    openFailure: null, ok: false, editOk: false, outcome: 'x', documentOutcome: 'FAILED', mutationCertainty: 'UNCERTAIN', authority: 'DISPATCH_ONLY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: null, cleanupOutcome: 'SUCCESS', persistence: { ok: true },
    execution: {
      appliedOperations: [{
        operationId: 's1', status: 'DISPATCHED_OUTCOME_UNKNOWN',
        evidence: { ok: false, evidence: { reason: 'xlsx-shape-text-unobservable', why: 'CAPABILITY_MISSING' }, operationId: 's1' },
        uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', dispatchEvidence: { ok: true } },
      }],
      primitiveVerification: [{ evidence: { operationId: 's1' }, verdict: 'FAIL' }],
      preservationVerification: [], wholeTaskVerification: null, operationAccounting: null,
    },
  };
  const op = mapExecutionResult(final, v).operations[0];
  assert.equal(op.failure.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', 'top-level reason untouched');
  assert.equal(op.failure.verifyEvidence.reason, 'xlsx-shape-text-unobservable', 'the verify evidence\'s own reason is reachable, under its own key');
});

test('no regression: a DISPATCHED_OUTCOME_UNKNOWN without L1 evidence (a pre-mutation named refusal) carries no verifyEvidence key', () => {
  const final = {
    openFailure: null, ok: false, editOk: false, outcome: 'x', documentOutcome: 'FAILED', mutationCertainty: 'UNCERTAIN', authority: 'DISPATCH_ONLY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: null, cleanupOutcome: 'SUCCESS', persistence: { ok: true },
    execution: {
      appliedOperations: [{
        operationId: 's1', status: 'DISPATCHED_OUTCOME_UNKNOWN',
        evidence: { ok: false, dispatched: true, outcome: 'script-match-spans-runs', evidence: { ok: false, stage: 'match-spans-runs', paragraphIndex: 0, fullCount: 1, perRunCount: 0 }, error: null, stage: 'match-spans-runs' },
        uncertainty: { reason: 'DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', dispatchEvidence: { ok: false, dispatched: true, outcome: 'script-match-spans-runs', evidence: { ok: false, stage: 'match-spans-runs', paragraphIndex: 0, fullCount: 1, perRunCount: 0 }, error: null, stage: 'match-spans-runs' } },
      }],
      primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null,
    },
  };
  const op = mapExecutionResult(final, v).operations[0];
  assert.equal(op.failure.dispatchStage, 'match-spans-runs', 'the GH #433 mechanism still works unchanged');
  assert.equal('verifyEvidence' in op.failure, false, 'no verify ran, so nothing to surface -- not an empty object either');
});

test('GH #478b: a FAILED persistence (forceSave-unavailable) carries the barrier\'s own confirmation state/reason', () => {
  const final = {
    openFailure: null, ok: false, editOk: true, outcome: 'task-persistence-barrier-failed', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'PRIMITIVE_LIVE_VERIFY_ONLY', noOp: false,
    persistenceOutcome: 'FAILED', persistenceState: 'FAILED',
    saveEvidence: { state: 'FAILED', reason: 'forceSave-unavailable', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: false, outcome: 'forceSave-unavailable', before: {}, after: null, events: [], reads: 1, waitMs: 12,
      confirmation: { state: 'unconfirmed', reason: 'precondition:editor-has-unsent-changes' },
      precondition: { state: 'unverified', reason: 'editor-has-unsent-changes', waitedMs: 1234 } },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal(r.persistence.outcome, 'FAILED');
  assert.equal(r.persistence.state, 'FAILED');
  assert.equal(r.persistence.reason, 'forceSave-unavailable', 'unchanged, read from saveEvidence.reason as before');
  assert.deepEqual(r.persistence.confirmation, { state: 'unconfirmed', reason: 'precondition:editor-has-unsent-changes' });
  assert.deepEqual(r.persistence.precondition, { state: 'unverified', reason: 'editor-has-unsent-changes', waitedMs: 1234 }, 'the review\'s own root-cause ask: WHICH precondition reason, and how long it waited');
});

test('GH #478b U5: the precondition\'s own lock/participant diagnostic bundle passes through mapExecutionResult whole, unmodified', () => {
  const final = {
    openFailure: null, ok: false, editOk: true, outcome: 'task-persistence-barrier-failed', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'PRIMITIVE_LIVE_VERIFY_ONLY', noOp: false,
    persistenceOutcome: 'FAILED', persistenceState: 'FAILED',
    saveEvidence: { state: 'FAILED', reason: 'forceSave-unavailable', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: false, outcome: 'forceSave-unavailable', before: {}, after: null, events: [], reads: 1, waitMs: 30004,
      confirmation: { state: 'unconfirmed', reason: 'precondition:timeout:editor-has-unsent-changes' },
      precondition: { state: 'unverified', reason: 'timeout:editor-has-unsent-changes', waitedMs: 30004,
        canSave: { polls: 3000, alwaysTrue: true },
        saveLock: { requested: 1, responded: 1, granted: 0, denied: 1, deniedWithError: 0 },
        objectLock: { requested: 1, requestedBlocks: 1, responded: 1, respondedBlocks: 1, heldBlocks: 1, availableBlocks: 0 },
        participants: { count: 2, waitAuth: false } } },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.deepEqual(r.persistence.precondition, final.persistence.precondition, 'the whole bundle rides along, nothing dropped and nothing added');
});

test('no regression: a SUCCESSFUL persistence with no barrier confirmation object carries no confirmation key', () => {
  const final = {
    openFailure: null, ok: true, editOk: true, outcome: 'task-complete', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'LIVE_VERIFY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: { state: 'EDITOR_CLEAN', reason: 'barrier:driver-provides-no-save-confirmation', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: true, outcome: 'forceSave-can-save-false', editorClean: true },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal('confirmation' in r.persistence, false);
});

/**
 * GH #478b U7 point 3 (owner GO, 2026-11-11 -- see direct-internal-rules.cjs's own EDITOR_SESSION
 * entry for the citation; receipt gap a maintainer's own LIVE run found, card comment #ref): the
 * driver's forceSave() nudge (xlsx-driver.cjs/docx-driver.cjs) carries `saveTriggered`/
 * `saveTriggerReason` on its own return value, barrier.cjs's persist() threads it onto
 * `persistence.saveTriggered`/`persistence.saveTriggerReason` -- but mapExecutionResult() never
 * read either into the receipt, so a caller could not tell the save was product-initiated, not
 * autosave or the user's own Ctrl+S.
 */
test('GH #478b U7 point 3: a FORCESAVE_CONFIRMED save that the nudge started carries saveTriggered true + saveTriggerReason', () => {
  const final = {
    openFailure: null, ok: true, editOk: true, outcome: 'task-complete', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'LIVE_VERIFY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'FORCESAVE_CONFIRMED',
    saveEvidence: { state: 'FORCESAVE_CONFIRMED', reason: 'forcesave-confirmed', meaning: 'the server reported the save of this acknowledged editor state as successful', storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: true, outcome: 'forceSave-can-save-false', editorClean: true,
      confirmation: { state: 'confirmed', reason: 'forcesave-confirmed' },
      precondition: { state: 'verified', reason: 'last-save-acked', waitedMs: 0 },
      saveTriggered: true, saveTriggerReason: 'autosave-off-single-session' },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal(r.persistence.saveTriggered, true);
  assert.equal(r.persistence.saveTriggerReason, 'autosave-off-single-session');
});

test('GH #478b U7 point 3: a FAILED persistence (forceSave-unavailable) also carries saveTriggered when the barrier reports it', () => {
  const final = {
    openFailure: null, ok: false, editOk: true, outcome: 'task-persistence-barrier-failed', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'PRIMITIVE_LIVE_VERIFY_ONLY', noOp: false,
    persistenceOutcome: 'FAILED', persistenceState: 'FAILED',
    saveEvidence: { state: 'FAILED', reason: 'forceSave-unavailable', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: false, outcome: 'forceSave-unavailable', before: {}, after: null, events: [], reads: 1, waitMs: 12,
      confirmation: { state: 'unconfirmed', reason: 'precondition:editor-has-unsent-changes' },
      precondition: { state: 'unverified', reason: 'editor-has-unsent-changes', waitedMs: 1234 },
      saveTriggered: false },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal(r.persistence.saveTriggered, false, 'the nudge\'s own condition was not met -- present and false, not omitted');
  assert.equal('saveTriggerReason' in r.persistence, false, 'no reason when the nudge never fired');
});

test('no regression: a SUCCESSFUL persistence with no saveTriggered on the barrier result (an older driver shape) carries no saveTriggered key', () => {
  const final = {
    openFailure: null, ok: true, editOk: true, outcome: 'task-complete', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'LIVE_VERIFY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: { state: 'EDITOR_CLEAN', reason: 'barrier:driver-provides-no-save-confirmation', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: true, outcome: 'forceSave-can-save-false', editorClean: true },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal('saveTriggered' in r.persistence, false);
  assert.equal('saveTriggerReason' in r.persistence, false);
});

/**
 * GH #478b U10 (LIVE finding on the deployed U9 binary): the U9 fail-fast fired in production
 * (precondition reason editor-switched-to-view-only, a few milliseconds instead of the old
 * 30-second timeout) -- but the tool receipt's persistence object carried no viewModeTimeline,
 * because mapExecutionResult() whitelists which barrier-result keys ride along and this one
 * was never added. barrier.cjs's own viewModeTimelineOf() already produces the object on the
 * barrier result one layer down; the seam is this projection, not the barrier.
 */
test('GH #478b U10: a FAILED persistence (editor-switched-to-view-only) carries the barrier\'s own viewModeTimeline', () => {
  const final = {
    openFailure: null, ok: false, editOk: true, outcome: 'task-persistence-barrier-failed', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'PRIMITIVE_LIVE_VERIFY_ONLY', noOp: false,
    persistenceOutcome: 'FAILED', persistenceState: 'FAILED',
    saveEvidence: { state: 'FAILED', reason: 'forceSave-unavailable', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: false, outcome: 'forceSave-unavailable', before: {}, after: null, events: [], reads: 1, waitMs: 12,
      confirmation: { state: 'unconfirmed', reason: 'precondition:editor-switched-to-view-only' },
      precondition: { state: 'unverified', reason: 'editor-switched-to-view-only', waitedMs: 12 },
      viewModeTimeline: { atReady: false, afterDispatch: true, underBarrierFirstTrueAtMs: 8 } },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.deepEqual(r.persistence.viewModeTimeline, { atReady: false, afterDispatch: true, underBarrierFirstTrueAtMs: 8 }, 'the whole bundle rides along, nothing dropped and nothing added');
});

test('no regression: a SUCCESSFUL persistence with no viewModeTimeline on the barrier result carries no viewModeTimeline key', () => {
  const final = {
    openFailure: null, ok: true, editOk: true, outcome: 'task-complete', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'LIVE_VERIFY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'FORCESAVE_CONFIRMED', saveEvidence: { state: 'FORCESAVE_CONFIRMED', reason: 'forcesave-confirmed', meaning: 'the server reported the save of this acknowledged editor state as successful', storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: true, outcome: 'forceSave-can-save-false', editorClean: true, confirmation: { state: 'confirmed', reason: 'forcesave-confirmed' } },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal('viewModeTimeline' in r.persistence, false, 'rendes sikeres feladat -- a kulcs nincs ott (in operator)');
});

/**
 * GH #480 U4b kor3 (pont 3 + pont 5): a TASK-level planning-
 * observation failure (NO operation ever existed -- `appliedOperations` is empty, so
 * `failureOf()`'s own per-operation `detail` never applies) carries its own detail string on
 * `exec.stopDetail`, and the governing observation's enrichment state on `exec.enrichmentState`
 * (executor.cjs's own `finish()`, GH #480 U4b kor3) -- neither reached the caller before this.
 * Built by hand from the ACTUAL shape measured against the real executor+fake driver in
 * test/acceptance/docx-gh480-u4b-enrichment-scope.test.cjs ('enrichmentState is present and
 * named -- FAILED ... its own stopDetail/detail string travels with it'), not guessed.
 */
test('GH #480 U4b kor3: a planning-observation enrichment-required failure surfaces BOTH detail and enrichmentState, with no operations to shadow them', () => {
  const final = {
    openFailure: null, ok: false, editOk: false, outcome: 'planning-observation-required-enrichment-failed', documentOutcome: null, mutationCertainty: null, authority: 'PLAN_ONLY', noOp: false,
    persistenceOutcome: null, persistenceState: null, saveEvidence: null, cleanupOutcome: 'SUCCESS',
    persistence: { ok: true },
    execution: {
      executionOk: false, outcome: 'planning-observation-required-enrichment-failed', authority: 'PLAN_ONLY', noOp: false,
      appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null,
      stopDetail: 'package read failed', enrichmentState: 'FAILED',
    },
  };
  const r = mapExecutionResult(final, v);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'package read failed');
  assert.equal(r.enrichmentState, 'FAILED');
});

test('no regression: a SUCCESSFUL task with a FAILED/empty operation already carrying its OWN detail is not shadowed by exec.stopDetail', () => {
  const final = {
    openFailure: null, ok: false, editOk: true, outcome: 'execution-stopped', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'PRIMITIVE_LIVE_VERIFY_ONLY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'FORCESAVE_CONFIRMED', saveEvidence: { state: 'FORCESAVE_CONFIRMED', reason: 'forcesave-confirmed', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: true },
    execution: {
      appliedOperations: [{ operationId: 's1', status: 'TARGET_NOT_FOUND', evidence: { ok: false, evidence: { reason: 'accept-change-target-not-found' }, operationId: 's1' } }],
      primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null,
      // a task-level stopDetail would NOT normally coexist with a real operation, but proves the
      // guard: firstFailed present -> taskLevelDetail stays null, the operation's own reason wins.
      stopDetail: 'should-never-surface-here', enrichmentState: 'APPLIED',
    },
  };
  const r = mapExecutionResult(final, v);
  assert.equal('detail' in r, false, 'the operation-level failure already has its own reason -- exec.stopDetail is not surfaced on top of it');
  assert.equal(r.enrichmentState, 'APPLIED', 'enrichmentState is unconditional -- it is not scoped to the no-operations branch the way detail is');
});

test('no regression: a plain task with no enrichmentState at all carries no enrichmentState key', () => {
  const final = {
    openFailure: null, ok: true, editOk: true, outcome: 'task-complete', documentOutcome: 'SUCCESS', mutationCertainty: 'CERTAIN', authority: 'LIVE_VERIFY', noOp: false,
    persistenceOutcome: 'SUCCESS', persistenceState: 'FORCESAVE_CONFIRMED', saveEvidence: { state: 'FORCESAVE_CONFIRMED', reason: 'forcesave-confirmed', meaning: null, storedContentVerified: false },
    cleanupOutcome: 'SUCCESS',
    persistence: { ok: true },
    execution: { appliedOperations: [], primitiveVerification: [], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null },
  };
  const r = mapExecutionResult(final, v);
  assert.equal('enrichmentState' in r, false);
  assert.equal('detail' in r, false);
});
