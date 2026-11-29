'use strict';

const { driverOf } = require('../session/internal.cjs');
const { defaultWait } = require('../session/open.cjs');

/**
 * Persistence barrier — M0 section 8.2.
 *
 *   mechanism   forceSave(), then poll canSave() until false, or timeout
 *   parameters  timeoutMs 15000, pollMs 100   (identical in both sources today — kept)
 *
 * RESULT (M7 save contract, owner GO owner channel): ok means the editor reported nothing left to save -- EDITOR_CLEAN,
 * never PERSISTED. The driver's own forcesave confirmation is carried as `confirmation` (confirmed | unconfirmed, with
 * the reason); a driver that reports none (no save observer, e.g. DOCX today) is `driver-provides-no-save-confirmation`
 * -- nothing is invented for it. A persistence failure NEVER reports success (M0 F7).
 *
 * The poll is a condition-based wait bounded by a timeout, not a fixed delay standing in for
 * correctness (invariant 6, owner requirement 17): the loop exits on the observed predicate.
 *
 * EXCEPTION POLICY. A transport can THROW instead of returning a refusal, and a raw exception
 * escaping here would leave the caller with no FinalTaskResult at all — the lifecycle would close
 * the editor and then rethrow. Each driver call is therefore wrapped AT ITS OWN BOUNDARY, where
 * the contract is known, and normalized into a distinct outcome. This is deliberately not a
 * catch-all around the barrier: a programmer error inside this module still propagates.
 */

const DEFAULT_TIMEOUT_MS = 15000;
const DEFAULT_POLL_MS = 100;

async function persist(handle, { timeoutMs = DEFAULT_TIMEOUT_MS, pollMs = DEFAULT_POLL_MS, wait, viewModeAtReady, viewModeAfterDispatch } = {}) {
  const metrics = handle.metrics;
  const waitFor = wait || defaultWait;
  const driver = driverOf(handle);
  const events = [];
  const startedAt = metrics.clock.now();
  let reads = 0;
  // GH #478b U9: the caller's own two isViewMode-timeline points (lifecycle.cjs: atReady, right
  // after dispatch), carried through unconditionally -- `viewModeTimelineOf` below is additive
  // and OMITTED entirely when a caller passes neither (byte-identical for every pre-U9 caller,
  // the SAME convention confirmationOf/preconditionOf already follow).
  // Returns a SPREADABLE object ({} or {viewModeTimeline}), never a bare key set to `undefined`
  // -- `{...x, k: undefined}` still creates an OWN `k` property (`'k' in x` is true), which would
  // break the "omitted entirely" contract above.
  const timelineField = forced => {
    const t = viewModeTimelineOf(viewModeAtReady, viewModeAfterDispatch, forced);
    return t === undefined ? {} : { viewModeTimeline: t };
  };

  const before = await probeCanSave(driver, handle, metrics);
  reads += 1;
  events.push({ event: 'before', canSave: before.canSave, ok: before.ok, threw: before.threw === true });
  if (before.threw) {
    // The very first probe threw: nothing was saved and nothing can be polled.
    return fail('canSave-threw', {
      before,
      after: null,
      events,
      reads,
      waitMs: elapsed(metrics, startedAt),
      exception: { stage: 'canSave-initial', message: before.detail, name: before.errorName },
      ...timelineField(null),
    });
  }

  let forced;
  try {
    forced = await driver.forceSave(handle);
  } catch (err) {
    // The transport threw. Distinct from a refusal: the editor was never asked successfully, and
    // the detail is kept as evidence rather than being flattened into a timeout.
    events.push({ event: 'forceSave', ok: false, threw: true, detail: err.message });
    return fail('forceSave-threw', {
      before,
      after: null,
      events,
      reads,
      waitMs: elapsed(metrics, startedAt),
      exception: { stage: 'forceSave', message: err.message, name: err.name },
      ...timelineField(null),
    });
  }
  events.push({ event: 'forceSave', ok: forced && forced.ok === true, detail: (forced && forced.detail) || null });
  if (!forced || forced.ok !== true) {
    // The editor could not be asked to save at all. Fail closed; F7 downgrades the task result.
    // GH #478b (LIVE finding): `confirmation` answers "was the save confirmed"; on a
    // forceSave-unavailable failure the request was never even SENT, and save-ack.cjs's own
    // precondition check (every change sent, the last send an acked final chunk) is the only
    // thing that says WHY -- carried separately here, see preconditionOf().
    return fail('forceSave-unavailable', { before, after: null, events, reads, waitMs: elapsed(metrics, startedAt), confirmation: confirmationOf(forced), precondition: preconditionOf(forced), saveTriggered: saveTriggeredOf(forced), saveTriggerReason: saveTriggerReasonOf(forced), ...timelineField(forced) });
  }

  let attempts = 0;
  for (;;) {
    const probe = await probeCanSave(driver, handle, metrics);
    reads += 1;
    events.push({ event: 'poll', attempt: attempts + 1, canSave: probe.canSave, ok: probe.ok, threw: probe.threw === true });

    if (probe.threw) {
      // A throw DURING polling is not a timeout: the barrier's own state is unknown from here,
      // so it is reported as its own outcome with the exception kept as evidence.
      return fail('canSave-threw', {
        before,
        after: probe,
        events,
        reads,
        waitMs: elapsed(metrics, startedAt),
        exception: { stage: 'canSave-poll', attempt: attempts + 1, message: probe.detail, name: probe.errorName },
        ...timelineField(forced),
      });
    }

    if (probe.ok === true && probe.canSave === false) {
      // The editor reports nothing left to save: EDITOR_CLEAN. Whether the server confirmed the save is the driver's
      // own paired confirmation, carried as is -- canSave never stands in for it.
      return {
        ok: true,
        outcome: 'forceSave-can-save-false',
        editorClean: true,
        confirmation: confirmationOf(forced),
        precondition: preconditionOf(forced),
        saveTriggered: saveTriggeredOf(forced),
        saveTriggerReason: saveTriggerReasonOf(forced),
        ...timelineField(forced),
        before,
        after: probe,
        events,
        reads,
        waitMs: elapsed(metrics, startedAt),
      };
    }

    attempts += 1;
    if (attempts * pollMs >= timeoutMs) {
      return fail('forceSave-timeout', {
        before,
        after: probe,
        events,
        reads,
        waitMs: elapsed(metrics, startedAt),
        ...timelineField(forced),
      });
    }
    await waitFor(pollMs);
  }
}

/** GH #478b U9: `atReady`/`afterDispatch` are the CALLER's two isViewMode-timeline points
 * (lifecycle.cjs); `underBarrierFirstTrueAtMs` is the barrier's OWN third point, read off the
 * driver's forceSave() result (which carries save-ack.cjs's own `viewModeFirstTrueAtMs` inside
 * `forced.forceSave.precondition`, when a readEditorState reader was wired into that call --
 * U9's other half). `undefined` (field omitted entirely) when the caller passed NEITHER
 * `viewModeAtReady` nor `viewModeAfterDispatch` -- byte-identical to every pre-U9 persist()
 * caller, the same convention confirmationOf/preconditionOf already follow. */
function viewModeTimelineOf(viewModeAtReady, viewModeAfterDispatch, forced) {
  if (viewModeAtReady === undefined && viewModeAfterDispatch === undefined) return undefined;
  const pre = forced && forced.forceSave && forced.forceSave.precondition;
  return {
    atReady: viewModeAtReady === undefined ? null : viewModeAtReady,
    afterDispatch: viewModeAfterDispatch === undefined ? null : viewModeAfterDispatch,
    underBarrierFirstTrueAtMs: pre && typeof pre.viewModeFirstTrueAtMs !== 'undefined' ? pre.viewModeFirstTrueAtMs : null,
  };
}

async function probeCanSave(driver, handle, metrics) {
  metrics.count('persistencePolls');
  let probe;
  try {
    probe = await driver.canSave(handle);
  } catch (err) {
    // Normalized at the boundary, and marked `threw` so the caller can tell a thrown probe from
    // a probe that merely reported "still saving".
    return { ok: false, canSave: null, threw: true, detail: err.message, errorName: err.name };
  }
  return probe && typeof probe.canSave === 'boolean'
    ? probe
    : { ok: false, canSave: null, detail: (probe && probe.detail) || 'no canSave result' };
}

/** The driver's forcesave confirmation, normalized; a driver without one gets an explicit "none", never a guess. */
function confirmationOf(forced) {
  if (!forced || typeof forced.confirmed !== 'boolean') return { state: 'unconfirmed', reason: 'driver-provides-no-save-confirmation' };
  const fs = forced.forceSave || {};
  return { state: forced.confirmed ? 'confirmed' : 'unconfirmed', reason: fs.reason || (forced.confirmed ? 'confirmed' : 'unconfirmed') };
}

/** GH #478b U7 point 3 (owner GO, 2026-11-11 -- see direct-internal-rules.cjs's own
 * EDITOR_SESSION entry for the citation): whether the driver's forceSave() nudged the editor's own internal
 * asc_Save() before entering the precondition wait. `null` when the driver reports nothing (an
 * older driver shape, or one with no such nudge) -- never a guessed state, the same discipline
 * confirmationOf()/preconditionOf() already follow. */
function saveTriggeredOf(forced) {
  return forced && typeof forced.saveTriggered === 'boolean' ? forced.saveTriggered : null;
}

/** The nudge's own named reason (e.g. 'autosave-off-single-session'), present only when
 * saveTriggeredOf() is true -- `null` otherwise (never fired, or an older driver shape). */
function saveTriggerReasonOf(forced) {
  return forced && forced.saveTriggered === true && typeof forced.saveTriggerReason === 'string' ? forced.saveTriggerReason : null;
}

/**
 * GH #478b (LIVE finding): save-ack.cjs's OWN precondition check (confirmForceSave()'s `pre` --
 * every change sent, the last send an acked final chunk, nothing left to send) is the only thing
 * that names WHY a forceSave was never even requested (precondition reasons: anomaly |
 * save-outstanding | save-cycle-open | editor-has-unsent-changes | last-send-not-an-acked-final |
 * mutated-without-observed-save | timeout). `confirmationOf()` above answers a DIFFERENT question
 * ("was the save confirmed") and already folds this into its own `reason` string
 * (`precondition:<reason>`) -- this function surfaces the SAME data structured, with `waitedMs`,
 * which `confirmationOf()` does not carry at all. `null` when the driver reports nothing (no
 * observer, or an older driver shape) -- never a guessed state.
 */
function preconditionOf(forced) {
  const pre = forced && forced.forceSave && forced.forceSave.precondition;
  if (!pre || typeof pre !== 'object') return null;
  // GH #478b U5 (LIVE finding, card's own KERES): canSave/saveLock/objectLock/participants,
  // additive and each only when save-ack.cjs's own awaitSaveAck() carried one -- NOT just WHICH
  // reason blocked the save, but what was actually holding it back while it waited: how many
  // times canSave was polled and whether it was always true; the save-lock request/grant/denial
  // counters (the KOD-LELET fix -- a denial used to be silently dropped); the object-lock
  // request/response counters (held vs available, no block identity); the other participants'
  // count. No username, block identity or document content crosses this boundary.
  // GH #478b U7: the five editor-session
  // scalars (autoSaveGap/canUnlockDocument/isViewMode/collaborative/customizationAutosave), when
  // save-ack.cjs's own awaitSaveAck() carried one -- additive the SAME way canSave/saveLock/
  // objectLock/participants already are. `pre.editor` can be an object (success) OR a single
  // 'UNOBSERVABLE:<reason>' string (the reader failed/threw) -- both pass through unchanged, this
  // function never re-interprets which one it got.
  return { state: pre.state, reason: pre.reason, waitedMs: typeof pre.waitedMs === 'number' ? pre.waitedMs : null,
    ...(pre.canSave && typeof pre.canSave === 'object' ? { canSave: pre.canSave } : {}),
    ...(pre.saveLock && typeof pre.saveLock === 'object' ? { saveLock: pre.saveLock } : {}),
    ...(pre.objectLock && typeof pre.objectLock === 'object' ? { objectLock: pre.objectLock } : {}),
    ...(pre.participants && typeof pre.participants === 'object' ? { participants: pre.participants } : {}),
    ...(pre.editor !== undefined ? { editor: pre.editor } : {}) };
}

function elapsed(metrics, startedAt) {
  return metrics.clock.now() - startedAt;
}

function fail(outcome, rest) {
  // A failed barrier never reports a save — the authority stays at the execution's level.
  return { ok: false, outcome, authority: 'PRIMITIVE_LIVE_VERIFY_ONLY', writeAllowed: false, ...rest };
}

module.exports = { persist, DEFAULT_TIMEOUT_MS, DEFAULT_POLL_MS, viewModeTimelineOf };
