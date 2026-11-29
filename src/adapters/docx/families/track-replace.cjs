'use strict';

const { resolveStableTarget } = require('../resolver.cjs');
const { trackedChangesListOf } = require('../inventory.cjs');

/**
 * DOCX `track-replace` family (GH #476, Track Changes 9/10, parent #467): replace_text_tracked
 * { selector: { text }, findText, replaceText }. Replaces the ONE, UNAMBIGUOUS occurrence of
 * `findText` within the ONE existing paragraph whose CURRENT, full text equals `selector.text`
 * (resolveStableTarget, the SAME resolver every selector={text} family already uses) with
 * `replaceText`, as a TRACKED deletion-then-insertion -- both w:del/w:ins authored by the
 * AUTHENTICATED Nextcloud session user, never a caller-supplied value (the SAME mechanism
 * track-delete.cjs/track-insert.cjs already use, see lower()'s own comment). V1 SCOPE, NAMED:
 * `findText` must be a single, unambiguous substring of the target's CURRENT live text -- a
 * mid-text occurrence count of 0 or 2+ refuses named, never guessed (the SAME discipline
 * track-delete.cjs already carries).
 *
 * ENGINE PATH (GH #476 U1, LIVE on prod /7, SAME_RANGE_AFTER, N=5/5): the run-boundary
 * padded/GetText-verified delete range (the SAME lookup track-delete.cjs/track-insert.cjs's
 * commandBody already uses -- `GetRange(at, at+len+pad)`, widened pad-by-pad until a range whose
 * own `GetText()` is EXACTLY `findText`), inside the document-global `SetTrackRevisions(bool)`
 * bracket (no author argument, the SAME mechanism GH #474 v11 / GH #475 U1 already proved).
 * `ApiRange.Delete()` runs on that verified range, and `replaceText` is then inserted DIRECTLY ON
 * THE SAME RANGE OBJECT (`oldRange.AddText(replaceText, 'after')`) -- NO position arithmetic at
 * all, and crucially NOT a fresh range re-derived from the raw word length (U1's own v3 bug: the
 * delete range actually removed `at` to `at+len+pad`, the padded end, but a naive re-derivation
 * from the unpadded length alone landed the insert one level up, inside the deleted word's own
 * span). U1's two measured variants (SAME_RANGE_AFTER vs END_FRESH_RANGE, both derived from the
 * SAME verified range/pad) both reached 5/5 clean DEL_BEFORE_INS; SAME_RANGE_AFTER ships here
 * because it needs no second range lookup at all.
 *
 * FORMATTING: U1's OWN MEASURED SURPRISE, the decisive finding: the explicit
 * `GetTextPr()`/`SetTextPr()` capture-and-copy step does NOT run on this engine
 * (`AddText(text, 'after')` on an already-deleted range relocates nothing a `SetTextPr` call could
 * target) -- AND it is not needed: the inserted run AMBIENTLY inherits the deleted run's own
 * formatting (Bold measured, 5/5), because `AddText('after')` on the SAME range object inserts
 * directly into the position/context the deleted run occupied. Per the explicit U1 acceptance
 * decision: the U2 family does NOT carry an explicit format-copy step -- this file has none.
 * Formatting preservation is MEASURED by the harness (verifyPrimitive/the main harness below),
 * never actively engineered here.
 *
 * AUTHOR: `meta.sessionAuthor: true` on `lower()`'s returned command -- the driver's pre-dispatch
 * identity gate (no reliable session identity, no dispatch) and the VERIFICATION side's expected
 * identity, exactly as track-delete.cjs's/track-insert.cjs's own header comments document; the
 * write call itself takes no author argument. The step schema carries no author/user field, and
 * the PRE-EXISTING `IDENTITY_KEYS`/`REQUESTER_FIELDS` denylist (broker-config-source.cjs,
 * read-tools.cjs, write-tools.cjs) already refuses any such field name before this family is ever
 * reached.
 */

const INTENTS = Object.freeze(['replace_text_tracked']);

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'selector', 'findText', 'replaceText'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel) || Object.keys(sel).join(',') !== 'text' || typeof sel.text !== 'string' || !sel.text.trim()) {
    return { ok: false, detail: `step ${index}: replace_text_tracked requires a selector: { text } -- the target paragraph's CURRENT, full text` };
  }
  if (typeof step.findText !== 'string' || !step.findText) {
    return { ok: false, detail: `step ${index}: replace_text_tracked requires findText (a non-empty string, the ONE unambiguous occurrence of which is replaced in the target paragraph's CURRENT text as a tracked change)` };
  }
  if (typeof step.replaceText !== 'string' || !step.replaceText) {
    return { ok: false, detail: `step ${index}: replace_text_tracked requires replaceText (a non-empty string; an empty replaceText is delete_text_tracked's job, not this intent's)` };
  }
  if (step.findText === step.replaceText) {
    return { ok: false, detail: `step ${index}: replace_text_tracked requires findText !== replaceText -- a no-op replacement is not a tracked change` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: 'replace_text_tracked', selector: { text: sel.text }, findText: step.findText, replaceText: step.replaceText,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- classify / resolve ----------------------------------------------------------------------

function trackedListOf(primary) {
  return trackedChangesListOf((primary && primary.document) || null, (primary && primary.blocks) || []);
}

/** The target's own `engineInternalId`, when it resolves to a real one (never
 * 'UNOBSERVABLE:...') -- the SAME paragraph-binding track-delete.cjs/track-insert.cjs already use,
 * reused here so an already-pending deletion in a DIFFERENT paragraph that happens to carry the
 * same text can never block this one. */
function engineIdOf(target) {
  return target && typeof target.engineInternalId === 'string' && target.engineInternalId.indexOf('UNOBSERVABLE:') !== 0 ? target.engineInternalId : null;
}

/** Counts of `needle` inside `text` -- a plain, case-sensitive substring count (never normalized:
 * a pending deletion acts on the LIVE text's own characters, the SAME discipline track-delete.cjs
 * already carries). */
function occurrenceCount(text, needle) {
  if (!needle) return 0;
  let count = 0; let from = 0;
  for (;;) {
    const at = text.indexOf(needle, from);
    if (at < 0) break;
    count += 1;
    from = at + needle.length;
  }
  return count;
}

/**
 * 0/2+ matches on the CURRENT, full paragraph text -> FAIL_CLOSED, named, never guessed -- the
 * SAME `resolveStableTarget()` every selector={text} family already uses. NO #418 track-changes
 * gate call here: this intent is EXEMPT (adapter.cjs TRACK_CHANGES_GATE_EXEMPT_INTENTS), the SAME
 * reasoning insert_text_tracked/delete_text_tracked already carry (it REPLACES a span rather than
 * disturbing an unrelated existing pending change).
 *
 * THREE more named refusals, specific to this family, NONE of them guessed:
 *   0/2+ occurrences of `findText` in the target's own CURRENT text (the SAME "never guess which
 *     one" discipline as the paragraph-level match, and track-delete.cjs's own word-count check)
 *   `findText` already a PENDING deletion bound to this SAME paragraph (read from the #469
 *     tracked-changes list, trackedChangesListOf, the SAME mechanism track-delete.cjs's classify
 *     already uses, for the SAME reason: a pending-deleted span stays in the live GetText(), so a
 *     naive indexOf would find text that is structurally already gone)
 */
function classify(primary, op) {
  const r = resolveStableTarget(primary, op.selector);
  if (!r.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `replace-text-tracked-target-${String(r.ambiguity).toLowerCase()}` } };
  const count = occurrenceCount(r.target.text, op.findText);
  if (count === 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-tracked-word-not_found' } };
  if (count > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-tracked-word-ambiguous', occurrences: count } };
  const list = trackedListOf(primary);
  if (!list) return { state: 'FAIL_CLOSED', evidence: { reason: 'tracked-changes-unreadable' } };
  const targetId = engineIdOf(r.target);
  const alreadyDeleted = list.changes.some(c => c.type === 'deletion' && c.value === op.findText && (targetId ? !!c.object && c.object.engineInternalId === targetId : true));
  if (alreadyDeleted) return { state: 'FAIL_CLOSED', evidence: { reason: 'replace-text-tracked-target-already-deleted', paragraphBound: targetId !== null } };
  return { state: 'APPLY', evidence: { text: op.selector.text } };
}

/** Re-reads fresh (never trusts classify()'s own evidence) -- a mismatch here is a SEPARATE,
 * later-in-time gate than classify()'s, closing part of the classify-to-dispatch window. */
function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const r = resolveStableTarget(primary, op.selector);
  if (!r.ok) return { ok: false, target: null, selector, ambiguity: r.ambiguity };
  return { ok: true, target: r.target, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && typeof target.text === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'replace-text-tracked-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

/** `meta.sessionAuthor: true` -- the driver (docx-driver.cjs's `dispatch()`) resolves the author
 * from the signed editor config, the SAME pre-dispatch identity gate track-delete.cjs's/
 * track-insert.cjs's own `lower()` uses; the write call itself takes no author argument. */
function lower(op) {
  const meta = Object.freeze({ family: 'track-replace', action: 'replace', sessionAuthor: true, publicReceipt: true, targetText: op.selector.text, findText: op.findText, replaceText: op.replaceText });
  return { kind: 'callCommand', body: commandBody(op.selector.text, op.findText, op.replaceText), meta };
}

/**
 * Re-resolves the target paragraph AND re-counts `findText`'s occurrences INSIDE the script,
 * immediately before the call -- the SAME classify-to-dispatch race-window discipline
 * track-delete.cjs's/track-insert.cjs's own commandBody uses. A mismatch here lands on
 * `classifyDispatchAttempt`'s UNCERTAIN/DISPATCHED_OUTCOME_UNKNOWN branch, by the SAME
 * deliberate, owner-decided design those files' own comments document.
 *
 * The run-boundary padding loop (GH #475/#476's own mechanism, U1 LIVE-measured): widen across run
 * boundaries, accept ONLY a range whose own `GetText()` is EXACTLY `findText` -- never trusted by
 * offset alone. `winningPad` is kept in scope so the insert step (SAME_RANGE_AFTER, below) never
 * re-derives a position from the unpadded word length (U1's own v3 bug, see this file's header
 * comment) -- it needs no `winningPad`-derived offset at all, because it inserts directly on the
 * SAME range object `Delete()` just ran on.
 *
 * `ApiRange.Delete()`'s own return value is MEASURED (U1, prod /7, N=5/5: a plain boolean `true`)
 * but accepted EITHER as `true` or as an `ApiRun`-classed object, the SAME tolerance GH #474 v6
 * added for `AddText()` after finding it does not reliably return a boolean on this engine --
 * never re-guessed: if a future LIVE run finds a THIRD shape, the refusal names
 * `deletedType`/`deletedClass`, never a leaked raw object. `ApiRange.AddText(text, 'after')`'s own
 * return value is likewise measured, not assumed (U1: `true` every round) and accepted the SAME
 * tolerant way.
 *
 * The `SetTrackRevisions(true)` -> delete -> insert -> restore bracket, and the restore's own
 * never-swallowed-failure discipline, are IDENTICAL to track-delete.cjs's/track-insert.cjs's own
 * commandBody -- see those files' comments for the full reasoning; not repeated here.
 */
function commandBody(targetText, findText, replaceText) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
  const norm = s => String(s || '').replace(/\\s+/g, ' ').trim();
  const target = norm(${JSON.stringify(targetText)});
  const oldWord = ${JSON.stringify(findText)};
  const newWord = ${JSON.stringify(replaceText)};
  const opts = { Numbering: false, NewLineSeparator: '\\n' };
  const n = doc.GetElementsCount();
  let match = null; let count = 0;
  for (let i = 0; i < n; i += 1) {
    const e = doc.GetElement(i);
    if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && norm(e.GetText(opts)) === target) { match = e; count += 1; }
  }
  if (count === 0) return { ok: false, reason: 'replace-text-tracked-target-not_found', stage: 'TARGET' };
  if (count > 1) return { ok: false, reason: 'replace-text-tracked-target-ambiguous', stage: 'TARGET' };
  let liveText;
  try { liveText = match.GetText(opts); } catch (err) { return { ok: false, reason: 'target-text-read-threw', stage: 'TARGET', error: String(err).slice(0, 200) }; }
  const at = liveText.indexOf(oldWord);
  if (at < 0) return { ok: false, reason: 'replace-text-tracked-word-not_found', stage: 'WORD' };
  if (liveText.indexOf(oldWord, at + oldWord.length) !== -1) return { ok: false, reason: 'replace-text-tracked-word-ambiguous', stage: 'WORD' };
  let wasTrackOn;
  try { wasTrackOn = doc.IsTrackRevisions(); } catch (err) { return { ok: false, reason: 'track-read-threw', stage: 'TRACK_READ', error: String(err).slice(0, 200) }; }
  window.__eoCommandPhase = 'track-on';
  try { doc.SetTrackRevisions(true); } catch (err) { return { ok: false, reason: 'track-on-threw', stage: 'TRACK_ON', error: String(err).slice(0, 200), wasTrackOn }; }
  // Run-boundary padded, GetText-verified delete range (GH #475/#476's own mechanism) -- never
  // trusted by offset alone.
  const elementsOf = p => { const els = []; if (typeof p.GetElementsCount === 'function') { const m = p.GetElementsCount(); for (let j = 0; j < m; j += 1) els.push(p.GetElement(j)); } return els; };
  let runCount = 0;
  try { runCount = elementsOf(match).filter(e => e && typeof e.GetClassType === 'function' && e.GetClassType() === 'run').length; } catch (_) {}
  const maxPad = runCount > 1 ? runCount - 1 : 0;
  let oldRange = null;
  for (let pad = 0; pad <= maxPad; pad += 1) {
    try { const r0 = match.GetRange(at, at + oldWord.length + pad); if (r0 && String(r0.GetText(opts) || '') === oldWord) { oldRange = r0; break; } } catch (_) {}
  }
  if (!oldRange) {
    window.__eoCommandPhase = 'track-restore';
    let restoreErrorR = null; let trackAfterRestoreR = null;
    try { doc.SetTrackRevisions(wasTrackOn); trackAfterRestoreR = doc.IsTrackRevisions(); } catch (err) { restoreErrorR = String(err).slice(0, 200); }
    if (restoreErrorR !== null || trackAfterRestoreR !== wasTrackOn) return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore: trackAfterRestoreR, error: restoreErrorR, delOutcome: { ok: false, reason: 'replace-text-tracked-range-mismatch' } };
    return { ok: false, reason: 'replace-text-tracked-range-mismatch', stage: 'RANGE', runCount, wasTrackOn };
  }
  let delResult;
  try {
    window.__eoCommandPhase = 'delete';
    const deleted = oldRange.Delete();
    const deletedType = typeof deleted;
    let deletedClass = null;
    if (deleted && deletedType === 'object') {
      try { deletedClass = typeof deleted.GetClassType === 'function' ? deleted.GetClassType() : 'UNOBSERVABLE:no-GetClassType'; }
      catch (err) { deletedClass = 'UNOBSERVABLE:' + String(err).slice(0, 80); }
    }
    const deletedIsRun = deletedClass === 'run';
    delResult = (deleted === true || deletedIsRun) ? { ok: true } : { ok: false, reason: 'delete-refused', stage: 'DELETE', deletedType, deletedClass };
  } catch (err) {
    delResult = { ok: false, reason: 'delete-threw', stage: 'DELETE', error: String(err).slice(0, 200) };
  }
  let insResult;
  if (!delResult.ok) {
    insResult = { ok: false, reason: 'skipped-delete-failed' };
  } else {
    try {
      window.__eoCommandPhase = 'insert';
      const added = oldRange.AddText(newWord, 'after');
      const addedType = typeof added;
      let addedClass = null;
      if (added && addedType === 'object') {
        try { addedClass = typeof added.GetClassType === 'function' ? added.GetClassType() : 'UNOBSERVABLE:no-GetClassType'; }
        catch (err) { addedClass = 'UNOBSERVABLE:' + String(err).slice(0, 80); }
      }
      const addedIsRun = addedClass === 'run';
      insResult = (added === true || addedIsRun) ? { ok: true } : { ok: false, reason: 'addtext-refused', stage: 'INSERT', addedType, addedClass };
    } catch (err) {
      insResult = { ok: false, reason: 'insert-threw', stage: 'INSERT', error: String(err).slice(0, 200) };
    }
  }
  window.__eoCommandPhase = 'track-restore';
  let restoreError = null;
  let trackAfterRestore = null;
  try {
    doc.SetTrackRevisions(wasTrackOn);
    trackAfterRestore = doc.IsTrackRevisions();
  } catch (err) {
    restoreError = String(err).slice(0, 200);
  }
  if (restoreError !== null || trackAfterRestore !== wasTrackOn) {
    return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore, error: restoreError, delOutcome: delResult, insOutcome: insResult };
  }
  window.__eoCommandPhase = 'done';
  return (delResult.ok && insResult.ok) ? { ok: true } : (delResult.ok ? insResult : delResult);
} catch (err) { return { ok: false, reason: 'threw', stage: 'UNEXPECTED', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/**
 * L1/L3 (PRIMITIVE_INTEGRAL): a NEW pending 'deletion' change whose own value is `op.findText` AND
 * a NEW pending 'insertion' change whose own value is `op.replaceText`, neither already present
 * before this operation ran (the SAME before/after comparison discipline track-delete.cjs's/
 * track-insert.cjs's own verifyPrimitive uses), BOTH bound to the SAME target paragraph
 * (`engineInternalId`, the GH #474 v8 binding) -- a bare value+novelty match on either half would
 * also pass a deletion/insertion that landed in the WRONG paragraph, or a deletion in one
 * paragraph paired with an insertion in another.
 */
function verifyPrimitive(op, before, after) {
  const beforeList = trackedListOf(before && before.primary);
  if (!beforeList) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable', expectedDeletion: op.findText, expectedInsertion: op.replaceText } };
  const afterList = trackedListOf(after && after.primary);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable', expectedDeletion: op.findText, expectedInsertion: op.replaceText } };
  const beforeIds = new Set(beforeList.changes.filter(c => c.identifier).map(c => c.identifier));
  const deletionMatches = afterList.changes.filter(c => c.type === 'deletion' && c.value === op.findText && (!c.identifier || !beforeIds.has(c.identifier)));
  const insertionMatches = afterList.changes.filter(c => c.type === 'insertion' && c.value === op.replaceText && (!c.identifier || !beforeIds.has(c.identifier)));

  const targetBlock = resolveStableTarget(after && after.primary, { text: op.selector.text });
  const targetEngineId = engineIdOf(targetBlock.ok ? targetBlock.target : null);
  const paragraphBound = targetEngineId !== null;
  const dMatches = paragraphBound ? deletionMatches.filter(c => c.object && c.object.engineInternalId === targetEngineId) : deletionMatches;
  const iMatches = paragraphBound ? insertionMatches.filter(c => c.object && c.object.engineInternalId === targetEngineId) : insertionMatches;

  if (dMatches.length !== 1 || iMatches.length !== 1) {
    return {
      ok: false,
      evidence: {
        reason: dMatches.length !== 1 ? (dMatches.length === 0 ? 'after-deletion-not-found' : 'after-deletion-ambiguous') : (iMatches.length === 0 ? 'after-insertion-not-found' : 'after-insertion-ambiguous'),
        expectedDeletion: op.findText, expectedInsertion: op.replaceText, deletionMatchCount: dMatches.length, insertionMatchCount: iMatches.length, paragraphBound,
      },
    };
  }
  return { ok: true, evidence: { expectedDeletion: op.findText, expectedInsertion: op.replaceText, deletionIdentifier: dMatches[0].identifier, insertionIdentifier: iMatches[0].identifier, paragraphBound } };
}

function verifyPreservation(op, before, after) {
  return verifyPrimitive(op, before, after);
}

/** L2: the final state's pending-change list carries BOTH the deletion and the insertion,
 * paragraph-bound the SAME way verifyPrimitive() above is -- no `before` list here (L2 has none),
 * so this cannot filter by novelty, only by location when one resolves. */
function wholeTaskChecks(op, finalObservation) {
  const primary = finalObservation && finalObservation.primary;
  const list = trackedListOf(primary);
  const targetBlock = resolveStableTarget(primary, { text: op.selector.text });
  const targetEngineId = engineIdOf(targetBlock.ok ? targetBlock.target : null);
  const deletionMatches = !!list && list.changes.filter(c => c.type === 'deletion' && c.value === op.findText);
  const insertionMatches = !!list && list.changes.filter(c => c.type === 'insertion' && c.value === op.replaceText);
  const delOk = !!deletionMatches && (targetEngineId ? deletionMatches.some(c => c.object && c.object.engineInternalId === targetEngineId) : deletionMatches.length > 0);
  const insOk = !!insertionMatches && (targetEngineId ? insertionMatches.some(c => c.object && c.object.engineInternalId === targetEngineId) : insertionMatches.length > 0);
  return [{ name: `${op.id}: the tracked text is replaced (a pending deletion carrying findText AND a pending insertion carrying replaceText are both present among the tracked changes)`, ok: delOk && insOk }];
}

// replace_text_tracked produces no NAMED reference a later step's selector={ref} could target --
// a ref-chaining v2, matching the SAME null track-delete.cjs/track-insert.cjs already return, not
// guessed at here
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, INTENTS,
};
