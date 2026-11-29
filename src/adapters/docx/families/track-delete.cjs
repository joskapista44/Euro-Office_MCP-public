'use strict';

const { resolveStableTarget } = require('../resolver.cjs');
const { trackedChangesListOf } = require('../inventory.cjs');

/**
 * DOCX `track-delete` family (GH #475, Track Changes 8/10, parent #467): delete_text_tracked
 * { selector: { text }, deleteText }. Deletes the ONE, UNAMBIGUOUS occurrence of `deleteText`
 * within the ONE existing paragraph whose CURRENT, full text equals `selector.text`
 * (resolveStableTarget, the SAME resolver every selector={text} family already uses), as a
 * TRACKED deletion -- the w:del author is the AUTHENTICATED Nextcloud session user, never a
 * caller-supplied value (see lower()'s own comment, the SAME mechanism track-insert.cjs's
 * insert_text_tracked already uses). V1 SCOPE, NAMED: `deleteText` must be a single, unambiguous
 * substring of the target's CURRENT live text -- a mid-text occurrence count of 0 or 2+ refuses
 * named, never guessed (the SAME discipline the paragraph-level target match already uses).
 *
 * ENGINE PATH (measured, GH #475 U1, prod /7, N=5): the document-global
 * `ApiDocument.SetTrackRevisions(bool)` bracket -- the SAME mechanism GH #474
 * v11 landed for insert_text_tracked (SetAssistantTrackRevisions's own synthetic-oouserid defect
 * and its confirmed `getUserColorById` crash are NOT repeated here; this family never calls that
 * method at all). `IsTrackRevisions()` is read before the bracket and restored after, inside
 * commandBody's own `finally`-equivalent sequence -- a restore that throws, or that leaves the
 * setting different from the captured value, is a NAMED refusal (`track-restore-failed`), never
 * silently swallowed.
 *
 * MEASURED (U1, same card, LIVE on prod /7, N=5/5): `ApiRange.Delete()` returns a plain boolean
 * `true` on this engine (unlike `ApiParagraph.AddText()`, which GH #474 v6 found does NOT -- see
 * commandBody's own comment for why both shapes are still accepted, not re-guessed); the saved
 * `<w:del>` carries `w:author` AND `oouserid` equal to the SIGNED session's real name and
 * Nextcloud uid (never synthetic); the document's prior track-changes state is restored exactly;
 * the pending-deleted span remains part of the paragraph's LIVE `GetText()` (it is NOT excised
 * from the live view -- only the ACCEPT step would remove it) -- this is why `selector.text` must
 * match the paragraph's CURRENT, full live text (pending deletions included), and why a SECOND
 * `delete_text_tracked` call targeting an ALREADY-pending-deleted span must refuse, not silently
 * re-delete or no-op (see `classify()`'s own comment).
 *
 * AUTHOR: `meta.sessionAuthor: true` on `lower()`'s returned command -- the driver's pre-dispatch
 * identity gate (no reliable session identity, no dispatch) and the VERIFICATION side's expected
 * identity, exactly as track-insert.cjs's own header comment documents; the write call itself
 * takes no author argument. The step schema carries no author/user field, and the PRE-EXISTING
 * `IDENTITY_KEYS`/`REQUESTER_FIELDS` denylist (broker-config-source.cjs, read-tools.cjs,
 * write-tools.cjs) already refuses any such field name before this family is ever reached.
 */

const INTENTS = Object.freeze(['delete_text_tracked']);

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'selector', 'deleteText'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel) || Object.keys(sel).join(',') !== 'text' || typeof sel.text !== 'string' || !sel.text.trim()) {
    return { ok: false, detail: `step ${index}: delete_text_tracked requires a selector: { text } -- the target paragraph's CURRENT, full text` };
  }
  if (typeof step.deleteText !== 'string' || !step.deleteText) {
    return { ok: false, detail: `step ${index}: delete_text_tracked requires deleteText (a non-empty string, the ONE unambiguous occurrence of which is deleted from the target paragraph's CURRENT text as a tracked change)` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: 'delete_text_tracked', selector: { text: sel.text }, deleteText: step.deleteText,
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
 * 'UNOBSERVABLE:...') -- the SAME paragraph-binding track-insert.cjs's verifyPrimitive already
 * uses (GH #474 v8), reused here so an already-pending deletion in a DIFFERENT paragraph that
 * happens to carry the same text can never block this one. */
function engineIdOf(target) {
  return target && typeof target.engineInternalId === 'string' && target.engineInternalId.indexOf('UNOBSERVABLE:') !== 0 ? target.engineInternalId : null;
}

/** Counts of `deleteText` inside `text` -- a plain, case-sensitive substring count (never
 * normalized: a pending deletion acts on the LIVE text's own characters, not a whitespace-
 * collapsed view of it). */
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
 * reasoning insert_text_tracked already carries (it ADDS a pending change, never disturbs an
 * existing one) -- a tracked DELETION is the same shape, pointed at a different change type.
 *
 * THREE more named refusals, specific to this family, NONE of them guessed:
 *   0/2+ occurrences of `deleteText` in the target's own CURRENT text (the SAME "never guess
 *     which one" discipline as the paragraph-level match)
 *   `deleteText` already a PENDING deletion bound to this SAME paragraph (measured, U1 LIVE
 *     finding: a pending-deleted span is NOT removed from the live text GetText() returns, so a
 *     naive indexOf would find text that is structurally no longer there to delete again) -- read
 *     from the #469 tracked-changes list (`trackedChangesListOf`), the SAME mechanism
 *     verifyPrimitive already uses post-dispatch, never a second, independently-derived check
 */
function classify(primary, op) {
  const r = resolveStableTarget(primary, op.selector);
  if (!r.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `delete-text-tracked-target-${String(r.ambiguity).toLowerCase()}` } };
  const count = occurrenceCount(r.target.text, op.deleteText);
  if (count === 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-text-tracked-word-not_found' } };
  if (count > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-text-tracked-word-ambiguous', occurrences: count } };
  const list = trackedListOf(primary);
  if (!list) return { state: 'FAIL_CLOSED', evidence: { reason: 'tracked-changes-unreadable' } };
  const targetId = engineIdOf(r.target);
  const alreadyDeleted = list.changes.some(c => c.type === 'deletion' && c.value === op.deleteText && (targetId ? !!c.object && c.object.engineInternalId === targetId : true));
  if (alreadyDeleted) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-text-tracked-target-already-deleted', paragraphBound: targetId !== null } };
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
  return target && typeof target.text === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'delete-text-tracked-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

/** `meta.sessionAuthor: true` -- the driver (docx-driver.cjs's `dispatch()`) resolves the author
 * from the signed editor config, the SAME pre-dispatch identity gate track-insert.cjs's own
 * `lower()` uses; the write call below never receives it as an argument (see this file's own
 * header comment -- the GH #474 v11 mechanism, no author parameter at all). */
function lower(op) {
  const meta = Object.freeze({ family: 'track-delete', action: 'delete', sessionAuthor: true, publicReceipt: true, targetText: op.selector.text, deleteText: op.deleteText });
  return { kind: 'callCommand', body: commandBody(op.selector.text, op.deleteText), meta };
}

/**
 * Re-resolves the target paragraph AND re-counts `deleteText`'s occurrences INSIDE the script,
 * immediately before the call -- the SAME classify-to-dispatch race-window discipline
 * track-insert.cjs's own commandBody uses. The three Node-side refusals (not_found, ambiguous,
 * already-deleted) are NOT re-derived from the #469 list here (a script-side read of
 * `GetReviewReport()` would be a second, independently-derived check of the SAME fact classify()
 * already proved -- this fleet's own "two measurements, one truth" risk) -- only the paragraph
 * match and the occurrence count are re-checked, the SAME scope `insert-text-tracked`'s own
 * re-check already has. A mismatch here (generation already bumped by `dispatch()`) lands on
 * `classifyDispatchAttempt`'s UNCERTAIN/DISPATCHED_OUTCOME_UNKNOWN branch, by the SAME
 * deliberate, owner-decided design track-insert.cjs's own commandBody comment documents.
 *
 * `ApiRange.Delete()`'s own return value is MEASURED, not assumed (U1, prod /7, N=5/5: a plain
 * boolean `true` every round) -- but accepted EITHER as `true` or as an `ApiRun`-classed object,
 * the SAME tolerance GH #474 v6 added for `AddText()` after finding it does NOT reliably return
 * a boolean on this engine. Never re-guessed here: if a future LIVE run finds a THIRD shape, the
 * refusal below names `deletedType`/`deletedClass`, never a leaked raw object.
 *
 * The `SetTrackRevisions(true)` -> delete -> restore bracket, and the restore's own
 * never-swallowed-failure discipline, are IDENTICAL to track-insert.cjs's own commandBody (GH
 * #474 v11) -- see that file's comment for the full reasoning; not repeated here.
 */
function commandBody(targetText, deleteText) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
  const norm = s => String(s || '').replace(/\\s+/g, ' ').trim();
  const target = norm(${JSON.stringify(targetText)});
  const word = ${JSON.stringify(deleteText)};
  const opts = { Numbering: false, NewLineSeparator: '\\n' };
  const n = doc.GetElementsCount();
  let match = null; let count = 0;
  for (let i = 0; i < n; i += 1) {
    const e = doc.GetElement(i);
    if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && norm(e.GetText(opts)) === target) { match = e; count += 1; }
  }
  if (count === 0) return { ok: false, reason: 'delete-text-tracked-target-not_found', stage: 'TARGET' };
  if (count > 1) return { ok: false, reason: 'delete-text-tracked-target-ambiguous', stage: 'TARGET' };
  let liveText;
  try { liveText = match.GetText(opts); } catch (err) { return { ok: false, reason: 'target-text-read-threw', stage: 'TARGET', error: String(err).slice(0, 200) }; }
  let at = -1; let occurrences = 0;
  for (let from = 0;;) {
    const found = liveText.indexOf(word, from);
    if (found < 0) break;
    occurrences += 1;
    if (at < 0) at = found;
    from = found + word.length;
  }
  if (occurrences === 0) return { ok: false, reason: 'delete-text-tracked-word-not_found', stage: 'WORD' };
  if (occurrences > 1) return { ok: false, reason: 'delete-text-tracked-word-ambiguous', stage: 'WORD', occurrences };
  // DEFENSIVE WIDENING, not a confirmed prod defect (re-measured, see the regression-record
  // probe's own header comment): a word sitting in its OWN run (a run boundary, e.g. from a
  // PRIOR formatting edit) is the SAME engine property GH #359 already found and fixed for
  // text.cjs's rewrite path (paragraph-lookup.cjs's own plainRunPadBudget/rangeAt: "a run
  // boundary the unit spans ALSO claims one GetRange position that GetText does not count").
  // Widened the SAME way here, bounded by the paragraph's own run count -- this only ever WIDENS
  // the search, and the ONLY range ever accepted is one whose own GetText() is EXACTLY the
  // target word, never trusted by offset alone.
  const elementsOf = p => { const els = []; if (typeof p.GetElementsCount === 'function') { const m = p.GetElementsCount(); for (let j = 0; j < m; j += 1) els.push(p.GetElement(j)); } return els; };
  let runCount = 0;
  try { runCount = elementsOf(match).filter(e => e && typeof e.GetClassType === 'function' && e.GetClassType() === 'run').length; } catch (_) {}
  const maxPad = runCount > 1 ? runCount - 1 : 0;
  let range = null;
  for (let pad = 0; pad <= maxPad; pad += 1) {
    try {
      const r = match.GetRange(at, at + word.length + pad);
      if (r && String(r.GetText(opts) || '') === word) { range = r; break; }
    } catch (_) {}
  }
  if (!range) return { ok: false, reason: 'delete-text-tracked-range-mismatch', stage: 'RANGE', runCount };
  let wasTrackOn;
  try { wasTrackOn = doc.IsTrackRevisions(); } catch (err) { return { ok: false, reason: 'track-read-threw', stage: 'TRACK_READ', error: String(err).slice(0, 200) }; }
  window.__eoCommandPhase = 'track-on';
  try { doc.SetTrackRevisions(true); } catch (err) { return { ok: false, reason: 'track-on-threw', stage: 'TRACK_ON', error: String(err).slice(0, 200), wasTrackOn }; }
  let delResult;
  try {
    window.__eoCommandPhase = 'delete';
    const deleted = range.Delete();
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
    return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore, error: restoreError, deleteOutcome: delResult };
  }
  window.__eoCommandPhase = 'done';
  return delResult.ok ? { ok: true } : delResult;
} catch (err) { return { ok: false, reason: 'threw', stage: 'UNEXPECTED', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/**
 * L1/L3 (PRIMITIVE_INTEGRAL): a NEW pending 'deletion' change exists whose own value is
 * `op.deleteText`, not already present before this operation ran (the SAME before/after
 * comparison discipline track-insert.cjs's own verifyPrimitive uses, applied to the deletion
 * change type instead of insertion). Paragraph-bound the SAME way (GH #474 v8's own
 * `engineInternalId` binding) -- a bare value+novelty match would also pass a deletion that
 * landed in the WRONG paragraph.
 */
function verifyPrimitive(op, before, after) {
  const beforeList = trackedListOf(before && before.primary);
  if (!beforeList) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable', expected: op.deleteText } };
  const afterList = trackedListOf(after && after.primary);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable', expected: op.deleteText } };
  const beforeIds = new Set(beforeList.changes.filter(c => c.identifier).map(c => c.identifier));
  const valueMatches = afterList.changes.filter(c => c.type === 'deletion' && c.value === op.deleteText && (!c.identifier || !beforeIds.has(c.identifier)));

  const targetBlock = resolveStableTarget(after && after.primary, { text: op.selector.text });
  const targetEngineId = engineIdOf(targetBlock.ok ? targetBlock.target : null);
  const paragraphBound = targetEngineId !== null;
  const matches = paragraphBound ? valueMatches.filter(c => c.object && c.object.engineInternalId === targetEngineId) : valueMatches;

  if (matches.length !== 1) {
    return { ok: false, evidence: { reason: matches.length === 0 ? 'after-deletion-not-found' : 'after-deletion-ambiguous', expected: op.deleteText, matchCount: matches.length, paragraphBound } };
  }
  return { ok: true, evidence: { expected: op.deleteText, identifier: matches[0].identifier, paragraphBound } };
}

function verifyPreservation(op, before, after) {
  return verifyPrimitive(op, before, after);
}

/** L2: the final state's pending-change list carries the SAME deletion, paragraph-bound the SAME
 * way verifyPrimitive() above is -- no `before` list here (L2 has none), so this cannot filter by
 * novelty, only by location when one resolves. */
function wholeTaskChecks(op, finalObservation) {
  const primary = finalObservation && finalObservation.primary;
  const list = trackedListOf(primary);
  const valueMatches = !!list && list.changes.filter(c => c.type === 'deletion' && c.value === op.deleteText);
  const targetBlock = resolveStableTarget(primary, { text: op.selector.text });
  const targetEngineId = engineIdOf(targetBlock.ok ? targetBlock.target : null);
  const ok = !!valueMatches && (targetEngineId ? valueMatches.some(c => c.object && c.object.engineInternalId === targetEngineId) : valueMatches.length > 0);
  return [{ name: `${op.id}: the tracked text is deleted (a pending deletion carrying deleteText is present among the tracked changes)`, ok }];
}

// delete_text_tracked produces no NAMED reference a later step's selector={ref} could target --
// a ref-chaining v2, matching the SAME null insert_text_tracked already returns, not guessed at here
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, INTENTS,
};
