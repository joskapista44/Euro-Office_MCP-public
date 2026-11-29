'use strict';

const { resolveStableTarget } = require('../resolver.cjs');
const { trackedChangesListOf } = require('../inventory.cjs');

/**
 * DOCX `track-insert` family (GH #474, Track Changes 7/10, parent #467): insert_text_tracked
 * { selector: { text }, insertText }. Appends `insertText` to the END of the ONE existing
 * paragraph whose CURRENT, full text equals `selector.text`, as a TRACKED insertion -- the
 * w:ins author is the AUTHENTICATED Nextcloud session user, never a caller-supplied value (see
 * lower()'s own comment). V1 SCOPE, NAMED: appends to the paragraph's end only -- a mid-text
 * insertion position is a later card, not guessed at here.
 *
 * ENGINE PATH (GH #474 v11 review fix, the measured A/B decision -- SUPERSEDES the v1-v10 decision below, kept as history): the PUBLIC Builder method
 * `ApiDocument.SetTrackRevisions(bool)` -- the DOCUMENT-GLOBAL bracket, no author argument at
 * all. The PRIOR path, `ApiDocument.SetAssistantTrackRevisions(bool, author)`, took the author as
 * a literal STRING and stamped the stored run's `oouserid` with a value SYNTHESIZED from that
 * string (e.g. 'uid-Zero') -- which the editor's OWN UI colour-assignment code
 * (`window.AscCommon.getUserColorById`) cannot resolve to a real collaborator, and intermittently
 * THREW inside the product's own post-dispatch fresh read (prod LIVE, v8/v9: 2/3, then 3/5, FAIL
 * rate; `VERIFY_CANNOT_PROVE_TERMINAL_STATE` with no family evidence, the gap the v9 patch's
 * `observation-unavailable` sub-reason first made visible). The v10 A/B measurement
 * (test/live/docx-gh474-track-toggle-ab-probe.live.cjs, prod /7, N=5 each path)
 * settled it: PATH A (the prior method) threw on the fresh read 2/5 times, `oouserid` was always
 * the synthetic 'uid-Zero' on the 3 that landed; PATH B (`SetTrackRevisions`, no author) never
 * threw (0/5), the stored `w:ins`'s `oouserid` was the SIGNED SESSION's REAL Nextcloud uid every
 * time, and the document's prior track-changes setting (`IsTrackRevisions()`) was restored to its
 * captured value every round. `SetTrackRevisions` DOES touch the document's GLOBAL toggle --
 * unlike the old path, there IS something to restore, and commandBody below restores it, naming
 * the outcome if the restore itself fails or does not land (GH #474 v11, point 2).
 *
 * AUTHOR: the write call itself takes NO author argument any more -- the engine resolves the
 * run's author from its OWN already-authenticated editor identity. `meta.sessionAuthor: true` on
 * `lower()`'s returned command STAYS, for a different reason than before: it is the driver's
 * (docx-driver.cjs's `sessionAuthorPreludeOf`, resolved from the NEXTCLOUD-SIGNED
 * `editorConfig.user`) pre-dispatch gate -- no reliable session identity, no dispatch at all, the
 * SAME fail-safe GH #376's edit_comment/delete_comment already rely on -- and it is what the
 * VERIFICATION side (this file's `verifyPrimitive`, and the main harness's own
 * `insertion_authored_by_session_identity`/`oouserid === SESSION_USER.id` checks, GH #474 v11
 * point 4) compares the stored run against: the EXPECTED identity, never a value this family
 * sends to the engine. The step schema below still carries no author/user field at all, and the
 * PRE-EXISTING `IDENTITY_KEYS`/`REQUESTER_FIELDS` denylist (broker-config-source.cjs,
 * read-tools.cjs, write-tools.cjs) still refuses any such field name before this family is ever
 * reached.
 */

const INTENTS = Object.freeze(['insert_text_tracked']);

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'selector', 'insertText'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel) || Object.keys(sel).join(',') !== 'text' || typeof sel.text !== 'string' || !sel.text.trim()) {
    return { ok: false, detail: `step ${index}: insert_text_tracked requires a selector: { text } -- the target paragraph's CURRENT, full text` };
  }
  if (typeof step.insertText !== 'string' || !step.insertText) {
    return { ok: false, detail: `step ${index}: insert_text_tracked requires insertText (a non-empty string, appended to the target paragraph's end as a tracked change)` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: 'insert_text_tracked', selector: { text: sel.text }, insertText: step.insertText,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- classify / resolve ----------------------------------------------------------------------

/** 0/2+ matches on the CURRENT, full paragraph text -> FAIL_CLOSED, named, never guessed -- the
 * SAME `resolveStableTarget()` every selector={text} family already uses (resolver.cjs), never a
 * second, independently-derived text-match (this fleet's own "two measurements, one truth" risk).
 * NO #418 track-changes gate call here: this intent is EXEMPT
 * (adapter.cjs TRACK_CHANGES_GATE_EXEMPT_INTENTS), by the SAME reasoning accept_all_changes/
 * reject_all_changes already carry, pointed the other way -- it is, by definition, meant to ADD a
 * pending change, not disturb a document's existing ones. */
function classify(primary, op) {
  const r = resolveStableTarget(primary, op.selector);
  if (!r.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `insert-text-tracked-target-${String(r.ambiguity).toLowerCase()}` } };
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
  return target && typeof target.text === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'insert-text-tracked-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

/** `meta.sessionAuthor: true` -- the driver (docx-driver.cjs's `dispatch()`) resolves the author
 * from the signed editor config and prepends `const __sessionAuthor = Object.freeze({id,name})`
 * BEFORE this body runs (GH #474 review fix: the prelude is now built before
 * EVERY meta-branch, including `publicReceipt`). `meta.publicReceipt: true` -- the SAME
 * receipt-shape accept_all_changes/reject_all_changes use (track-changes-accept-all.cjs): the
 * body returns { ok: true } only when its own in-script re-resolution AND the engine calls all
 * succeeded; anything else is a failed write the core re-reads, never retried from here. */
function lower(op) {
  const meta = Object.freeze({ family: 'track-insert', action: 'insert', sessionAuthor: true, publicReceipt: true, targetText: op.selector.text, insertText: op.insertText });
  return { kind: 'callCommand', body: commandBody(op.selector.text, op.insertText), meta };
}

/** Re-resolves the target paragraph INSIDE the script, immediately before the call (the SAME
 * classify-to-dispatch race-window discipline every other family in this adapter uses). Once
 * this script is reached, `dispatch()` has ALREADY bumped the session's mutation generation
 * (core/session/handle.cjs) -- a paragraph whose text does not match here is therefore NOT a
 * clean, mutation-NONE refusal (the comment this replaces said so, wrongly): it lands on
 * `classifyDispatchAttempt`'s (core/execution/uncertainty.cjs) UNCERTAIN/DISPATCHED_OUTCOME_UNKNOWN
 * branch, by the SAME deliberate, owner-decided design that already treats every other in-script
 * refusal that way. A clean, CERTAIN_NONE/FAILED refusal can only come from `classify()`/
 * `resolve()` (Node-side, BEFORE `dispatch()` is ever called) finding no match -- this re-check
 * exists only to close the window between THAT read and the live call, not to replace it.
 *
 * GH #474 v5 review fix (the v2 review's own prod LIVE finding on the v4 patch): the match used
 * to be a RAW `===` against the literal, un-normalized selector text. `classify()`/`resolve()`
 * (via resolver.cjs's `resolveStableTarget`) already compare the NORMALIZED (`norm()`:
 * whitespace-collapsed, trimmed) text against the NORMALIZED selector -- so they can accept a
 * paragraph whose LIVE `GetText(opts)` carries whitespace this raw check does not forgive (the
 * SAME class of representation gap `docs/GH307-...md` names for an empty paragraph: live view,
 * read_text and the saved XML can each render the SAME paragraph slightly differently). That gap
 * reaches `dispatch()` is not itself provable without the next LIVE run's diagnostic dump this
 * round also adds (see the main harness) -- but `norm()` on BOTH sides here is the SAME,
 * already-proven pattern `table-column.cjs`'s own commandBody uses for exactly this reason, so it
 * is applied regardless of whether it alone explains the v4 LIVE miss.
 *
 * GH #474 v11 review fix (the measured A/B decision): the bracket is now
 * `IsTrackRevisions()` (captured BEFORE touching anything) -> `SetTrackRevisions(true)` ->
 * `AddText` -> `SetTrackRevisions(<the captured value>)`, with NO author argument anywhere --
 * see this file's own header comment for why (the v10 A/B measurement, prod /7). The restore
 * ALWAYS runs after AddText, whether AddText succeeded, returned a refusal, or threw -- never
 * skipped, and never silently swallowed if IT fails: a restore that throws, or that leaves
 * `IsTrackRevisions()` different from the captured value, is `track-restore-failed`, a NAMED
 * refusal (never `{ ok: true }`), because leaving the document's own GLOBAL track-changes setting
 * altered is a real change to the user's document, not merely a failed verification.
 *

 * GH #474 v2: `window.__eoCommandPhase` is set
 * before each of the three engine calls -- a plain, local JS global (no SDK-internal access),
 * read back by docx-driver.cjs's `runInEditor` ONLY if its own new async-page-error listener
 * fires, so a crash that this script's own try/catch did not catch can still be correlated to
 * which of the three calls was last entered -- MEASURED on the LIVE run, not assumed here.
 *
 * GH #474 v6 review fix (prod LIVE, the v5 patch): TWO findings from that run.
 * (1) `ApiParagraph.AddText()` -- unlike `ApiRange.AddText()`, which this adapter's OTHER
 *     families correctly check against `true` (text.cjs's rewrite path) -- does not return a
 *     boolean on this engine: the LIVE receipt showed `addtext-refused` after a write that, per
 *     the review's own reading of the Builder docs, had actually landed. No OTHER family in this
 *     adapter gates on a paragraph/run-level AddText's return value at all (shape-insert.cjs,
 *     paragraphs-insert.cjs, header-footer.cjs, table.cjs, table-insert.cjs, section-break-
 *     remove.cjs -- all call it and rely on the fresh-read L1 verification instead); this field's
 *     success check is now MEASURED, not assumed: `added === true` (if some engine build really
 *     does return a boolean) OR an `ApiRun`-classed object (`GetClassType() === 'run'`) are both
 *     accepted, and the refusal path carries `addedType`/`addedClass` (never the raw object --
 *     this codebase's own vm tests elsewhere refuse a leaked API object in a result) so a future
 *     LIVE run can confirm the exact shape without re-guessing.
 * (2) The family's own named refusal (`addtext-refused`, `track-on-threw`, ...) never reached the
 *     receipt -- only the generic DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH did. Root cause, traced
 *     to write-tools.cjs's `failureOf()`: it promotes a family's own stage into the receipt's
 *     `dispatchStage` only from a top-level `stage` field on the dispatch result, which this
 *     family's refusals never set. Fixed at BOTH ends, the SAME way GH #433's xlsx equivalent
 *     was: docx-driver.cjs's `receiptDispatchResult()` now promotes a script result's own `stage`
 *     to its own top level (driver-side, benefits every `publicReceipt` family); every refusal
 *     below now names one. */
function commandBody(targetText, insertText) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
  const norm = s => String(s || '').replace(/\\s+/g, ' ').trim();
  const target = norm(${JSON.stringify(targetText)});
  const toInsert = ${JSON.stringify(insertText)};
  const opts = { Numbering: false, NewLineSeparator: '\\n' };
  const n = doc.GetElementsCount();
  let match = null; let count = 0;
  for (let i = 0; i < n; i += 1) {
    const e = doc.GetElement(i);
    if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && norm(e.GetText(opts)) === target) { match = e; count += 1; }
  }
  if (count === 0) return { ok: false, reason: 'insert-text-tracked-target-not_found', stage: 'TARGET' };
  if (count > 1) return { ok: false, reason: 'insert-text-tracked-target-ambiguous', stage: 'TARGET' };
  let wasTrackOn;
  try { wasTrackOn = doc.IsTrackRevisions(); } catch (err) { return { ok: false, reason: 'track-read-threw', stage: 'TRACK_READ', error: String(err).slice(0, 200) }; }
  window.__eoCommandPhase = 'track-on';
  try { doc.SetTrackRevisions(true); } catch (err) { return { ok: false, reason: 'track-on-threw', stage: 'TRACK_ON', error: String(err).slice(0, 200), wasTrackOn }; }
  window.__eoCommandPhase = 'addtext';
  let addResult;
  try {
    const added = match.AddText(toInsert);
    const addedType = typeof added;
    let addedClass = null;
    if (added && addedType === 'object') {
      try { addedClass = typeof added.GetClassType === 'function' ? added.GetClassType() : 'UNOBSERVABLE:no-GetClassType'; }
      catch (err) { addedClass = 'UNOBSERVABLE:' + String(err).slice(0, 80); }
    }
    const addedIsRun = addedClass === 'run';
    addResult = (added === true || addedIsRun) ? { ok: true } : { ok: false, reason: 'addtext-refused', stage: 'ADDTEXT', addedType, addedClass };
  } catch (err) {
    addResult = { ok: false, reason: 'addtext-threw', stage: 'ADDTEXT', error: String(err).slice(0, 200) };
  }
  // The restore ALWAYS runs here, whatever addResult says -- see this function's own doc comment.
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
    return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore, error: restoreError, addOutcome: addResult };
  }
  window.__eoCommandPhase = 'done';
  return addResult.ok ? { ok: true } : addResult;
} catch (err) { return { ok: false, reason: 'threw', stage: 'UNEXPECTED', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** GH #474 v7 review fix (prod LIVE, the v6 patch): the v1-v6 verify used
 * `resolveStableTarget(after.primary, { text: op.selector.text + op.insertText })` -- a PLAIN
 * concatenated-text match. The v6 LIVE run's dispatch succeeded (the v6 ApiRun fix landed) but
 * this plain-text check still came back not_found. Read against this family's OWN siblings
 * (track-changes-accept-all.cjs's `pendingCountOf`, track-changes-accept.cjs's `changeTarget` --
 * both verify through `trackedChangesListOf`/inventory.cjs's GH #469 pending-change list, never
 * through a plain concatenated-text match): `inventory.cjs`'s own `locateChangeBlock` locates an
 * insertion by finding the UNIQUE run whose OWN text equals the inserted value, among a
 * paragraph's `runs` -- a PENDING tracked insertion is tracked as its OWN run, not folded into
 * the paragraph's single flat text the way an ACCEPTED edit would be. A plain-text match was
 * therefore structurally the wrong read for a STILL-PENDING insertion, by the SAME reasoning this
 * adapter's track-changes siblings already acted on -- not a new conclusion, the established one
 * applied here for the first time. */
function trackedListOf(primary) {
  return trackedChangesListOf((primary && primary.document) || null, (primary && primary.blocks) || []);
}

/** L1/L3 (PRIMITIVE_INTEGRAL): a NEW pending 'insertion' change exists whose own value is
 * `op.insertText`, not already present before this operation ran (the SAME before/after
 * comparison discipline `track-changes-accept.cjs`'s `otherChangesUnchanged` uses, applied to
 * presence instead of absence). For this intent the primitive's own success check IS the
 * preservation invariant: the engine's tracked-insertion call is LIVE-proven scope-correct (GH
 * #393's own witness/outside/plain measurements) -- not independently re-derived per call here,
 * the SAME placement accept_all_changes/reject_all_changes already use for the SAME reason.
 *
 * GH #474 v8 review fix (prod LIVE, the v7 patch, point 2): a bare value+novelty match would also
 * pass an insertText that landed in the WRONG paragraph -- the review's own named gap. inventory.
 * cjs's `trackedChangesListOf` DOES carry paragraph context for a RESOLVED entry
 * (`object.engineInternalId`, from `locateChangeBlock`'s own block lookup), so this now binds the
 * match to the target paragraph WHEN that context is available: `resolveStableTarget(after.
 * primary, { text: op.selector.text })` resolves the target block by its UNCHANGED plain text
 * (the pending insertion lives in its own run, never folded into the paragraph's flat text -- see
 * this file's own header comment above, and classify()/resolve() already rely on the SAME fact
 * before dispatch), and its `engineInternalId` is compared against the matched change's own
 * located block. If the target cannot be resolved this way, or its `engineInternalId` is
 * UNOBSERVABLE/absent, the match stays value+novelty-only (the v7 shape) -- evidence names
 * `paragraphBound` either way, so a run that falls back is visible, not silent. */
function verifyPrimitive(op, before, after) {
  const beforeList = trackedListOf(before && before.primary);
  if (!beforeList) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable', expected: op.insertText } };
  const afterList = trackedListOf(after && after.primary);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable', expected: op.insertText } };
  const beforeIds = new Set(beforeList.changes.filter(c => c.identifier).map(c => c.identifier));
  const valueMatches = afterList.changes.filter(c => c.type === 'insertion' && c.value === op.insertText && (!c.identifier || !beforeIds.has(c.identifier)));

  const targetBlock = resolveStableTarget(after && after.primary, { text: op.selector.text });
  const targetEngineId = targetBlock.ok && targetBlock.target && typeof targetBlock.target.engineInternalId === 'string' && targetBlock.target.engineInternalId.indexOf('UNOBSERVABLE:') !== 0
    ? targetBlock.target.engineInternalId : null;
  const paragraphBound = targetEngineId !== null;
  const matches = paragraphBound ? valueMatches.filter(c => c.object && c.object.engineInternalId === targetEngineId) : valueMatches;

  if (matches.length !== 1) {
    return { ok: false, evidence: { reason: matches.length === 0 ? 'after-insertion-not-found' : 'after-insertion-ambiguous', expected: op.insertText, matchCount: matches.length, paragraphBound } };
  }
  return { ok: true, evidence: { expected: op.insertText, identifier: matches[0].identifier, paragraphBound } };
}

function verifyPreservation(op, before, after) {
  return verifyPrimitive(op, before, after);
}

/** L2: the final state's pending-change list carries the SAME insertion, paragraph-bound the
 * SAME way verifyPrimitive() above is (GH #474 v8) -- no `before` list here (L2 has none), so
 * this cannot filter by novelty, only by location when one resolves. */
function wholeTaskChecks(op, finalObservation) {
  const primary = finalObservation && finalObservation.primary;
  const list = trackedListOf(primary);
  const valueMatches = !!list && list.changes.filter(c => c.type === 'insertion' && c.value === op.insertText);
  const targetBlock = resolveStableTarget(primary, { text: op.selector.text });
  const targetEngineId = targetBlock.ok && targetBlock.target && typeof targetBlock.target.engineInternalId === 'string' && targetBlock.target.engineInternalId.indexOf('UNOBSERVABLE:') !== 0
    ? targetBlock.target.engineInternalId : null;
  const ok = !!valueMatches && (targetEngineId ? valueMatches.some(c => c.object && c.object.engineInternalId === targetEngineId) : valueMatches.length > 0);
  return [{ name: `${op.id}: the tracked text is inserted (a pending insertion carrying insertText is present among the tracked changes)`, ok }];
}

// insert_text_tracked produces no NAMED reference a later step's selector={ref} could target --
// a ref-chaining v2, matching the SAME null paragraphs-insert.cjs already returns, not guessed at here
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, INTENTS,
};
