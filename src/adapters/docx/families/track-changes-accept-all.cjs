'use strict';

const { trackedChangesListOf } = require('../inventory.cjs');

/**
 * DOCX `track-changes-accept-all` family (GH #472/#473, Track Changes 5/10 + 6/10):
 * accept_all_changes / reject_all_changes { expectedCount }. Accepts or rejects EVERY pending
 * tracked change in one call -- partial acceptance/rejection is explicitly forbidden by both
 * cards -- and takes NO identifier/selector at all, unlike this family's sibling
 * track-changes-accept.cjs (accept_change/reject_change, GH #470/#471).
 *
 * WHY A SEPARATE FILE, NOT A BRANCH IN track-changes-accept.cjs: accept_change/reject_change are
 * IDENTIFIER-based, go through the word /8 Bridge (docx.revision.single.write/v1, UNRELEASED),
 * and carry a runtime-proof gate at classify()'s own first branch. accept_all_changes/
 * reject_all_changes are COUNT-based, have no identifier at all, and -- per the review
 * correction below -- go through the PUBLIC Builder surface directly, no Bridge, no
 * runtime-proof gate. Mixing the two shapes into one file's classify()/resolve() would force
 * every branch of that shared code to ask "which kind of operation is this" before doing
 * anything; two files make the two dispatch mechanisms structurally impossible to conflate.
 *
 * WHY accept_all_changes AND reject_all_changes SHARE THIS ONE FILE, NOT TWO: the SAME design
 * decision this family's sibling already made for accept_change/reject_change -- the review
 * decision for accept_all_changes explicitly extended to say the reject direction joins the SAME
 * family by `action`, not a second file: one capability, one `action` field, never two
 * near-identical files for symmetric operations. `actionOf` below is the ONLY place that reads
 * which of the two intents a given operation is; every other function stays shape-agnostic.
 *
 * U1 -> U2 DECISION HISTORY (both steps already reviewed, not re-derived here):
 *   U1 FIRST PROPOSAL: a NEW Bridge capability (docx.revision.bulk.write/v1) wrapping
 *     AcceptAllRevisionChanges() -- reasoning: atomicity (one call, one DS session) and avoiding
 *     this family's sibling's own hard-won identifier-staleness-after-save problem class
 *     (irrelevant here since there is no identifier at all).
 *   REVIEW CORRECTION: a Bridge capability is UNNECESSARY. GH #394 U1's own LIVE finding
 *     (docs/evidence/gh394-accept-reject-20261110/live-pass-bulk-and-single-change.json,
 *     BOUNDARY_NOTE.bulk_path) already establishes `Api.GetDocument().AcceptAllRevisionChanges()`
 *     AND `RejectAllRevisionChanges()` as PUBLIC on ApiDocument -- reachable through the SAME
 *     public Builder/callCommand channel every plain-API family (formatting.cjs, image.cjs,
 *     shape-text-replace.cjs, ...) already uses, with NO internal-engine-path reach-through
 *     (unlike the per-change CDocument.AcceptRevisionChange/RejectRevisionChange this family's
 *     sibling needs Bridge wrapping for). ONE callCommand script execution IS the atomic unit
 *     required here; no new DS Bridge capability, no new DS production deployment, no owner-GO
 *     for Bridge code. If a LIVE measurement on prod /7 (U3) finds the public method unavailable
 *     or non-atomic there, THAT is a new decision -- not assumed here, and not guessed around.
 *
 * `expectedCount` is the caller's OWN precondition proof, the SAME discipline
 * shape-text-replace.cjs's `expectedCount` already uses (xlsx, findCount !== op.expectedCount ->
 * FAIL_CLOSED, named, before any dispatch): the caller reads the pending-change count via
 * read_tracked_changes (GH #469, trackedChangesListOf's own `changes` array length) and sends
 * that number back; a mismatch at classify()-time is FAIL_CLOSED, named, 0 dispatch -- never a
 * partial accept/reject of a subset the caller did not ask for.
 *
 * THE RACE WINDOW BETWEEN classify() AND THE ACTUAL CALL (review requirement): a fresh read at
 * classify()-time (or even at resolve()-time, immediately before dispatch) still leaves a window
 * between that read and the callCommand script's own engine call actually running inside the DS
 * session -- the SAME class of lesson the sibling family's v4 DEL-round fix already taught (a
 * stale snapshot is not the same as a fresh one). commandBody() below therefore re-counts the
 * pending changes INSIDE the SAME script, immediately before calling AcceptAllRevisionChanges()/
 * RejectAllRevisionChanges(), and refuses (mutation NONE, named) on any mismatch found there --
 * closing the window a classify()-time-only check would leave open.
 *
 * NO RUNTIME GATE (review requirement): since this path carries no Bridge dependency, there is
 * nothing DS-version-specific to gate on at the family level. If U3's LIVE measurement finds the
 * public method unavailable or behaves differently on some runtime, a SCOPED gate would be added
 * THEN, with a named reason citing the measured runtime set -- not pre-emptively here.
 */

/** GH #473: reject_all_changes is the SAME family as accept_all_changes -- identical
 * expectedCount shape, identical classify/resolve/verify (both intents remove every pending
 * change from the list, by definition of success), differing ONLY in the engine method
 * commandBody() calls and the human-readable wording of the wholeTaskChecks() message.
 * capabilities.cjs registers BOTH intents to this SAME module (family key
 * 'track-changes-accept-all', unchanged). */
const actionOf = op => (op.intent === 'reject_all_changes' ? 'reject' : 'accept');
const INTENTS = Object.freeze(['accept_all_changes', 'reject_all_changes']);
/** GH #470/#471's own unanchored-replace convention (actionScopedReason there): a reason/
 * ambiguity string built for 'accept' is rewritten for 'reject' wherever the action-naming
 * segment 'accept' appears, exactly once, never elsewhere in the string. CASE-PRESERVING
 * (own RED-caught lesson, this card): the strings here come in TWO casings -- lowercase
 * ('docx-revision-accept-all-...', 'accept-all-changes-...') AND upper-snake-case
 * ('ACCEPT_ALL_CHANGES_...', resolve()'s own ambiguity constant) -- a case-sensitive `/accept/`
 * silently misses the upper-case form entirely, leaving an accept-scoped constant on a reject
 * operation. The replacement case is derived from the MATCH, not from `action`'s own casing. */
const scoped = (action, s) => (action === 'reject' ? s.replace(/accept/i, m => (m === m.toUpperCase() ? 'REJECT' : 'reject')) : s);

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'expectedCount'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  if (!Number.isInteger(step.expectedCount) || step.expectedCount < 0) {
    return { ok: false, detail: `step ${index}: ${step.intent} requires expectedCount: a non-negative integer -- the caller's own proof (from a prior read_tracked_changes) of how many pending changes it expects right now` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, expectedCount: step.expectedCount,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- observation ----------------------------------------------------------------------------

/** The fresh #469 list's own length -- every pending change, resolved or not (accept_all targets
 * all of them, unlike the sibling family's identifier-scoped single accept/reject). null when the
 * document's own track-changes state could not be read at all (never guessed as zero). */
function pendingCountOf(primary) {
  const list = trackedChangesListOf(primary && primary.document, (primary && primary.blocks) || []);
  if (!list) return { ok: false };
  return { ok: true, count: list.changes.length };
}

// ---- classify / resolve ----------------------------------------------------------------------

/** 0 pending -> SATISFIED (the card's own "0 fuggo valtozas -> SATISFIED/noOp" branch, checked
 * FIRST: a retry after a prior successful accept_all/reject_all lands here regardless of what
 * expectedCount the ORIGINAL call carried, the same retry/idempotence shape the sibling family's
 * clean-document early exit and shape-text-replace's own find-absent SATISFIED branch both
 * already use). Otherwise count !== expectedCount -> FAIL_CLOSED, named, before any dispatch. */
function classify(primary, op) {
  const action = actionOf(op);
  const p = pendingCountOf(primary);
  if (!p.ok) return { state: 'FAIL_CLOSED', evidence: { reason: 'tracked-changes-unreadable' } };
  if (p.count === 0) return { state: 'SATISFIED', evidence: { proof: 'fresh-live-track-changes-list-empty', count: 0, expectedCount: op.expectedCount } };
  if (p.count !== op.expectedCount) return { state: 'FAIL_CLOSED', evidence: { reason: scoped(action, 'docx-revision-accept-all-expected-count-mismatch'), count: p.count, expectedCount: op.expectedCount } };
  return { state: 'APPLY', evidence: { count: p.count } };
}

/** Re-reads fresh (never trusts classify()'s own evidence, the same discipline the sibling family's
 * resolve() applies by independently re-calling changeTarget()) -- a mismatch here is a SEPARATE,
 * later-in-time gate than classify()'s, closing part of the classify-to-dispatch window. */
function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const action = actionOf(op);
  const p = pendingCountOf(primary);
  if (!p.ok) return { ok: false, target: null, selector, ambiguity: 'TRACKED_CHANGES_UNREADABLE' };
  if (p.count !== op.expectedCount) return { ok: false, target: null, selector, ambiguity: scoped(action, 'ACCEPT_ALL_CHANGES_EXPECTED_COUNT_MISMATCH'), count: p.count };
  return { ok: true, target: { kind: `tracked_changes_${action}_all`, count: p.count }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const action = actionOf(op);
  return target && target.kind === `tracked_changes_${action}_all` && target.count === op.expectedCount
    ? { ok: true } : { ok: false, dispatched: false, detail: scoped(action, 'accept-all-changes-target-unresolved') };
}

// ---- lower --------------------------------------------------------------------------------------

/** One callCommand, public API only (no Bridge prelude, no runtime gate -- see this file's own
 * header comment). `meta.publicReceipt: true` is the driver's own GH #296 convention
 * (docx-driver.cjs's receiptDispatchResult): the command body below returns { ok: true } only
 * when its own in-script re-count passed AND the engine call returned true; anything else is a
 * failed write the core re-reads, never retried from here. */
function lower(op) {
  const action = actionOf(op);
  const meta = Object.freeze({ family: 'track-changes-accept-all', action, expectedCount: op.expectedCount, publicReceipt: true });
  return { kind: 'callCommand', body: commandBody(op.expectedCount, action), meta };
}

/** Re-counts INSIDE this script, immediately before the call (the review's own race-window
 * requirement) -- via GetReviewReport(), the SAME per-author sanitized list the sibling family's
 * probe precedent (GH #394's bulkRoundBody) and inventory.cjs's own trackedChangesListOf both
 * read from. A mismatch found here refuses named, mutation NONE -- the engine method is never
 * called. `action` selects WHICH public Builder method the script calls
 * (AcceptAllRevisionChanges for 'accept', RejectAllRevisionChanges for 'reject' -- GH #473); both
 * are LIVE-proven idempotent and scope-correct the SAME way (GH #394 evidence: called twice in
 * one script, both true; outside/plain content untouched) -- not re-proven here, just relied on
 * for why a 0-after-recount branch is unreachable in the one path that matters (classify()
 * already turned a 0-pending read into SATISFIED before dispatch) and harmless even if it were
 * somehow reached. */
function commandBody(expectedCount, action = 'accept') {
  const method = action === 'reject' ? 'RejectAllRevisionChanges' : 'AcceptAllRevisionChanges';
  const threwReason = scoped(action, 'accept-all-threw');
  const refusedReason = scoped(action, 'accept-all-refused');
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable' };
  let report;
  try { report = doc.GetReviewReport(); } catch (err) { return { ok: false, reason: 'review-report-threw', error: String(err).slice(0, 200) }; }
  if (!report || typeof report !== 'object') return { ok: false, reason: 'review-report-unreadable' };
  let count = 0;
  for (const author in report) { const a = report[author]; if (Array.isArray(a)) count += a.length; }
  const expected = ${JSON.stringify(expectedCount)};
  if (count !== expected) return { ok: false, reason: 'expected-count-mismatch', count, expectedCount: expected };
  let applied;
  try { applied = doc.${method}(); } catch (err) { return { ok: false, reason: ${JSON.stringify(threwReason)}, error: String(err).slice(0, 200) }; }
  if (applied !== true) return { ok: false, reason: ${JSON.stringify(refusedReason)}, applied };
  return { ok: true };
} catch (err) { return { ok: false, reason: 'threw', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** GH #479 U6 (a LIVE finding): the in-session fresh read a plain re-observation
 * produces (pendingCountOf(after.primary), below, UNCHANGED for accept_all_changes) can see a
 * STALE, non-zero count immediately after a genuinely successful reject_all_changes dispatch --
 * commandBody()'s own in-script re-count-then-call already proved the count matched and the
 * engine's own RejectAllRevisionChanges() returned true (verifyPrimitive is only ever called once
 * the dispatch itself returned {ok:true}, executor.cjs's own `returnedOk` gate), which IS this
 * primitive's own success; a SEPARATE, freshly-opened session sees the correct 0 immediately
 * (measured LIVE: 0/1/2/5 s delayed reads, all 0). Owner-approved, four conditions reviewed and
 * applied: the DEFINITIVE post-state check for reject_all_changes is deferred to that
 * fresh session (docx-write-tools.cjs's runRejectAllFreshSessionVerify, run strictly AFTER this
 * write session has already closed -- MAX_ACTIVE_SESSIONS_PER_PROCESS=1 forbids a second,
 * concurrent session) and merged into the receipt there. `inSessionCount` is intentionally ABSENT
 * here (condition 3) -- never a 0 that would misrepresent a read known to lag, and never the
 * stale non-zero that would wrongly fail an operation whose dispatch already succeeded.
 */
const FRESH_SESSION_DEFERRED_EVIDENCE = Object.freeze({ verifiedBy: 'fresh-session-pending' });

/** L1: the fresh after-list is empty (accept_all_changes, UNCHANGED). For reject_all_changes,
 * see FRESH_SESSION_DEFERRED_EVIDENCE's own header comment above -- the in-session after-read is
 * never consulted. L3, PRIMITIVE_INTEGRAL (the SAME placement the sibling family's own
 * verifyPreservation uses: for this intent the primitive's own success check IS the preservation
 * invariant -- the engine call's own scope-correctness, "nothing outside the revisions themselves
 * moves", is GH #394-measured at the engine level, not independently re-derived per call here). */
function verifyPrimitive(op, before, after) {
  const b = pendingCountOf(before && before.primary);
  if (!b.ok) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable' } };
  if (actionOf(op) === 'reject') {
    return { ok: true, evidence: { beforeCount: b.count, expectedCount: op.expectedCount, ...FRESH_SESSION_DEFERRED_EVIDENCE } };
  }
  const a = pendingCountOf(after && after.primary);
  if (!a.ok) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable' } };
  if (a.count === 0) return { ok: true, evidence: { beforeCount: b.count, afterCount: a.count, expectedCount: op.expectedCount } };
  // GH #479 U11.1b-9 (a LIVE finding, update_table_of_contents, prod /7): the SAME in-session staleness U6 measured for reject_all_changes shows on accept_all_changes too -- a genuinely successful
  // AcceptAllRevisionChanges() dispatch (commandBody's own in-script re-count already matched and the engine returned true) was followed by an in-session after-read of 1 (of 13) pending change, while a
  // freshly-opened session reads 0. This branch used to FAIL, which ended the operation DISPATCHED_OUTCOME_UNKNOWN, and "an uncertain-only task is deliberately not saved" (lifecycle.cjs): the user's
  // acceptance never reached the stored file (U11.1b-8: the stored package kept all its pending revision elements, byte-identical before and after the accept). A NON-ZERO in-session count is therefore not
  // a verdict: the definitive check is deferred to a fresh session AFTER the save (docx-write-tools.cjs runRejectAllFreshSessionVerify, now also for accept), FAIL-CLOSED -- a fresh session that sees any
  // remaining change, or cannot be read at all, FAILS the receipt. A ZERO in-session count (every ordinary accept) is byte-identical to before. An UNREADABLE in-session read still fails here, named.
  return { ok: true, evidence: { beforeCount: b.count, inSessionAfterCount: a.count, expectedCount: op.expectedCount, ...FRESH_SESSION_DEFERRED_EVIDENCE } };
}

function verifyPreservation(op, before, after) {
  return verifyPrimitive(op, before, after);
}

/** L2: the final state has 0 pending changes (accept_all_changes, UNCHANGED). For
 * reject_all_changes the SAME in-session staleness verifyPrimitive's header comment names applies
 * here too (finalObservation is still a read of the SAME, just-closing session) -- an always-true,
 * named-deferred check (the SAME "informational, never itself a gate" shape adapter.cjs's own
 * toc-identifiability-after-task check already uses), so L2 cannot fail the whole task on a read
 * already known to lag. The verb in the message reflects which of the two intents this operation
 * actually was (GH #471's own wholeTaskChecks precedent). */
function wholeTaskChecks(op, finalObservation) {
  const action = actionOf(op);
  if (action === 'reject') {
    return [{ name: `${op.id}: all ${op.expectedCount} tracked change(s) are rejected (fresh-session verify pending, see verifyPrimitive)`, ok: true }];
  }
  const a = pendingCountOf(finalObservation && finalObservation.primary);
  // GH #479 U11.1b-9: a readable NON-ZERO in-session count is the same lagging read verifyPrimitive defers to the fresh session -- an always-true, named-deferred check, so L2 cannot fail the whole task on a
  // read already known to lag (the SAME shape as the reject branch above). An UNREADABLE final read stays a failure.
  if (a.ok && a.count > 0) return [{ name: `${op.id}: all ${op.expectedCount} tracked change(s) are accepted (in-session read still shows ${a.count}; fresh-session verify decides, see verifyPrimitive)`, ok: true }];
  return [{ name: `${op.id}: all ${op.expectedCount} tracked change(s) are accepted (0 pending)`, ok: a.ok && a.count === 0 }];
}

// accept_all_changes/reject_all_changes name no text a later step could refer to -- the target is
// a count, not text
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, pendingCountOf, actionOf, INTENTS,
};
