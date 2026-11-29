'use strict';

const { trackedChangesListOf } = require('../inventory.cjs');

/**
 * DOCX `track-changes-accept` family (GH #470, Track Changes 3/10): accept_change
 * { selector: { identifier } }, where `identifier` is a value previously returned by GH #469's
 * read_tracked_changes. Accepts EXACTLY the one pending change that identifier names, and no
 * other -- fails closed if it does not resolve to exactly one.
 *
 * This file imports `trackedChangesListOf` from `../inventory.cjs` -- the SAME function GH #469's
 * read_tracked_changes projection uses (read-tools.cjs now imports it back from there too; see
 * inventory.cjs's own comment on why it moved). The reason is not convenience: that function
 * builds "a minimal, identifier-keyed list" that its own header comment already named
 * accept_change as a future consumer of -- recomputing the SAME resolution independently here
 * would risk silently disagreeing with #469 about which identifier names which change (a classic
 * two-measurements-one-truth defect); importing the single source of truth instead makes that
 * divergence structurally impossible. Importing from read-tools.cjs directly was the first
 * attempt and was wrong: the DOCX adapter boundary gate (test/static/docx-adapter-boundary.
 * test.cjs) forbids any file under src/adapters/docx from requiring anything outside that tree --
 * moving the function into inventory.cjs (inside the boundary) was the fix, not a workaround.
 *
 * GH #394 U1's own LIVE finding (docs/evidence/gh394-accept-reject-20261110/
 * live-pass-bulk-and-single-change.json), already landed, already measured -- NOT re-derived
 * here: the engine's PUBLIC Builder surface (ApiDocument) exposes only the BULK path
 * (AcceptAllRevisionChanges/RejectAllRevisionChanges). The INDIVIDUAL accept
 * (CDocument.prototype.AcceptRevisionChange) is reachable only through the internal
 * `ApiDocument.Document` property, which is NOT the public surface -- the exact
 * EO_INTERNAL_DEPENDENCY shape the numbering-removal family (list.cjs's
 * NUMBERING_REMOVE_WRITE_ID) and the hyperlink-removal family (hyperlink-remove.cjs) already
 * carry: a Bridge WRITE that wraps the internal call, gated on a MEASURED runtime allowlist, never
 * called directly from a docx family file.
 *
 * UPDATE: a Bridge candidate now exists -- documentserver-patches/9.3.5.0/euro-office-bridge-
 * word-v1/rev8-candidate (built by build-rev8.py), capability docx.revision.single.write/v1,
 * word /8 ONLY, covering BOTH this family's accept_change AND #471's reject_change through one
 * `action` field. ROUTED + CODED, awaiting a LIVE measurement on a disposable test instance
 * before landing -- classify() still refuses by name on every OTHER runtime (internalGateOf's
 * `revisionAcceptBridge` is true only on /8), and still refuses on /8 itself until that
 * measurement confirms the handler behaves as built. Owner-GO (per #467) is needed only for the
 * production DS install, not for this candidate build or its measurement.
 */

const BRIDGE_WRITE_ID = 'docx.revision.single.write/v1';

/** GH #471 (Track Changes 4/10): reject_change is the SAME family as accept_change -- identical
 * selector shape, identical classify/resolve/verify (both intents remove the target from the
 * pending list, by definition of success; neither's own checks ever named "accept" or "reject"
 * specifically), differing ONLY in the `action` string the Bridge call carries and the human-
 * readable wording of the one wholeTaskChecks() message. capabilities.cjs registers BOTH
 * intents to this SAME module (family key 'track-changes-accept', unchanged) rather than
 * forking a byte-near-identical sibling file -- the established pattern other multi-intent
 * families already use. `actionOf` is the ONLY place that reads which of the two intents this
 * operation is. */
const actionOf = op => (op.intent === 'reject_change' ? 'reject' : 'accept');
const SUPPORTED_INTENTS = Object.freeze(['accept_change', 'reject_change']);

// GH #480 U4b (dev-lead decision): a table-cell/list-item change's own #469
// `identifier` is ALWAYS null (GH #480 U2 B/U3: "change-identifier-not-supported-for-reviewed-
// element-fallback") -- `selector: { stableKey }` is the alternative path to it, the read-side's
// own additive field (inventory.cjs's storedTableCellChangeKey/storedListItemChangeKey). EXACTLY
// one of the two keys, never both (an ambiguous instruction -- which one wins is not this
// family's call to make) and never neither.
const nonEmptyString = v => typeof v === 'string' && v.trim() !== '';
function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'selector'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  const sel = step.selector;
  const keys = sel && typeof sel === 'object' && !Array.isArray(sel) ? Object.keys(sel) : [];
  const byIdentifier = keys.join(',') === 'identifier' && nonEmptyString(sel.identifier);
  const byStableKey = keys.join(',') === 'stableKey' && nonEmptyString(sel.stableKey);
  if (!byIdentifier && !byStableKey) {
    return { ok: false, detail: `step ${index}: ${step.intent} requires a selector: EITHER { identifier } OR { stableKey } (exactly one, a value returned by read_tracked_changes)` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector: byIdentifier ? { identifier: sel.identifier } : { stableKey: sel.stableKey },
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- observation ----------------------------------------------------------------------------

/** GH #470 v12 (a LIVE finding on a disposable rev8-candidate test instance): with
 * `reviewedElement` no longer sent to the Bridge (see BRIDGE_FIELDS below -- the Bridge WIDENS to
 * "any value" on an omitted field, bridge-block.js rev8's own findMatches()), the Bridge's own
 * match narrows to author+rawType+value+(date if given). If ANOTHER pending change by the SAME
 * author shares that exact quartet (the two edits differ only by WHICH paragraph they are in --
 * reviewedElement), the Bridge would see >1 candidate and refuse target-ambiguous -- never a
 * silent wrong-accept, since the Bridge fails closed on >1 just like #469's own
 * identifier-collision guard does (see changeTarget below). But the caller asked for ONE specific
 * change by its #469 identifier, and a refusal only the Bridge can produce loses the name of WHY.
 * This reproduces the SAME quartet-collision test, author-scoped, against the FULL list (both
 * resolved and unresolved entries -- an unresolved entry is still a real pending change the
 * Bridge's own GetReviewReport() sees), so the family refuses named BEFORE any Bridge round-trip,
 * rather than discovering the same ambiguity a request later. */
function quartetOf(row) {
  return [row.author, row.type === 'other' ? row.rawType : RAW_TYPE_OF[row.type], row.value, String(row.date)].join('\u0000');
}
function reviewedElementRequired(list, targetRow) {
  const q = quartetOf(targetRow);
  return list.changes.some(c => c !== targetRow && quartetOf(c) === q);
}

/** The #469 row this identifier names -- 0/1/many, never guessed. A row whose OWN identifier is
 * null can never be the unique match (it cannot equal a non-empty string), so an unresolved #469
 * entry is already excluded by the equality check itself, not by a separate branch. */
function changeTarget(primary, identifier) {
  const list = trackedChangesListOf(primary && primary.document, (primary && primary.blocks) || []);
  if (!list) return { ok: false, reason: 'tracked-changes-unreadable' };
  const hits = list.changes.filter(c => c.identifier === identifier);
  if (hits.length === 0) return { ok: false, reason: 'accept-change-target-not-found' };
  if (hits.length > 1) return { ok: false, reason: 'accept-change-target-ambiguous', count: hits.length };
  if (reviewedElementRequired(list, hits[0])) return { ok: false, reason: 'accept-change-ambiguous-without-reviewed-element' };
  return { ok: true, row: hits[0] };
}

/**
 * GH #480 U4b: the stableKey sibling of changeTarget() above -- resolves EXACTLY one pending
 * change by its stored-package `stableKey` (inventory.cjs's own additive field on a table-cell/
 * list-item row, set by trackedChangesListOf from `document.storedTableCellRevisions`/
 * `storedListItemRevisions`) rather than by #469 `identifier`. SAME discipline: 0 or 2+ matches
 * refuse named (the SAME 'accept-change-target-...' strings changeTarget() uses -- a caller
 * already knows which selector it sent, so the string need not say which path resolved it), and
 * the SAME quartetOf/reviewedElementRequired collision guard applies (the Bridge matches on
 * author+type+value+(date) regardless of which selector located the row -- see lower()'s own
 * header comment). `primary.document` must ALREADY carry the stored revisions fields (the
 * caller's job -- see primaryWithEnrichment below -- never read here directly from a package).
 */
function changeTargetByStableKey(primary, stableKey) {
  const list = trackedChangesListOf(primary && primary.document, (primary && primary.blocks) || []);
  if (!list) return { ok: false, reason: 'tracked-changes-unreadable' };
  const hits = list.changes.filter(c => c.stableKey === stableKey);
  if (hits.length === 0) return { ok: false, reason: 'accept-change-target-not-found' };
  if (hits.length > 1) return { ok: false, reason: 'accept-change-target-ambiguous', count: hits.length };
  if (reviewedElementRequired(list, hits[0])) return { ok: false, reason: 'accept-change-ambiguous-without-reviewed-element' };
  return { ok: true, row: hits[0] };
}

/** GH #480 U4b: `ctx.enrichment` (core/execution/executor.cjs's own additive forward of
 * `observation.enrichment`, core/observation/observe.cjs) carries `storedTableCellRevisions`/
 * `storedListItemRevisions` (adapter.cjs's own `enrichObservation`, the SAME shape read-tools.cjs
 * already attaches for the READ path) -- merged into a FRESH `primary.document` view here, never
 * mutating the caller's own `primary`. Absent/malformed enrichment leaves `primary` untouched
 * (changeTargetByStableKey then simply finds nothing -- a stableKey selector with no enrichment
 * is indistinguishable from one that genuinely does not resolve, which is the correct fail-closed
 * shape: the REQUIRED enrichment policy (adapter.cjs's own observationRequestFor) already stops
 * the WHOLE task earlier, at the observation stage, whenever this family's own stableKey
 * selector could not get its enrichment at all -- this merge only ever sees the APPLIED case). */
function primaryWithEnrichment(primary, ctx) {
  const e = ctx && ctx.enrichment;
  if (!e || typeof e !== 'object') return primary;
  return { ...primary, document: { ...(primary && primary.document), ...e } };
}

/** Dispatches to changeTarget()/changeTargetByStableKey() by whichever selector key `plan()`
 * already validated as the step's own, exclusive selector (never both, never neither). */
function resolveBySelector(primary, selector, ctx) {
  return nonEmptyString(selector.stableKey) ? changeTargetByStableKey(primaryWithEnrichment(primary, ctx), selector.stableKey) : changeTarget(primary, selector.identifier);
}

// ---- classify / resolve ----------------------------------------------------------------------

/** The runtime check runs FIRST, before the identifier is resolved at all -- intentional, not an
 * oversight: resolving the identifier means walking the document's own tracked-changes list,
 * and on any runtime where the write capability does not exist, that walk's result could never
 * be acted on anyway, so there is nothing to gain by doing it first and something to lose (a
 * caller could learn whether a given identifier currently resolves on a runtime that can never
 * write, which is not a distinction this family needs to expose). The practical consequence: on
 * a runtime where the Bridge capability is not proven, EVERY identifier -- a real one, a stale
 * one, or a bogus one that never existed -- refuses with the SAME reason
 * (docx-revision-accept-bridge-write-runtime-not-proven); the identifier-specific refusal reasons
 * below (accept-change-target-not-found / accept-change-target-ambiguous) can only be observed
 * once the runtime check has already passed. */
/** GH #471: `changeTarget()` is shared by both intents and its own three named reasons are
 * literal 'accept-change-...' strings (unchanged, #470's own deployed contract) -- surfaced here
 * (never inside changeTarget itself) as 'reject-change-...' for a reject_change operation, so a
 * failed reject's receipt never claims to be about an accept. 'tracked-changes-unreadable' has
 * no such prefix and passes through untouched, for either action.
 * GH #471 U3 point 7 (LIVE finding on production /7): the runtime-gate
 * reason below (classify()'s own FIRST check) is ALSO scoped through this same function -- it
 * was not, and a reject_change receipt on an unproven runtime named itself
 * 'docx-revision-accept-bridge-write-runtime-not-proven', the exact "claims to be about an
 * accept" shape this function's own stated purpose forbids. The replace is UNANCHORED (not
 * `^accept-`) so it reaches 'accept-' wherever it appears as the action-naming segment -- both
 * 'accept-change-...' (changeTarget's own shape) and 'docx-revision-accept-bridge-...' (this
 * gate's shape) carry it exactly once, never elsewhere in either string. */
function actionScopedReason(op, reason) {
  return actionOf(op) === 'reject' ? reason.replace(/accept-/, 'reject-') : reason;
}

function classify(primary, op, ctx = {}) {
  if (!primary || !primary.internalGate || primary.internalGate.revisionAcceptBridge !== true) {
    // GH #470 v8 fix (a LIVE finding on a disposable rev8-candidate test instance): the runtime string the gate
    // evaluated against is attached to the refusal -- never the manifest's capability list or
    // its content, just the DS version id already carried on internalGate.runtime -- so a
    // refusal here can be checked directly against which runtime the handshake actually
    // resolved to, instead of inferring it indirectly from a DIFFERENT capability's own gate.
    // GH #470 v9 fix (a LIVE finding: the v8 runtime field never reached the receipt --
    // write-tools.cjs's failureOf() 'classification' case only forwards a named whitelist of
    // evidence keys, the SAME GH #433/#428 B4 mechanism every other family's classification
    // evidence already goes through; `runtime` is now in that whitelist too). Also attaches the
    // two gate booleans this refusal actually depends on, so a future refusal like this one does
    // not need a second LIVE run just to see what the gate itself observed.
    const g = (primary && primary.internalGate) || {};
    return { state: 'FAIL_CLOSED', evidence: { reason: actionScopedReason(op, 'docx-revision-accept-bridge-write-runtime-not-proven'), runtime: g.runtime || null, revisionAcceptBridge: g.revisionAcceptBridge === true, documentProtectionBridge: g.documentProtectionBridge === true } };
  }
  const t = resolveBySelector(primary, op.selector, ctx);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: actionScopedReason(op, t.reason), ...(t.count ? { count: t.count } : {}) } };
  return { state: 'APPLY', evidence: { ...op.selector, type: t.row.type, author: t.row.author } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !SUPPORTED_INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const t = resolveBySelector(primary, op.selector, ctx);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: actionScopedReason(op, t.reason).replace(/-/g, '_').toUpperCase(), ...(t.count ? { count: t.count } : {}) };
  // GH #480 U4b: `target.selector` replaces the old bare `target.identifier` -- `lower()` never
  // read that field (only `target.row`), so this is additive, not a behavior change for the
  // existing identifier path; preDispatchCheck below now compares the WHOLE selector object.
  return { ok: true, target: { kind: 'tracked_change_accept', selector: op.selector, row: t.row }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'tracked_change_accept' && target.selector && target.selector.identifier === op.selector.identifier && target.selector.stableKey === op.selector.stableKey
    ? { ok: true } : { ok: false, dispatched: false, detail: `${actionOf(op)}-change-target-unresolved` };
}

// ---- lower --------------------------------------------------------------------------------------

/** #469's own mapped kind ('insertion'/'deletion') back to the engine's RAW GetReviewReport() Type
 * string ('TextAdd'/'TextRem') -- the Bridge handler matches against the raw string, never the
 * mapped one (inventory.cjs's CHANGE_TYPE_OF is the forward direction; a row this family ever
 * resolves is always 'insertion' or 'deletion', never 'other', since an unresolved #469 entry
 * carries no identifier and can never equal the selector's identifier string). */
const RAW_TYPE_OF = Object.freeze({ insertion: 'TextAdd', deletion: 'TextRem' });

/**
 * Sends the SAME measured-stable fields #469 derives its own identifier from (never the
 * identifier string itself, which is opaque by design and this codebase's own convention -- a
 * caller never parses it, and the Bridge handler does not either), EXCEPT reviewedElement (GH #470
 * v12, a LIVE finding on a disposable rev8-candidate test instance): with reviewedElement
 * included, bridge-block.js's own findMatches() refused target-not-found on both ACCEPT rounds of
 * the LIVE run -- a RAW probe on the SAME fixture, reviewedElement omitted, returned ok:true,
 * isolating it as the only differing field. `meta` still CARRIES row.reviewedElement (kept for
 * diagnostics/receipt evidence, the SAME "meta is not the Bridge payload" split v11 already made
 * for family/bridgeRevisionSingleWrite); BRIDGE_FIELDS below is what actually reaches the Bridge,
 * and reviewedElement is no longer in it -- the Bridge WIDENS to "any value" on an omitted field
 * (bridge-block.js's own findMatches()), so the handler re-resolves the unique change engine-side
 * from author+type+value+date alone, then calls the internal AcceptRevisionChange on it, the same
 * "re-verified immediately before the call" discipline every other command in this adapter uses.
 * changeTarget() above (reviewedElementRequired) refuses named BEFORE dispatch if that narrower
 * quartet would not be unique -- the Bridge's own >1 refusal is defense-in-depth, not the only
 * guard.
 */
function lower(op, target) {
  const row = target.row;
  const meta = Object.freeze({
    family: 'track-changes-accept', action: actionOf(op),
    author: row.author, type: RAW_TYPE_OF[row.type], value: row.value, date: row.date, reviewedElement: row.reviewedElement,
    bridgeRevisionSingleWrite: true,
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

// GH #470 v11 fix (a LIVE finding on a disposable rev8-candidate test instance): `meta` carries TWO different
// things -- `family`/`bridgeRevisionSingleWrite` are the DRIVER's own dispatch-routing keys
// (docx-driver.cjs reads command.meta.bridgeRevisionSingleWrite to decide to prepend
// gh470BridgeWritePrelude() at all), and author/type/value/date/reviewedElement are the ACTUAL
// Bridge args -- but commandBody() was sending the WHOLE meta object as the Bridge call's
// `fields`, including the two routing-only keys. The Bridge handler's own ALLOWED list
// (build-rev8.py's WRITE_IMPL) does not know those keys exist, so every accept/reject call
// refused "unsupported-property" before any mutation was even attempted. `meta` itself is kept
// as-is (the driver still needs its own two keys); only the Bridge-bound payload is filtered.
// v12: reviewedElement dropped from this list too -- see lower()'s own
// comment above for why; `meta.reviewedElement` is still set, just no longer forwarded here.
const BRIDGE_FIELDS = Object.freeze(['action', 'author', 'type', 'value', 'date']);
function bridgeFieldsOf(meta) {
  const out = {};
  for (const k of BRIDGE_FIELDS) if (meta[k] !== undefined) out[k] = meta[k];
  return out;
}

/** One callCommand. The driver prepends gh470BridgeWritePrelude() (__eoGh470RevisionWrite), defined
 * ONLY on this command -- every other command stays byte-identical. The prelude itself runs the
 * Bridge WRITE gate and the write() call; this body sends the fields through and returns the
 * receipt untouched (the B18/GH378 convention). */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(bridgeFieldsOf(meta))};
  return __eoGh470RevisionWrite(m);
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** Every OTHER change is byte-identical before/after, compared by its own CONTENT fields, never
 * by its #469 identifier: the identifier is DERIVED from a within-(author,paragraph) sequence
 * counter (inventory.cjs's trackedChangesListOf), so a sibling change sharing the same author AND
 * paragraph as the accepted one gets RENUMBERED once the accepted entry is removed from that
 * counter's input array -- the SAME underlying change, a different identifier. Comparing by
 * identifier would misreport that renumbering as a content change; comparing by content
 * (type/rawType/author/date/reviewedElement/value/unresolvedReason) does not. */
// GH #480 U4b: the bare `acceptedIdentifier` string narrowed the exclusion to identifier-keyed
// rows only -- a table-cell/list-item row's own identifier is ALWAYS null (never equal to any
// real selector value), so excluding by identifier alone would never exclude the TARGET row of a
// stableKey-resolved op, breaking the before/after comparison for exactly the case this unit
// adds. `excluded(c)` replaces the bare equality check -- the two existing call sites below pass
// a same-shaped predicate, never changing behavior for the identifier path.
function otherChangesUnchanged(beforeList, afterList, excluded) {
  const key = c => JSON.stringify([c.type, c.rawType, c.author, c.date, c.reviewedElement, c.value, c.unresolvedReason]);
  const before = beforeList.changes.filter(c => !excluded(c)).map(key).sort();
  const after = afterList.changes.filter(c => !excluded(c)).map(key).sort();
  return { ok: JSON.stringify(before) === JSON.stringify(after), before, after };
}

/** L1: the target (by whichever selector the op carries) is gone from the fresh list, and no
 * OTHER row changed. GH #480 U4b: `before`/`after` are the FULL Observation objects (not just
 * `.primary`) -- `before.enrichment`/`after.enrichment` are therefore already reachable here
 * without any further core wiring (core/verification/orchestrate.cjs passes the whole
 * before/after through unchanged); `resolveBySelector` merges whichever is present. */
function verifyPrimitive(op, before, after) {
  const beforeCtx = { enrichment: before && before.enrichment };
  const afterCtx = { enrichment: after && after.enrichment };
  const b = resolveBySelector(before && before.primary, op.selector, beforeCtx);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${actionScopedReason(op, b.reason)}` } };
  const enrichedAfterPrimary = primaryWithEnrichment((after && after.primary) || null, afterCtx);
  const afterList = trackedChangesListOf((enrichedAfterPrimary && enrichedAfterPrimary.document) || null, (enrichedAfterPrimary && enrichedAfterPrimary.blocks) || []);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable' } };
  const isStableKey = nonEmptyString(op.selector.stableKey);
  const matchesTarget = c => (isStableKey ? c.stableKey === op.selector.stableKey : c.identifier === op.selector.identifier);
  const stillThere = afterList.changes.some(matchesTarget);
  const enrichedBeforePrimary = primaryWithEnrichment(before.primary, beforeCtx);
  const beforeList = trackedChangesListOf(enrichedBeforePrimary.document, enrichedBeforePrimary.blocks);
  const others = otherChangesUnchanged(beforeList, afterList, matchesTarget);
  return { ok: !stillThere && others.ok, evidence: { ...op.selector, stillThere, others } };
}

/** L3, PRIMITIVE_INTEGRAL: the SAME other-changes-unchanged check -- for this intent (unlike
 * hyperlink-remove's text-wrapper removal) the primitive's own success check IS the preservation
 * invariant, so this reuses verifyPrimitive's own evidence rather than re-deriving it. */
function verifyPreservation(op, before, after) {
  return verifyPrimitive(op, before, after);
}

/** L2: the final state no longer lists the target identifier. The MATCH is always against
 * changeTarget()'s own raw, unscoped reason (fixed regardless of action); only the human-
 * readable message wording below reflects which intent this operation actually was. */
function wholeTaskChecks(op, finalObservation) {
  const t = resolveBySelector(finalObservation.primary, op.selector, { enrichment: finalObservation && finalObservation.enrichment });
  const verb = actionOf(op) === 'reject' ? 'rejected' : 'accepted';
  const selectorLabel = nonEmptyString(op.selector.stableKey) ? op.selector.stableKey : op.selector.identifier;
  return [{ name: `${op.id}: the tracked change ${selectorLabel} is ${verb} (no longer pending)`, ok: !t.ok && t.reason === 'accept-change-target-not-found' }];
}

// accept_change/reject_change name no text a later step could refer to -- the target is an identifier, not text
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation,
  wholeTaskChecks, producedText, changeTarget, changeTargetByStableKey, resolveBySelector, primaryWithEnrichment,
  BRIDGE_WRITE_ID, quartetOf, reviewedElementRequired, actionOf, SUPPORTED_INTENTS,
};
