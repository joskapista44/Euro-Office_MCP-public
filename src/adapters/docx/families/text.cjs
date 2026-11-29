'use strict';

const { EXACT_PARAGRAPH_LOOKUP, trackChangesRefusal } = require('./paragraph-lookup.cjs');
const { norm, countExact, resolveTextUnit, textUnits, trackedChangesListOf, pendingRevisionCarryAt, selectorTextOverlapsPendingChange } = require('../inventory.cjs');
const { resolveStableTarget } = require('../resolver.cjs');
// GH #479 U2: track mode ON delegates rewrite_paragraph's own write mechanism to the #476
// replace_text_tracked primitive (proven LIVE, GH #476 U1) -- never a new tracked-write
// mechanism. See classifyUnderTrackMode()/buildTrackedDelegateOp() below for the full reasoning.
const trackReplace = require('./track-replace.cjs');

// GH #420 U2 round 15 (the round's own design decision): `w:lock` values that
// forbid editing a content control's own CONTENT (as opposed to `sdtLocked`, which only forbids
// DELETING the control -- its content stays editable, the SAME distinction `lockEquivalent`
// elsewhere in this card's live harness already treats as "no content restriction"). Per the
// OOXML ST_Lock enum: `sdtContentLocked` forbids both delete and content-edit; `contentLocked`
// forbids content-edit only. Either one disqualifies the control-preserving path below.
const CONTENT_LOCKED_VALUES = Object.freeze(['sdtContentLocked', 'contentLocked']);

/**
 * DOCX `text` family: rewrite_paragraph (the M4 vertical slice).
 *
 * EXTRACT_SEMANTICS from the source oracle (joskapista44/euro-mcp f8c6d6cf, read-only):
 *   classify   docx-agent-idempotency.cjs:38-72   W9.2-R restart-safe identity
 *   lower      coedit-docx-target-text.cjs:32      exact-range rewrite, measured runtime facts
 *   verify     docx-session-basic-edit.cjs:62-72   old gone, new once
 *   preserve   docx-session-basic-edit.cjs:20      seven run properties, JSON-equal
 *
 * Contract placement (the difference from the source, stated):
 *   - classification is the M3 per-operation `classifyOperation`, from the FRESH observation only;
 *     receipt, history, process memory and stale fingerprints are not inputs (they are not passed).
 *   - property preservation is PRIMITIVE_INTEGRAL (owner review R1 after the M4 first checkpoint):
 *     part of the rewrite's semantic success, exactly as in the source, where a property mismatch
 *     made the primitive fail (docx-session-basic-edit.cjs:71-72). The executor runs it before the
 *     register decision; L1 PASS + properties not preserved -> DISPATCHED_OUTCOME_UNKNOWN, never
 *     APPLIED. The check itself is the separate verifyPreservation hook (L3), not folded into L1.
 *   - whole-task verification is STRONGER than the source (which checked "new text present once"
 *     only): the old text must be absent too, and a task that carried structural anchors must see
 *     the terminal text in that same context.
 */

const PRESERVED_PROPERTIES = Object.freeze(['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'language']);
const ANCHOR_FIELDS = Object.freeze(['kind', 'before', 'after', 'headingPath']);
// GH #425 U2: `list_item` added -- a list item is a genuine OOXML paragraph (numPr on its own
// pPr), and resolveListItemFallback() below (+ the SAME `kind: 'list_item'` tag it attaches to
// its returned target) is the only path that ever produces one here.
const REWRITABLE_KINDS = Object.freeze(['paragraph', 'heading', 'list_item']);
// Set by the adapter planner from an EXPLICIT task.recovery (adapter.cjs); never from stored state.
const UNRESOLVED = 'UNRESOLVED_UNCERTAINTY';

/**
 * GH #359 (1): `commandBody`'s named returns, for every guard that fires BEFORE the command's first
 * mutating engine call. No edit was ever ATTEMPTED on this path, so a driver reading one of these
 * back may safely treat it as "no write" (docx-driver.cjs's dispatch()).
 *
 * `rewrite-live-addtext-failed` (review feedback, point 2) is deliberately NOT in this list, even
 * though it fires before any OTHER mutating call succeeds: `AddText` IS the mutating call, and a
 * `!== true` return does not prove the engine's own change log stayed empty (a partial insert is
 * not ruled out). The same reasoning already excludes the post-AddText rollback branches
 * (text.cjs 290-301) -- `AddText` failing keeps the unconditional "write attempted" default, it
 * just never gets a name added to the no-write set.
 */
const REWRITE_NO_WRITE_REASONS = Object.freeze([
  'rewrite-live-no-document-or-empty-target',
  'rewrite-live-paragraph-not-found',
  // r25: the SAME pre-mutation lookup check above, named more precisely for one of its own
  // causes -- still strictly before any mutating engine call, the same class as its sibling.
  'rewrite-live-target-text-ambiguous-within-paragraph',
  'rewrite-live-range-text-mismatch',
  'rewrite-live-hyperlink-refused',
  'rewrite-live-not-paragraph',
  'rewrite-live-paragraph-text-not-unique',
  // GH #420 U2 round 15/16: the control-preserving branch's own pre-mutation refusals -- all
  // fire strictly before `run.ClearContent()` (the first mutating call on that path) is ever
  // reached. `rewrite-live-control-clear-failed` is deliberately NOT here, for the SAME reason
  // `rewrite-live-addtext-failed` above it is not: ClearContent() IS the mutating call, and a
  // `=== false` return does not prove the engine's own change log stayed empty. Round 16 removed
  // `rewrite-live-control-partial-paragraph-text` (it searched EVERY control for a live-text
  // match now, so a non-matching target simply falls through to the generic dance below instead
  // of being named-refused) and never adds `rewrite-live-control-secondary-run-clear-failed-
  // rolled-back`, for the SAME reason the other "...-rolled-back" reasons are excluded: it fires
  // AFTER the first run's own AddText already mutated the document.
  'rewrite-live-control-paragraph-multiple-controls',
  'rewrite-live-control-typed-unsupported',
  'rewrite-live-control-content-locked',
  'rewrite-live-control-run-shape-unsupported',
  'rewrite-live-control-empty-replacement-unsupported',
  'rewrite-live-control-run-no-clear-or-addtext',
  // GH #420 U2 round 17: the two new run-level primitives' own pre-mutation guards -- the SAME
  // ClearContent()-is-the-mutating-call reasoning above excludes every "...-clear-failed" and
  // "...-rolled-back"/"...-rollback-failed" reason these primitives can return; only the guards
  // that fire before either run is ever touched are listed here.
  'rewrite-live-plain-run-no-clear-or-addtext',
  'rewrite-live-whole-paragraph-split-no-anchor-run',
  // r24 (a LIVE finding, round r23's own follow-up): a control at the paragraph's own edge has no
  // run at all on the missing side -- creating a new one there (cloning the OTHER, existing
  // anchor's own text properties) is attempted before refusing. Both of these fire strictly
  // BEFORE paragraph.AddElement() -- the capability check, and Api.CreateRun() itself
  // failing/throwing, neither of which has touched the document. AddElement() throwing is a
  // DIFFERENT reason (rewrite-live-whole-paragraph-split-create-run-insert-failed, deliberately
  // NOT listed here): that call IS the first mutating engine call on this path, the SAME
  // ClearContent-is-the-mutating-call reasoning above excludes it, the same way AddText's own
  // failure is excluded everywhere else in this list.
  'rewrite-live-whole-paragraph-split-create-run-unsupported',
  'rewrite-live-whole-paragraph-split-create-run-failed',
  // the paragraph holds a control, but neither a literal-control match, the plain-run primitive,
  // nor the whole-paragraph split primitive resolves this shape -- refused before any mutating
  // call is ever reached (round 16's old unconditional fallthrough to the generic dance is gone;
  // that dance was never reliable for a control-bearing paragraph, per the round's own live
  // finding this round responds to).
  'rewrite-live-control-paragraph-unresolved-target',
  // GH #422 U5: the field-holding paragraph's run-level primitive -- every one of these fires strictly BEFORE run.ClearContent() (the first mutating call on that path); the
  // "...-clear-failed" / "...-rolled-back" / "...-rollback-failed" reasons are excluded for the SAME ClearContent-is-the-mutating-call reasoning as above.
  'rewrite-live-field-paragraph-span-not-found',
  'rewrite-live-field-paragraph-span-not-in-one-run',
  'rewrite-live-field-paragraph-run-no-clear-or-addtext',
  // GH #422 U5 v2 (code-review finding): the per-run field/plain classifier's own named refusals -- same reasoning, strictly before
  // ClearContent(). A run this classifier cannot read, cannot place, or places inside the field's own begin..end span (or its own standalone fldSimple run) never reaches
  // the write below.
  'rewrite-live-field-paragraph-run-class-unreadable',
  'rewrite-live-field-paragraph-run-shape-unrecognized',
  'rewrite-live-field-paragraph-span-in-field-result',
  // GH #422 U7: the placeholder rewrite of a field paragraph (the paragraph's COMPLEX-field spans are READ through the word /15 Bridge, docx.paragraph.fieldSpans.read/v1) -- every one of these fires strictly
  // BEFORE the first run.ClearContent() (the first mutating call on that path); the "...-run-clear-failed" / "...-addtext-failed-rolled-back" / "...-verify-failed-rolled-back" reasons and
  // "rewrite-field-spans-rollback-failed" are excluded for the SAME ClearContent-is-the-mutating-call reasoning as the lists above.
  'rewrite-live-field-spans-no-placeholder',
  'rewrite-live-field-placeholder-sequence',
  'rewrite-live-field-placeholder-literal-collision',
  'rewrite-live-field-spans-paragraph-index-unresolved',
  'rewrite-live-field-spans-bridge-read-failed',
  'rewrite-live-field-spans-run-count-mismatch',
  'rewrite-live-field-spans-field-unresolved',
  'rewrite-live-field-spans-nested',
  'rewrite-live-field-spans-field-count-mismatch',
  'rewrite-live-field-spans-gap-non-run',
  'rewrite-live-field-spans-gap-multiple-runs',
  'rewrite-live-field-spans-gap-no-plain-run',
  'rewrite-live-field-spans-gap-empty-replacement-unsupported',
  'rewrite-live-field-spans-run-no-clear-or-addtext',
]);

/**
 * `step.expectedPreservation` (OPTIONAL, owner decision R2 point 6): an explicit expected property
 * contract from the caller -- a subset of the seven properties. Never required; when present it is
 * the only thing that can prove a terminal state's properties once the original baseline is gone.
 */
function validExpectation(value) {
  if (value === undefined) return { ok: true };
  if (!value || typeof value !== 'object' || Array.isArray(value)) return { ok: false, detail: 'expectedPreservation must be an object' };
  const keys = Object.keys(value);
  if (keys.length === 0) return { ok: false, detail: 'expectedPreservation is empty' };
  const unknown = keys.filter(k => !PRESERVED_PROPERTIES.includes(k));
  if (unknown.length) return { ok: false, detail: `expectedPreservation has unknown properties: ${unknown.join(', ')}` };
  return { ok: true };
}

function plan(step, index) {
  if (typeof step.text !== 'string') return { ok: false, detail: `step ${index}: rewrite_paragraph requires text` };
  if (!step.selector || typeof step.selector !== 'object') return { ok: false, detail: `step ${index}: rewrite_paragraph requires a selector` };
  const expectation = validExpectation(step.expectedPreservation);
  if (!expectation.ok) return { ok: false, detail: `step ${index}: ${expectation.detail}` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: 'rewrite_paragraph',
      selector: step.selector,
      text: step.text,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(step.expectedPreservation ? { expectedPreservation: Object.freeze({ ...step.expectedPreservation }) } : {}),
    },
  };
}

function anchorsOf(selector) {
  return ANCHOR_FIELDS.filter(k => {
    const v = selector && selector[k];
    return v !== undefined && v !== null && !(Array.isArray(v) && v.length === 0) && v !== '';
  });
}

/**
 * GH #425 U2: `resolveStableTarget()`'s flat `primary.blocks` search folds consecutive list items
 * into ONE synthetic `{kind:'list', items:[...]}` entry, whose own `blockText()` is the JOINED
 * text of every item -- never one item's own exact text. A plain `{text}` selector naming an
 * EXISTING list item's unique text therefore NOT_FOUNDs there, even though the text genuinely,
 * uniquely exists. `textUnits()`'s already-flattened `list_item` units (inventory.cjs, used today
 * only by the "a later step turns this into a list item" successor fallback) see it.
 *
 * Scoped to the SIMPLEST selector shape -- plain text, no anchors (`kind`/`before`/`after`/
 * `headingPath`), no `contains` -- because `resolveTextUnit()` supports none of those modifiers;
 * silently ignoring them here would be a correctness regression, not a widening. A caller that
 * wants an anchor-scoped or `contains` match keeps going through the existing terminal-selector
 * path below (unaffected by this function returning `null`).
 *
 * Returns `null` when this fallback does not apply at all (anchored/contains selector, or no
 * `text` field) OR when there is no list-item match (`text-unit-not-found` -- the caller's
 * EXISTING NOT_FOUND handling runs unchanged, nothing new is claimed). Returns `{ok:false,
 * ambiguity:'LIST_ITEM_AMBIGUOUS', candidates}` for 2+ matches -- a NEW, named ambiguity, never
 * silently merged into the block-level search's own generic `AMBIGUOUS`. Returns `{ok:true,
 * target}` for exactly one match -- `target` is the unit's own `.node`, already carrying
 * props/runs/hyperlinks/format (inventory.cjs's `attachTo()` enriches every list item the SAME
 * way it enriches a paragraph/heading block, GH #469's own construction), tagged with `kind:
 * 'list_item'` (the ONLY place that tag is ever produced) so `resolve()`'s `REWRITABLE_KINDS`
 * check below sees it correctly.
 */
function resolveListItemFallback(primary, selector) {
  if (!selector || typeof selector !== 'object' || selector.text === undefined) return null;
  if (anchorsOf(selector).length > 0 || selector.contains === true) return null;
  const u = resolveTextUnit(primary, selector.text);
  if (u.ok) {
    if (u.unit.kind !== 'list_item') return null; // a paragraph/heading unit -- the flat search above would already have found this
    return { ok: true, target: { ...u.unit.node, kind: 'list_item' }, selector, ambiguity: null };
  }
  if (u.reason === 'text-unit-ambiguous') return { ok: false, target: null, selector, ambiguity: 'LIST_ITEM_AMBIGUOUS', candidates: u.count };
  return null; // 'text-unit-not-found'
}

/** GH #425 U2: the SAME list-item fallback classify()/resolve() use, for the two verification
 * call sites (L1/L3) that also resolve a plain selector directly via resolveStableTarget. The two
 * failure shapes (ambiguous / not found) are not distinguished here -- a verification call site
 * already fails closed on a null target either way, exactly as it did before this fallback. */
function resolveTargetWithListItemFallback(primary, selector) {
  const r = resolveStableTarget(primary, selector);
  if (r.ok) return r.target;
  if (r.ambiguity === 'NOT_FOUND') {
    const fb = resolveListItemFallback(primary, selector);
    if (fb && fb.ok) return fb.target;
  }
  return null;
}

/**
 * The derived preservation expectation: the seven properties of the FRESH pre-mutation target.
 *
 * GH #359 (3/3), measured LIVE (three run-count shapes -- MULTIRUN, MULTIRUN_PB, MULTIRUN3):
 * a property the source paragraph's runs disagree on is ABSENT
 * from target.props (the engine's own multi-run TextPr read returns undefined for a mixed value,
 * the same measured behaviour comparable()'s caller already documents for the whole-paragraph
 * formatting family), and on all three measured shapes the rewrite's new, single run
 * DETERMINISTICALLY takes on the FIRST source run's own value for that property. So a property
 * missing here, when the source paragraph's runs are readable and there is more than one of them,
 * falls back to the first run's own format -- every other property (present in target.props, or
 * missing for any OTHER reason: runs unreadable, a single run, or the first run's own value for
 * that property also unset) is left UNCHANGED, so verifyPreservation's fail-closed comparison
 * below still fires exactly as before this change.
 *
 * GH #359 kovetes, MERT LIVE (prod DS cell /26, egy vegyes betumeretu bekezdesen): a fenti fallback
 * 11-et (run-format, PONT) adott a tarolt/tarsitott target.props 22 (FELPONT) helyett -- a ket mezo
 * KULONBOZO egysegben jon (docx-driver.cjs: a paragraph-szintu props.fontSize a NYERS GetFontSize()
 * felpontban, a futasnyi (run) format.fontSize ugyanazt az erteket mar PONTRA osztva adja, / 2-vel).
 * A fontSize fallback ezert a run-format ertekét *2-vel konvertalja a felpontos target.props-konvenciora,
 * MIELOTT beirna az expected-be -- csak ezt az EGY propertyt erinti, a tobbi hat valtozatlan marad.
 */
function derivedExpectation(target) {
  if (!target || !target.props) return null;
  // Built in PRESERVED_PROPERTIES order directly (not comparable() + a later insertion) so a
  // collapsed-from-the-first-run key sits where it would if target.props had carried it all
  // along -- verifyPreservation's JSON.stringify comparison is key-ORDER sensitive, and
  // `actual` (comparable(now.props) below) is always built in this same canonical order.
  const first = Array.isArray(target.runs) && target.runs.length > 1 && target.runs[0] ? target.runs[0].format : null;
  const expected = {};
  for (const k of PRESERVED_PROPERTIES) {
    if (target.props[k] !== undefined) expected[k] = target.props[k];
    else if (first && first[k] !== undefined) expected[k] = k === 'fontSize' ? first[k] * 2 : first[k];
  }
  return expected;
}

function propertiesMatch(actual, expected) {
  return Object.keys(expected).every(k => JSON.stringify(actual[k]) === JSON.stringify(expected[k]));
}

/**
 * A terminal text is present. May that be called SATISFIED? (owner decision R2)
 *
 *   explicit expectedPreservation   -> SATISFIED only if the terminal run properties match it;
 *                                      unreadable or different -> FAIL_CLOSED
 *   caller says this operation ended in unresolved uncertainty (task.recovery), no explicit
 *   expectation                     -> FAIL_CLOSED preservation-baseline-unavailable: the original
 *                                      baseline is gone, so the P1 postcondition cannot be proven
 *   neither                         -> SATISFIED by the terminal contract (the normal idempotent
 *                                      retry). A fresh invocation that carries no recovery context
 *                                      is indistinguishable from a new task; nothing in it says a
 *                                      previous run was uncertain (information-theoretic limit).
 */
function terminalVerdict(target, op, proof, extra = {}) {
  if (op.expectedPreservation) {
    const actual = derivedExpectation(target);
    if (!actual) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-terminal-properties-unreadable', ...extra } };
    if (!propertiesMatch(actual, op.expectedPreservation)) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-terminal-preservation-mismatch', expected: op.expectedPreservation, actual, ...extra } };
    }
    return { state: 'SATISFIED', evidence: { text: op.text, ...extra, proof, preservation: 'terminal-properties-match-explicit-expectation' } };
  }
  if (op.recovery === UNRESOLVED) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable', ...extra } };
  }
  return { state: 'SATISFIED', evidence: { text: op.text, ...extra, proof } };
}

/**
 * W9.2-R, re-expressed, plus the P1 retry rule (owner decision R2). A rewrite is TRANSFORMATIVE:
 * once it succeeds, the text identity the task selected by is gone -- and with it the property
 * baseline. So:
 *   original target resolves  -> already terminal? terminalVerdict; else the new text must not
 *                                already exist elsewhere (two contradicting states -> FAIL_CLOSED);
 *                                APPLY with the DERIVED expectation from this fresh state (an
 *                                explicit expectation that contradicts it -> FAIL_CLOSED)
 *   original target ambiguous -> FAIL_CLOSED (the starting point itself is uncertain)
 *   original target absent    -> a terminal state is locatable ONLY with the task's own structural
 *                                anchors (kind / before / after / headingPath), then terminalVerdict;
 *                                no anchors -> FAIL_CLOSED ("the expected text occurs once" is not enough)
 */
/**
 * GH #418 v2: a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from this family's own
 * classifyInner() (e.g. a feature-specific unreadable-list refusal) always wins -- the
 * document-wide tracked-changes check only overrides a result that was about to let a
 * write through (APPLY/SATISFIED). This still refuses EVERY dispatch on a document whose
 * track-changes state is unobservable or carries a pending revision (paragraph-lookup.cjs's
 * own header comment has the full reasoning), it just never masks a MORE specific existing
 * refusal with the generic one.
 */
/**
 * GH #420 U2 round 15/16 (the round's own design decision): the SNAPSHOT-side half of the
 * content-control-preserving eligibility check, shared by classifyResolvedTarget (pre-dispatch,
 * below) and verifyPrimitive/verifyPreservation (post-dispatch, to identify WHICH control this
 * rewrite targeted). Deliberately CONSERVATIVE: it only ever returns a row for a PLAUSIBLE
 * candidate -- the EXACT shape (the control's own LIVE text matches `selectorText` exactly, and
 * it carries at least one non-empty run) can only be fully proven LIVE, in commandBody below,
 * which this function has no access to. A `null` here from classifyResolvedTarget's call site
 * therefore means "stays refused, unchanged" (round 12's own behaviour); a non-null row does NOT
 * mean the write will succeed -- only that it may be ATTEMPTED, with the live check as the real
 * gate.
 *
 * round 16: matched by the control's OWN text (`row.text`, the new per-control field
 * docx-content-controls-read.cjs now reports), scoped to controls living in THIS paragraph
 * (`row.paragraph === paragraphText`, round 15's own check, unchanged) -- NOT by the paragraph's
 * text alone. This is what lets a target resolve to ONE specific control among several sharing a
 * paragraph, or a control that merely co-exists with other plain text in it; round 15's narrow
 * case (the control IS the whole paragraph) is the special case where `selectorText` happens to
 * equal `paragraphText` too.
 */
/** The content-control rows reported as living in this paragraph (by `row.paragraph`, round
 * 15's own check, unchanged) -- shared by `preservableControlRowFor` and
 * `controlsInParagraphClaim` below so the two never drift against each other. */
function contentControlRowsInParagraph(primary, paragraphText) {
  const contentControls = primary && primary.document ? primary.document.contentControls : undefined;
  if (!Array.isArray(contentControls)) return [];
  return contentControls.filter(row => row && typeof row.paragraph === 'string' && norm(row.paragraph) === norm(paragraphText));
}

function preservableControlRowFor(primary, paragraphText, selectorText) {
  const matching = contentControlRowsInParagraph(primary, paragraphText).filter(row => typeof row.text === 'string' && norm(row.text) === norm(selectorText));
  if (matching.length !== 1) return null;
  const row = matching[0];
  if (row.classType !== 'inlineLvlSdt' || row.type !== 'richText') return null;
  if (CONTENT_LOCKED_VALUES.includes(row.lock)) return null;
  return row;
}

/**
 * GH #420 U2 round 16: true when SOME control living in this paragraph MIGHT be `selectorText`
 * -- either it claims that text exactly, or its OWN text is not a readable string at all (either
 * truly not a string, or the engine's own documented 'UNOBSERVABLE:<reason>' sentinel, the SAME
 * convention docx-content-controls-read.cjs already uses for every other read failure on this
 * driver). The second half is deliberate, fail-SAFE: an unreadable `row.text` means the snapshot
 * cannot rule out that THIS is the real target, so it is treated the SAME as a claim, never
 * silently assumed to be unrelated plain text. Without this, a read failure on one control would
 * make EVERY other text in the same paragraph look like a safe plain-text candidate to
 * classifyResolvedTarget below -- precisely backwards for a conservative, fail-closed check.
 *
 * Used by classifyResolvedTarget to tell apart "the target IS (or might be) some control's
 * text, just not a supported shape -- stays refused" from "no control claims or might claim this
 * text at all -- a plausible PLAIN-text candidate, let it through to the generic dance".
 */
function controlsInParagraphClaim(primary, paragraphText, selectorText) {
  return contentControlRowsInParagraph(primary, paragraphText)
    .some(row => typeof row.text !== 'string' || row.text.startsWith('UNOBSERVABLE:') || norm(row.text) === norm(selectorText));
}

/**
 * GH #420 U2 round 19 (the round's own finding): the "plain span inside a control-bearing
 * paragraph" shape (case (a) of the round's own spec: `selector.text` is a substring of the
 * paragraph that claims NO control's own text) resolves and dispatches correctly already
 * (classifyResolvedTarget's own fall-through + the live command body's plain-run primitive), but
 * verifyPrimitive/verifyPreservation had no branch for it -- their GENERIC fallback expects
 * `op.text` to be the WHOLE new paragraph text, which it is not here (it is only the new
 * substring), so a genuinely-correct write was reported DISPATCHED_OUTCOME_UNKNOWN (L1 fail)
 * every time. Mirrors `controlsInParagraphClaim`'s own negation -- returns the untouched control
 * row(s) this paragraph holds when NONE of them claims `selectorText`, `null` otherwise (no
 * controls at all, or `selectorText` IS/might-be one of their own texts -- that shape is
 * `preservableControlRowFor`'s, or the conservative refusal, never this branch's).
 */
function plainSpanControlRowsFor(primary, paragraphText, selectorText) {
  const rows = contentControlRowsInParagraph(primary, paragraphText);
  if (rows.length === 0) return null;
  if (controlsInParagraphClaim(primary, paragraphText, selectorText)) return null;
  return rows;
}

/**
 * GH #420 U2 round 20 (a live review finding): the plain-span paragraph text `oldWhole`
 * must become with `oldSpan` replaced by `newSpan` at its ONE unambiguous occurrence -- never a
 * substring/containment check (`includes`), which false-UNKNOWNs whenever `newSpan` happens to
 * contain `oldSpan` ('ab' -> 'abc': the paragraph legitimately contains 'ab' again, inside 'abc'),
 * and is blind to ANY other change elsewhere in the same paragraph's plain text (it only ever
 * checks the two spans' presence/absence, never that nothing else moved). `null` when the
 * occurrence is missing or ambiguous in `oldWhole` -- the caller then has no expectation to prove
 * against, never a guessed one.
 */
function expectedAfterPlainSpanReplace(oldWhole, oldSpan, newSpan) {
  if (typeof oldWhole !== 'string' || typeof oldSpan !== 'string') return null;
  const at = oldWhole.indexOf(oldSpan);
  if (at < 0 || oldWhole.indexOf(oldSpan, at + oldSpan.length) !== -1) return null;
  return oldWhole.slice(0, at) + newSpan + oldWhole.slice(at + oldSpan.length);
}

/**
 * GH #422 U7: the PLACEHOLDER of a field in a rewrite's new text -- `{{field:N}}`, N = the 0-based position of the paragraph's complex field by its begin marker (the Bridge's fieldSpans order, sorted by beginRun).
 * `present`: the reserved opener `{{field:` occurs at all (on a field-holding paragraph it is then NEVER literal text -- a non-field paragraph is untouched by this); `valid`: every occurrence is the strict
 * `{{field:<digits>}}` shape AND the numbers are 0,1,2,... each exactly once, in order (a missing / duplicated / unknown / reordered placeholder is refused by name, nothing written).
 */
const FIELD_PLACEHOLDER_OPENER = '{{field:';
function fieldPlaceholdersOf(text) {
  const t = typeof text === 'string' ? text : '';
  const opened = t.split(FIELD_PLACEHOLDER_OPENER).length - 1;
  if (opened === 0) return { present: false, valid: true, count: 0, reason: null };
  const strict = []; const re = /\{\{field:(\d+)\}\}/g; let m;
  while ((m = re.exec(t)) !== null) strict.push(Number(m[1]));
  if (strict.length !== opened) return { present: true, valid: false, count: opened, reason: 'malformed' };
  if (!strict.every((n, i) => n === i)) return { present: true, valid: false, count: opened, reason: 'sequence' };
  return { present: true, valid: true, count: strict.length, reason: null };
}
/** the text SEGMENTS around the placeholders (k placeholders -> k + 1 segments, an empty string where two placeholders touch or one opens / closes the text) */
function fieldPlaceholderSegments(text) {
  const t = String(text); const out = []; const re = /\{\{field:\d+\}\}/g; let prev = 0; let m;
  while ((m = re.exec(t)) !== null) { out.push(t.slice(prev, m.index)); prev = m.index + m[0].length; }
  out.push(t.slice(prev));
  return out;
}
/**
 * GH #422 U7: does `afterText` (one paragraph's text read AFTER the write) have the SHAPE the placeholder rewrite promises -- it starts with the first new segment, ends with the last, carries the interior segments in
 * order, and the text between them (the fields' own, untouched text) is found IN ORDER in the OLD paragraph text. Every comparison goes through norm() (the whole-file convention), and the in-between text is trimmed
 * the same way, so a gap's own edge whitespace never decides it. This is the host-side L1; the field runs' stored bytes are the LIVE harness's judgement (the stored document.xml fldChar chain).
 * KNOWN LIMIT: a field whose result text is EMPTY after the write cannot be told from a dropped one by text alone (the live body re-reads EVERY run before it returns, and the stored chain is the LIVE harness's).
 */
function fieldPlaceholderParagraphMatches(segments, oldText, afterText) {
  const s = segments.map(x => norm(x)); const t = norm(afterText); const o = norm(oldText);
  const last = s.length - 1;
  if (!t.startsWith(s[0]) || !t.endsWith(s[last])) return false;
  let pos = s[0].length; const between = [];
  for (let i = 1; i < last; i += 1) {
    const at = t.indexOf(s[i], pos);
    if (at < 0) return false;
    between.push(norm(t.slice(pos, at)));
    pos = at + s[i].length;
  }
  const tailStart = t.length - s[last].length;
  if (tailStart < pos) return false;
  between.push(norm(t.slice(pos, tailStart)));
  let from = 0;
  for (const y of between) {
    if (y === '') continue;
    const at = o.indexOf(y, from);
    if (at < 0) return false;
    from = at + y.length;
  }
  return true;
}

/**
 * GH #422 U5: a resolved target whose inline types carry a field shape (GH #289 / #422's own classes: pgNum = w:fldSimple, fldChar / instrText = a complex field) and whose inline state was
 * observed (never the named ['UNREAD'] / null unobservable states -- those keep refusing by name in classifyResolvedTarget).
 */
function holdsFieldShape(target) {
  return !!target && Array.isArray(target.inline) && !target.inline.includes('UNREAD')
    && (target.inline.includes('fldChar') || target.inline.includes('instrText') || target.inline.includes('pgNum'));
}

/**
 * GH #422 U5: the literal span a field-paragraph rewrite replaces -- the selector's own text for a `contains` selector, the whole paragraph's text otherwise (the SAME rule lower() uses for oldText).
 */
function fieldRewriteSpanOf(op, target) {
  return op.selector && op.selector.contains === true && typeof op.selector.text === 'string' ? op.selector.text : String(target.text || '');
}

/**
 * The fresh-target decision -- shared by the normal block-level resolution AND the GH #425 U2
 * list-item fallback below, since once a target is resolved (by EITHER path) the rest of the
 * decision (already-terminal? holds a hyperlink? conflicts with the new text elsewhere?
 * explicit-expectation contradiction?) is identical.
 */
function classifyResolvedTarget(target, primary, op) {
  if (norm(target.text) === norm(op.text)) {
    return terminalVerdict(target, op, 'fresh-live-selector-already-terminal');
  }
  // Positional attach (write gate) (consumer audit, the review): `target` here was resolved via a
  // selector that CAN disambiguate by anchor/position (resolveStableTarget, or its list-item
  // fallback) even when the target's own text is duplicated elsewhere -- unlike
  // classifyUnderTrackMode's own delegation to replace_text_tracked (below), whose
  // `selector: { text: targetText }` carries NO anchor and is therefore ALREADY ambiguous, and
  // refused, for any duplicate text, independently of this check. For THIS, untracked path, every
  // structural check below (hyperlink/field/content-control) reads `target.hyperlinks`/`.inline`,
  // which inventory.cjs's own document-wide positional attach can now populate for a duplicate-
  // text target instead of leaving them null -- so a duplicate-text paragraph that happens to
  // carry none of those elements would otherwise fall through every check below and reach
  // `preDispatchCheck`'s own `!target.props` gate only by luck (that gate is ALSO populated by the
  // same fix). This NAMED, independent gate -- using `countTextUnitOccurrences`, already defined
  // below and already used by this file's own idempotent-retry check at a later line, reused here
  // rather than re-derived -- refuses BEFORE any of those structural checks, regardless of
  // attachMode, so a document-wide non-unique target NEVER reaches dispatch via this path. The
  // SAME pattern `families/formatting.cjs`'s own `formattableTextOccurrences()` gate uses.
  if (countTextUnitOccurrences(primary, target.text) > 1) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-text-not-unique-write-unverifiable', text: target.text } };
  }
  // GH #479 U2 v3 (a LIVE finding, this round's own review point 3): the pending-revisions gate must decide
  // BEFORE this function's own structural checks below (hyperlink/field/contentControl) -- a LIVE
  // run on prod measured a revision-bearing target (track mode ON) refused named
  // field-state-unobservable instead of document-has-pending-revisions, because this function's
  // own inline-check (further below) ran first and happened to find an unobservable inline read
  // on THAT SPECIFIC target, hiding the more decisive, already-present pending-revision cause from
  // the caller. classify()'s own orchestration-level check (below in this file) already runs this
  // SAME diagnosis -- but only AFTER classifyInner (and therefore this function) has ALREADY
  // returned, so it can only act when the FIRST-returned reason was not itself FAIL_CLOSED.
  //
  // Scoped NARROWLY so this adds nothing on the overwhelming majority of documents: it only runs
  // when `trackChangesRefusal(primary)` names ONE of the two reasons this function's own caller
  // (classify(), below) already treats as NARROWABLE by a target-specific diagnosis
  // (`document-has-pending-revisions` -- U1 -- or `document-track-changes-on-unsupported` -- U2).
  // `revision-state-unobservable` (a malformed/unreadable trackChanges read) is DELIBERATELY left
  // untouched -- that reason is UNCONDITIONAL in classify()'s own orchestration (never narrowed by
  // a per-target diagnosis there either), and giving it the SAME early treatment here would be a
  // NEW, unreviewed behaviour change, not a fix for the reported reordering.
  //
  // SAFE to resolve the target the SAME way diagnosePendingRevisionGate already does
  // (resolveTargetWithListItemFallback) rather than reusing `target`/`op` directly, because this
  // function is reached ONLY via that SAME resolution path (classifyInner's own plain
  // resolveStableTarget success, or its NOT_FOUND + list-item-fallback success) -- never via
  // classifyInner's OTHER, special-case terminal paths (SECTION_/PARAGRAPH_ ordinal,
  // EMPTY_DOCUMENT retry, an unanchored list-item retry-terminal), which never call this function
  // at all and remain protected exactly as before by classify()'s own UNCHANGED orchestration-
  // level check. If `diagnosis.carries === false` (this target is provably clean), this falls
  // through to the structural checks below UNCHANGED -- this is a REORDERING of an existing
  // refusal, never a new one, and never an early APPLY/delegation of its own (U2's own
  // classifyUnderTrackMode delegation still only happens in classify()'s own orchestration, after
  // this function returns APPLY, exactly as before this round).
  {
    const trackGate = trackChangesRefusal(primary);
    const trackGateReason = trackGate && trackGate.evidence && trackGate.evidence.reason;
    if (trackGateReason === 'document-has-pending-revisions' || trackGateReason === 'document-track-changes-on-unsupported') {
      const diagnosis = diagnosePendingRevisionGate(primary, op);
      if (diagnosis.carries !== false) {
        const diagnosisFields = { ...diagnosis };
        delete diagnosisFields.carries;
        return { state: 'FAIL_CLOSED', evidence: { reason: 'document-has-pending-revisions', targetRevisionGate: diagnosisFields } };
      }
    }
  }
  // the rewrite pattern deletes a hyperlink in its target (measured LIVE, paragraph-lookup-hyperlink-shift-probe W2): refused
  // here, before any dispatch -- the command's own holdsHyperlink guard would only end in DISPATCHED_OUTCOME_UNKNOWN
  if (Array.isArray(target.hyperlinks) && target.hyperlinks.length > 0) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-holds-hyperlink', hyperlinks: target.hyperlinks.length } };
  }
  // GH #422 S3 v2 (CORRECTED, the card's own U3 review, point 2): gates on S1's inline[] type
  // tags, NOT on fields[] -- fields[] is detail-only (kind/instr), and its own error path
  // returns [] (the SAME shape as "provably no field"), which would fail OPEN on a paragraph
  // whose ToJSON read actually threw. inlineTypesOf's own error path is the NAMED ['UNREAD']
  // instead, so that is read here: a target whose inline state could not be observed refuses by
  // its own name (field-state-unobservable), never silently treated as field-free; a target
  // that DOES carry one of the field-shaped inline types (pgNum | fldChar | instrText -- GH
  // #289's own classes, the card's own U2a LIVE confirmation that 'fldSimple' never appears)
  // refuses by name too (rewrite-target-holds-field), the SAME discipline as the hyperlink
  // guard above.
  //
  // GH #422 v4 (the card's own U3 v3 review, point 2): `target.inline === null` IS reachable
  // here, by a path that does not touch any hand-built mock -- `resolveStableTarget`'s
  // `sectionHeading`+`paragraphOrdinal` selector (resolveSectionParagraph) picks a block by its
  // POSITION within a section, with no requirement that the block's text be unique. attachTo()'s
  // own live-text match (inventory.cjs, `list.filter(p => norm(p.text) === norm(node.text))`) IS
  // such a uniqueness requirement: two paragraphs sharing the same normalized text (two blank
  // paragraphs, a repeated placeholder line) make that match non-unique for BOTH, so
  // `node.inline` stays `null` for both, regardless of what the driver's own property read
  // reported for either one. A selector that disambiguates by position rather than by text
  // can still land on one of those two blocks. Proven live-shape (normalizeInventory +
  // resolveStableTarget, no hand-built target), not asserted: docx-gh422-v4-null-inline-
  // reachable.test.cjs. `undefined` remains unreachable through the real pipeline (docx-gh422-
  // v3-inline-never-undefined.test.cjs, unchanged) -- only a hand-built mock that skips
  // attachTo() produces it, and this guard still does not treat `undefined` as unobservable,
  // for the same unrelated-mock reason the v3 comment gave.
  // GH #491 U2: a paragraph INSIDE a block-level content control (target.sdtControl, from the driver's sdtParagraphs). A control with its CONTENT locked (contentLocked / sdtContentLocked) refuses its
  // paragraphs' text; sdtLocked (only the control itself cannot be deleted) writes through -- GH #491 U1 LIVE (prod, sdtLocked): the rewrite kept the control's tag / alias / lock. contentLocked is the
  // engine's own meaning, refused here WITHOUT a live measurement (named, not claimed measured). An empty replacement would delete the paragraph's text inside the control -- not supported.
  if (target.sdtControl) {
    if (CONTENT_LOCKED_VALUES.includes(target.sdtControl.lock)) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-in-content-locked-block-control', lock: target.sdtControl.lock, tag: target.sdtControl.tag } };
    }
    if (norm(op.text) === '') {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-in-block-control-empty-replacement-unsupported', tag: target.sdtControl.tag } };
    }
    // the dispatch needs the paragraph's property baseline (preDispatchCheck: the run formatting the rewrite keeps is read FROM it) -- an unread one stops HERE, named, never an APPLY that fails at the dispatch
    if (!target.props) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-in-block-control-property-baseline-unreadable', tag: target.sdtControl.tag } };
    }
  }
  // GH #305 regression fix (LIVE: a fresh document_create docx's `emptyDocument` write was
  // refused CLASSIFICATION/field-state-unobservable by the GH #422 field gate below -- its own
  // `target.inline === null` branch firing on a target this selector's resolver had ALREADY proven field-free).
  // `emptyDocument`'s own resolver (resolver.cjs's resolveEmptyDocument) returns THIS target only
  // after confirming, as its OWN precondition, that the document body is EXACTLY one paragraph
  // whose text is empty -- an empty paragraph carries ZERO runs, and every field shape this gate
  // guards against (pgNum / fldChar / instrText) is a RUN. There is nothing left unobserved to
  // name: the selector's own resolution already proved field-free, structurally, not by reading
  // `target.inline` at all. The SAME exemption `preDispatchCheck` already grants this selector,
  // for the identical reason ("an empty paragraph has nothing to read a baseline FROM"). Every
  // OTHER selector's null/UNREAD inline is UNCHANGED, still FAIL_CLOSED below.
  const emptyDocumentFieldExempt = !!(op.selector && op.selector.emptyDocument === true);
  if (!emptyDocumentFieldExempt && (target.inline === null || Array.isArray(target.inline))) {
    if (target.inline === null || target.inline.includes('UNREAD')) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'field-state-unobservable' } };
    }
    const complex = target.inline.includes('fldChar') || target.inline.includes('instrText');
    const simple = target.inline.includes('pgNum');
    if (complex || simple) {
      // GH #422 U5 (LIVE technique probe, prod bd27de63: RUN = ClearContent + AddText on the ONE direct plain run that holds the span keeps every field's stored XML byte-for-byte): the text OUTSIDE
      // the field is rewritable. Still refused by name, exactly as before: track mode ON, a paragraph inside a block-level control, and a paragraph that ALSO holds an inline content control (none of those mixes was measured with a field). An EMPTY replacement
      // (deleting the span) is refused too -- the run primitive writes text, and an emptied run next to a field was not measured. Whether the span sits inside ONE plain run is decided LIVE, in
      // commandBody (a span that crosses a field boundary refuses there, named, with zero mutation).
      // Track mode ON and a paragraph INSIDE a block-level content control keep the refusal unchanged too (neither shape was measured with a field).
      if (isTrackModeOn(primary) || target.sdtControl || contentControlRowsInParagraph(primary, target.text).length > 0) {
        return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-holds-field', fieldKind: complex ? 'complex' : 'simple' } };
      }
      if (norm(op.text) === '') {
        return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-holds-field-empty-replacement-unsupported', fieldKind: complex ? 'complex' : 'simple' } };
      }
      // GH #422 U7: the field PLACEHOLDER rewrite. The reserved opener `{{field:` in the new text of a field-holding paragraph means "keep the paragraph's complex fields where the placeholders stand"; every shape
      // that is not that is refused by name, before dispatch. The field spans themselves come from the word /15 Bridge READ, so a runtime that has not proven it refuses too (never a guessed run split).
      const ph = fieldPlaceholdersOf(op.text);
      if (ph.present) {
        if (!complex) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-field-placeholder-needs-complex-field', fieldKind: 'simple' } };
        if (op.selector && op.selector.contains === true) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-field-placeholder-contains-unsupported' } };
        if (!ph.valid) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-field-placeholder-invalid', detail: ph.reason } };
        if (String(target.text || '').includes(FIELD_PLACEHOLDER_OPENER)) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-field-placeholder-literal-collision' } };
        if (!(primary && primary.internalGate && primary.internalGate.fieldSpansReadBridge === true)) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-field-spans-runtime-not-proven' } };
      }
    }
  }
  // GH #420 U2 round 12 (URGENT -- a LIVE production finding, reproduced on today's deployed
  // binary): the SAME class of bug as the hyperlink refusal immediately above -- commandBody's
  // insert/verify/delete dance silently DELETES an inline content control that lives in the
  // target paragraph (measured LIVE: a second, post-normalization rewrite on a control-bearing
  // paragraph reports APPLIED / L1 PASS / L3 PASS while the stored file shows the control itself
  // gone, its text landing as a plain default-formatted run). Refused here, before any dispatch,
  // the SAME way the hyperlink case is -- the command's own dance would otherwise destroy the
  // control silently and still report success.
  //
  // Detection reuses the SAME measured field this adapter's own content-control read already
  // exposes, nothing new or guessed: a control row's `paragraph` is `GetParentParagraph().
  // GetText()` (docx-content-controls-read.cjs) -- a match (via the SAME `norm()` every other
  // text comparison in this file already uses, never a bespoke raw `===`) against this target's
  // own text means an inline content control lives in this exact paragraph.
  //
  // NOT YET COVERED, stated rather than guessed: a BLOCK-LEVEL content control that CONTAINS this
  // paragraph (the driver's own content-control read is "inline only, for now" -- its own header
  // comment) is invisible to this check; and an UNREADABLE `contentControls` signal (not an
  // array) does NOT refuse here either -- the SAME scope the hyperlink check above already has
  // (it only fires on a PROVEN, non-empty `target.hyperlinks`, never on an unreadable one). Both
  // gaps are open risk, not silently assumed safe.
  //
  // GH #420 U2 round 15/16 (the round's own design decision): the blanket refusal above is
  // NARROWED. round 15 let through ONE shape (the control IS the whole paragraph); round 16
  // widens this to: (a) the target is ONE SPECIFIC control's own text, among possibly several
  // controls/other plain text sharing the paragraph (preservableControlRowFor, by `row.text`
  // now, not just `row.paragraph`), or (b) the target does not match ANY control's own text in
  // this paragraph at all -- a plausible PLAIN-TEXT candidate, which the GENERIC rewrite dance
  // below has always handled correctly for plain paragraphs; letting it through here means that
  // dance now also runs for a paragraph that merely CO-EXISTS with an untouched control, with no
  // code change to the dance itself. Only (c) stays refused: the target IS some control's own
  // text, but in an unsupported shape (two+ controls share the exact text, a typed control, a
  // content-locked one) -- `controlsInParagraphClaim` tells (c) apart from (b).
  //
  // Both `preservableControlRowFor` and `controlsInParagraphClaim` are CONSERVATIVE snapshot
  // filters, not the final decision: lower()'s live command body (below) re-verifies the EXACT
  // shape live (which control, if any, really matches; how many non-empty runs it carries) right
  // before any mutation, and refuses, named, with zero mutation, if a snapshot "maybe" turns out
  // wrong live.
  const touchesControl = contentControlRowsInParagraph(primary, target.text).length > 0;
  if (touchesControl) {
    const hasLiteralSelectorText = !!(op.selector && typeof op.selector.text === 'string');
    const preservableRow = hasLiteralSelectorText ? preservableControlRowFor(primary, target.text, op.selector.text) : null;
    const claimedByAControl = hasLiteralSelectorText && controlsInParagraphClaim(primary, target.text, op.selector.text);
    // no literal selector.text (a heading/fingerprint selector resolved this target) -> no
    // reliable way to tell which control (if any) is being targeted -- keep the conservative,
    // round-12 blanket refusal rather than guess.
    if (!preservableRow && (!hasLiteralSelectorText || claimedByAControl)) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-target-holds-content-control-unsupported' } };
    }
  }
  if (resolveStableTarget(primary, { text: op.text }).ambiguity !== 'NOT_FOUND') {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-conflicting-old-and-new-state' } };
  }
  const expectedPreservation = derivedExpectation(target);
  if (op.expectedPreservation && expectedPreservation && !propertiesMatch(expectedPreservation, op.expectedPreservation)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-explicit-expectation-contradicts-baseline', expected: op.expectedPreservation, baseline: expectedPreservation } };
  }
  return { state: 'APPLY', evidence: { from: norm(target.text), expectedPreservation } };
}

/**
 * GH #479 U1 (Track Changes 10/10 follow-up, parent #467, incremental normal-write opening #1 of
 * N -- the owner's own principle: NOT a global gate shutoff, opened family-by-family): whether
 * THIS rewrite's own resolved target carries one of the document's pending revisions.
 *
 * `null` means "could not be decided" (the target failed to resolve, or the pending-change list
 * itself could not be derived) -- the caller treats that the SAME as `true` (stays refused): this
 * function only ever WIDENS the write surface when it can PROVE the target is clean, never when
 * the proof itself is missing.
 */
/**
 * r2 (a LIVE finding on U1's own harness, ROUND_A still refused): the boolean/null contract above
 * gave the caller no way to tell WHICH fail-closed branch fired -- a receipt showing only
 * `document-has-pending-revisions` could not distinguish "the target genuinely carries one" from
 * four structurally different reasons none of them are provably clean. Named here, once, so the
 * refusal evidence (classify(), below) and a future live harness round can both read the SAME
 * diagnosis instead of re-deriving it. `carries` keeps the EXACT boolean/null contract
 * `rewriteTargetCarriesPendingRevision` (unchanged, now a thin wrapper) and adapter.cjs's own
 * direct call both already rely on.
 */
/**
 * r8 (a LIVE finding -- a regression under r7's new target-unresolved passthrough to the
 * family's own refusal reason): a selector naming (or sitting inside) a pending revision's own
 * span is a DIFFERENT case from a genuinely unrelated, unresolvable selector. A tracked
 * deletion's own value is a SPAN inside a paragraph -- never that paragraph's own, standalone
 * current text -- so targeting it by `{ text: <the deleted span> }` never resolves through
 * `resolveTargetWithListItemFallback` at all, exactly like a wholly unrelated, mistyped
 * selector would. Without this check, r7's own passthrough would report the family's generic
 * `rewrite-terminal-identity-insufficient-selector` here, hiding the TRUE cause (the pending
 * revision itself) from the caller. Reuses the SAME #469 list `diagnosePendingRevisionGate`
 * itself derives -- no new engine read, no new ambiguity rule.
 *
 * r9 (a LIVE finding -- r8's own fix did NOT fire on the LIVE ROUND_B): read_text's own
 * documented contract (read-tools.cjs's own evidence string, GH #418) EXCLUDES an unambiguous
 * tracked-DELETED run from a block's own `text` -- a caller building a selector from a FRESH
 * read_text (as ROUND_B's own harness does: `{ text: target.text }`) therefore sends a CLEANED
 * selector with the deleted span already removed, never a substring of this primary's own
 * (uncleaned) `block.text`. r8's own `block.text.indexOf(t)` check assumed a substring
 * relationship that does not hold here -- the cleaned text is a DIFFERENT string (the deleted
 * span's surrounding whitespace collapsed), not a piece of the dirty one. OFFLINE HYPOTHESIS,
 * NOT YET LIVE-CONFIRMED (flagged on the card, r9's own diagnostics -- point 1/2 below -- are
 * what would confirm or refute it on the NEXT live run): simulate the SAME removal on this
 * primary's own `block.text` (the pending change's own `value`, once, normalized) and compare
 * THAT to the selector text, rather than assuming a substring.
 */
// GH #479 U3 v3 (reusing this for formatting.cjs/paragraph.cjs's own target-unresolved branch
// too): the resolution-independent core moved to inventory.cjs's
// own `selectorTextOverlapsPendingChange`, so formatting.cjs/paragraph.cjs reuse it too -- the
// SAME extraction `pendingRevisionCarryAt` already did. This wrapper's own job stays exactly what
// it was: pass THIS family's own `op.selector.text`, unchanged (behaviour-preserving refactor).
function selectorOverlapsPendingChange(primary, op) {
  const selectorText = op && op.selector && typeof op.selector.text === 'string' ? op.selector.text : '';
  return selectorTextOverlapsPendingChange(primary.document, primary.blocks, selectorText);
}

function diagnosePendingRevisionGate(primary, op) {
  const target = resolveTargetWithListItemFallback(primary, op.selector);
  if (!target) return { carries: null, reason: selectorOverlapsPendingChange(primary, op) ? 'target-in-pending-change' : 'target-unresolved' };
  const blockIndex = primary.blocks.indexOf(target);
  if (blockIndex < 0) return { carries: null, reason: selectorOverlapsPendingChange(primary, op) ? 'target-in-pending-change' : 'target-unresolved' };
  // GH #479 U3 (this round's own refactor, behaviour-preserving): the resolution-independent
  // part of this diagnosis -- everything from HERE onward, given only a blockIndex -- moved to
  // inventory.cjs's own `pendingRevisionCarryAt`, so the two NEW families this round wires in
  // (formatting.cjs, paragraph.cjs) reuse the EXACT same logic instead of a second copy. This
  // function's own job stays exactly what it was: resolve THIS family's selector to a blockIndex
  // the family-agnostic way every other call site here already does.
  return pendingRevisionCarryAt(primary.document, primary.blocks, blockIndex);
}

function rewriteTargetCarriesPendingRevision(primary, op) {
  return diagnosePendingRevisionGate(primary, op).carries;
}

function classify(primary, op) {
  const result = classifyInner(primary, op);
  // r5 (GH #479 U1, a LIVE finding on ROUND_D's own retry): SATISFIED means classifyInner's own
  // idempotent-retry contract already proved op.text is the terminal state -- ZERO dispatch, the
  // SAME "0 dispatch" convention this codebase's other SATISFIED sites already carry (write-
  // tools.cjs's own `done = e.status === 'APPLIED' || e.status === 'SATISFIED'`). The pending-
  // revisions gate exists to protect a WRITE from landing on an unproven target; a SATISFIED
  // result makes no write, so it has nothing to protect here. Without this, a retry right after a
  // successful APPLY resolves `diagnosePendingRevisionGate` against the OLD (now-gone) selector
  // text, gets `carries: null, reason: 'target-unresolved'`, and the SAME named refusal a
  // genuinely unresolved target gets overrides the correct SATISFIED -- misleading the caller into
  // retrying a write that already landed. `APPLY` is UNCHANGED below: a write IS about to happen,
  // so the gate still applies exactly as before this round.
  if (result.state === 'SATISFIED') return result;
  if (result.state !== 'FAIL_CLOSED') {
    const trackGate = trackChangesRefusal(primary);
    if (trackGate) {
      const reason = trackGate.evidence && trackGate.evidence.reason;
      // GH #479 U1: a document-has-pending-revisions refusal is suppressed for THIS operation
      // only when its own resolved target PROVABLY carries none of them -- track-mode-on (and an
      // unobservable track-changes read) stay unconditional, exactly as before this card; so does
      // a target that could not be resolved here at all (diagnosePendingRevisionGate's own
      // `carries: null` -> treated as carrying one, the fail-closed direction).
      // GH #479 U2 (Track Changes 10/10, parent #467, track mode ON): document-track-changes-on-
      // unsupported is ALSO deferred to this family now -- NOT as an exemption (the blanket
      // refusal does not simply disappear), but as a DIFFERENT dispatch mechanism: when the
      // target is genuinely clean (classifyInner already said APPLY, a write is needed, and the
      // target carries none of the EXISTING pending revisions -- the U1 rule, reused verbatim),
      // the write proceeds as a TRACKED replace (the #476 replace_text_tracked primitive,
      // delegated to below) instead of an outright refusal.
      if (reason === 'document-track-changes-on-unsupported') return classifyUnderTrackMode(primary, op);
      if (reason !== 'document-has-pending-revisions') return trackGate;
      const diagnosis = diagnosePendingRevisionGate(primary, op);
      if (diagnosis.carries === false) return result;
      // r2 (a LIVE finding): the public `reason` stays `document-has-pending-revisions` -- the
      // caller's own contract, unchanged -- but WHICH of this gate's fail-closed branches
      // produced that outcome is now named in the evidence, not re-derivable only from reading
      // the source. `targetRevisionGate` deliberately never collides with the document-level
      // `reason`/`pendingRevisionCount` fields already on `trackGate.evidence`.
      const diagnosisFields = { ...diagnosis };
      delete diagnosisFields.carries;
      return { ...trackGate, evidence: { ...trackGate.evidence, targetRevisionGate: diagnosisFields } };
    }
  }
  return result;
}

/**
 * GH #479 U2: the target's own CURRENT, full text, resolved the SAME way `diagnosePendingRevisionGate`
 * already does (`resolveTargetWithListItemFallback`, defined below -- the one resolution path
 * shared with the U1 pending-revision check). `null` when the target cannot be resolved at all
 * (never guessed).
 */
function resolvedTargetTextForTrackMode(primary, op) {
  const target = resolveTargetWithListItemFallback(primary, op.selector);
  return target && typeof target.text === 'string' ? target.text : null;
}

/**
 * GH #479 U2 v2: the SAME resolution as resolvedTargetTextForTrackMode above, but returning the
 * FULL target node instead of just `.text` -- needed only by classifyUnderTrackMode's own
 * structural-risk check (trackedRewriteStructuralRisk, below), which reads
 * target.hyperlinks/inline/noteRefs too. Every OTHER track-mode call site in this file
 * (resolve/lower/verifyPrimitive/verifyPreservation) only ever needed the text, so
 * resolvedTargetTextForTrackMode stays exactly as it was -- this is an ADDITION, not a
 * replacement.
 */
function resolvedTargetForTrackMode(primary, op) {
  return resolveTargetWithListItemFallback(primary, op.selector);
}

/**
 * GH #479 U2 v2 (this round's own review, point 2 -- a VALODI biztonsagi RES, not a style nit):
 * track mode's own write is never the family's narrowed, surgical edit the untracked path
 * (classifyResolvedTarget, above) performs -- it is a whole-paragraph TRACKED delete+insert
 * (buildTrackedDelegateOp below: the target's ENTIRE current text is deleted, op.text is
 * inserted as one new block). A paragraph that carries a hyperlink / field-or-drawing / content
 * control / footnote-or-endnote reference can lose or corrupt that element under such a blanket
 * delete+insert, even on a target the UNTRACKED path's own per-element checks already let
 * through. classifyResolvedTarget's checks are deliberately NOT reused by calling it here: this
 * is a SEPARATE, more conservative decision for the tracked-write shape, stated below rather
 * than silently narrowed to match the untracked path.
 *
 * STATED DECISION, wider than the untracked path's own inline check: classifyResolvedTarget
 * above refuses only on the field-SHAPED inline types (pgNum/fldChar/instrText -- GH #289/#422).
 * This function refuses on ANY non-empty `target.inline` instead (a drawing/image --
 * blipFill/image/paraDrawing, docx-driver.cjs -- included), because a whole-paragraph
 * delete-and-insert is just as capable of destroying a drawing as a field, and this gate has no
 * measured proof (the way the untracked path's own round 15/16 narrowing does) that a drawing
 * survives the tracked dance. Widest-safe, not narrowest-sufficient -- a future round with LIVE
 * proof that a specific inline shape survives may narrow this, but that is NOT this round's
 * finding.
 *
 * Reuses ONLY fields every resolved target already carries (never a new engine read): the SAME
 * `target.hyperlinks`/`target.inline` the untracked check above reads, the SAME
 * `contentControlRowsInParagraph` helper it calls, and `target.noteRefs` (footnote/endnote
 * REFERENCE counts, inventory.cjs/docx-driver.cjs) -- which the untracked path above never
 * needed (its own per-element dance never touched a note reference run), but this gate does: a
 * footnote/endnote reference is ordinary paragraph content that a delete-the-whole-text-and-
 * insert-new-text dance discards exactly like a hyperlink would.
 *
 * Returns `null` when no structural risk is detected (classifyUnderTrackMode may delegate to
 * `replace_text_tracked`); otherwise an object shaped for direct use as a FAIL_CLOSED `evidence`
 * value (`{ reason, ... }` -- never a softer signal).
 */
function trackedRewriteStructuralRisk(primary, target) {
  if (Array.isArray(target.hyperlinks) && target.hyperlinks.length > 0) {
    return { reason: 'rewrite-tracked-target-holds-structure', structure: 'hyperlink', hyperlinks: target.hyperlinks.length };
  }
  // `target.inline === null` is the SAME "could not observe" shape classifyResolvedTarget treats
  // as unobservable above (an ambiguous-text-match block, or an unparsable ToJSON read) -- never
  // silently treated as field-free here either. The existing reason name is reused verbatim
  // (same phenomenon, named once).
  if (target.inline === null || (Array.isArray(target.inline) && target.inline.includes('UNREAD'))) {
    return { reason: 'field-state-unobservable' };
  }
  if (Array.isArray(target.inline) && target.inline.length > 0) {
    return { reason: 'rewrite-tracked-target-holds-structure', structure: 'field', inline: target.inline };
  }
  const controlRows = contentControlRowsInParagraph(primary, target.text);
  if (controlRows.length > 0) {
    return { reason: 'rewrite-tracked-target-holds-structure', structure: 'contentControl', contentControls: controlRows.length };
  }
  // target.noteRefs: an object `{footnote,endnote}` (measured, possibly all-zero) | a STRING
  // starting 'UNOBSERVABLE:' (the driver's own named unreadable-count shape, notes.cjs) | `null`
  // (no reference-bearing read attached to this block at all). Only the STRING shape is
  // "could not observe" here -- `null` means no refs were ever found for this block, the SAME
  // "absent stays null" convention inventory.cjs's own attachTo() comment states.
  if (typeof target.noteRefs === 'string') {
    return { reason: 'rewrite-tracked-target-note-refs-unobservable', noteRefs: target.noteRefs };
  }
  if (target.noteRefs && typeof target.noteRefs === 'object' && ((target.noteRefs.footnote || 0) > 0 || (target.noteRefs.endnote || 0) > 0)) {
    return { reason: 'rewrite-tracked-target-holds-structure', structure: 'noteRef', noteRefs: target.noteRefs };
  }
  return null;
}

/** GH #479 U2: the SAME field `paragraph-lookup.cjs`'s own `trackChangesRefusal` reads
 * (`primary.document.trackChanges.trackModeOn`) -- never re-derived, read directly, so this can
 * never silently disagree with the gate that decided to reach this family in the first place. */
function isTrackModeOn(primary) {
  return !!(primary && primary.document && primary.document.trackChanges && primary.document.trackChanges.trackModeOn === true);
}

/**
 * GH #479 U2 (Track Changes 10/10, parent #467): reached only when classifyInner() already said
 * APPLY (a genuine write is needed -- SATISFIED/FAIL_CLOSED from classifyInner are handled by the
 * caller before this is ever called) AND the document's track mode is on. Two refusals, THEN a
 * delegation -- never a new write mechanism of this family's own:
 *
 *   1. The U1 rule, reused verbatim: a target that carries one of the document's EXISTING pending
 *      revisions stays refused (`document-has-pending-revisions`) -- tracking the NEW edit does
 *      not make disturbing an UNRELATED EXISTING one safe. `diagnosePendingRevisionGate` already
 *      resolves the SAME target this function needs, so its own `carries`/`reason` double as this
 *      function's own target-resolution outcome -- no second resolution call.
 *   2. A target that could not be resolved at all (`diagnosis.carries === null` with a reason
 *      OTHER than one of the content-aware ones) stays refused, named -- the SAME fail-closed
 *      direction `carries: null` already takes everywhere else in this card.
 *   3. A target that carries a hyperlink / field-or-drawing / content control / footnote-or-
 *      endnote reference stays refused too (`trackedRewriteStructuralRisk`, defined above) -- the
 *      tracked delete+insert below is whole-paragraph, and none of those elements are proven to
 *      survive it the way the untracked path's own narrower, per-element checks prove for the
 *      untracked dance.
 *   4. Otherwise (`carries === false`, a PROVABLY clean target, structurally plain): delegate to
 *      `replace_text_tracked` (GH #476, LIVE-proven) -- `findText` is the target's OWN full
 *      current text (so it matches EXACTLY ONCE, trivially, inside itself), `replaceText` is
 *      `op.text`. `track-replace.cjs`'s own `classify()` re-resolves this SAME text via
 *      `resolveStableTarget` (never trusts this function's own resolution) and separately refuses
 *      an ALREADY-pending-deleted span bound to this paragraph, or an ambiguous document-wide
 *      match on the identical text -- both named by `track-replace.cjs` itself, not re-derived
 *      here.
 */
function classifyUnderTrackMode(primary, op) {
  const diagnosis = diagnosePendingRevisionGate(primary, op);
  if (diagnosis.carries !== false) {
    const diagnosisFields = { ...diagnosis };
    delete diagnosisFields.carries;
    return { state: 'FAIL_CLOSED', evidence: { reason: 'document-has-pending-revisions', targetRevisionGate: diagnosisFields } };
  }
  const target = resolvedTargetForTrackMode(primary, op);
  if (!target || typeof target.text !== 'string') return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-tracked-target-unresolved' } };
  const structuralRisk = trackedRewriteStructuralRisk(primary, target);
  if (structuralRisk) return { state: 'FAIL_CLOSED', evidence: structuralRisk };
  return trackReplace.classify(primary, buildTrackedDelegateOp(target.text, op));
}

/** The SAME delegate-op shape both classify (above) and lower/resolve/verify (below) build --
 * named once so the SAME construction cannot silently drift between the classify-time and
 * dispatch-time calls. `targetText` is the target's OWN full text, freshly resolved by the
 * caller (never cached from an earlier call, the SAME "always re-derive" discipline
 * `track-replace.cjs`'s own `resolve()` header comment already states).
 */
function buildTrackedDelegateOp(targetText, op) {
  // `intent: 'replace_text_tracked'` is REQUIRED: track-replace.cjs's own `resolve()` refuses
  // named (INVALID_SELECTOR) on any op whose `intent` is not in its own `INTENTS` list -- this
  // delegate op is passed to that function's own `ctx.operation`, so it must self-identify the
  // SAME way a genuinely planned replace_text_tracked step would.
  return { intent: 'replace_text_tracked', selector: { text: targetText }, findText: targetText, replaceText: String(op.text == null ? '' : op.text) };
}

function classifyInner(primary, op) {

  const resolved = resolveStableTarget(primary, op.selector);
  if (resolved.ok) return classifyResolvedTarget(resolved.target, primary, op);
  // GH #425 U2: a plain exact-text selector NOT_FOUND-ed above may still be an EXISTING list
  // item -- resolveListItemFallback() sees it; anchored/contains selectors and a genuine absence
  // (text-unit-not-found) return null here and fall through to the existing handling, unchanged.
  if (resolved.ambiguity === 'NOT_FOUND') {
    const listFallback = resolveListItemFallback(primary, op.selector);
    if (listFallback) {
      if (!listFallback.ok) return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-list-item-ambiguous-old-target', candidates: listFallback.candidates } };
      return classifyResolvedTarget(listFallback.target, primary, op);
    }
  }
  if (resolved.ambiguity === 'AMBIGUOUS') {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-ambiguous-old-target', candidates: resolved.candidates } };
  }
  // M5 sectionHeading + paragraphOrdinal: the selector names a position in a section, not a text, so
  // an unresolved one has no anchor-based terminal fallback -- its own reason, before any dispatch
  if (/^(SECTION|PARAGRAPH)_/.test(String(resolved.ambiguity))) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `rewrite-${String(resolved.ambiguity).toLowerCase().replace(/_/g, '-')}`, available: resolved.available, candidates: resolved.candidates } };
  }
  // GH #307: `emptyDocument` no longer resolves once the write has landed -- the retry proof is NOT
  // anchor-based (there is no text to search by): the document is terminal when it is, again, exactly
  // one paragraph whose text is the task's OWN text. Anything else (someone else's text, more than one
  // paragraph) is a NAMED failure, never the generic "insufficient selector" (the selector was fine).
  if (resolved.ambiguity === 'EMPTY_DOCUMENT_NOT_EMPTY') {
    const blocks = (primary && primary.blocks) || [];
    if (blocks.length === 1 && blocks[0].kind === 'paragraph' && norm(blocks[0].text) === norm(op.text)) {
      return terminalVerdict(blocks[0], op, 'empty-document-retry-already-terminal');
    }
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-empty-document-retry-target-not-terminal' } };
  }
  const anchors = anchorsOf(op.selector);
  if (anchors.length === 0) {
    // GH #425 U2v2 (measured LIVE retry finding): before giving up with the generic reason,
    // check whether op.text is ALREADY the unique terminal state of a LIST ITEM specifically --
    // the idempotent-retry shape a plain, unanchored selector could never prove for a list item
    // before (the old text is gone by the time of the retry, and there is no anchor to re-locate
    // a terminal unit through). Deliberately SCOPED to resolveListItemFallback alone (never the
    // wider resolveTargetWithListItemFallback, which also matches a plain paragraph/heading): an
    // EXISTING acceptance test (docx-rewrite-slice.test.cjs, "retry identity: without structural
    // anchors a missing original is FAIL_CLOSED, never a blind SATISFIED") deliberately requires
    // an unanchored non-list retry to stay refused -- that invariant is preserved by never
    // widening this check beyond list items. Guarded to a NON-EMPTY op.text: an empty string
    // (the delete-shaped rewrite) would otherwise treat ANY unrelated empty list item as "this
    // delete's own terminal state".
    const alreadyTerminalListItem = op.text ? resolveListItemFallback(primary, { text: op.text }) : null;
    if (alreadyTerminalListItem && alreadyTerminalListItem.ok) return terminalVerdict(alreadyTerminalListItem.target, op, 'fresh-live-unanchored-retry-terminal-list-item');
    return { state: 'FAIL_CLOSED', evidence: { reason: 'rewrite-terminal-identity-insufficient-selector' } };
  }
  const terminal = resolveStableTarget(primary, terminalSelector(op, anchors));
  if (!terminal.ok && hasSuccessor(op)) {
    // W2.1: a declared later list step may have turned the rewritten paragraph into a list item
    const t = terminalUnit(primary, op, anchors);
    if (t.ok) return terminalVerdict(t.node, op, 'fresh-live-terminal-context-proven-as-text-unit', { anchors, successors: op.successorTransforms });
  }
  if (!terminal.ok) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `rewrite-terminal-target-${String(terminal.ambiguity).toLowerCase()}`, anchors } };
  }
  return terminalVerdict(terminal.target, op, 'fresh-live-terminal-context-proven', { anchors });
}

function terminalSelector(op, anchors = anchorsOf(op.selector)) {
  const s = { text: op.text };
  for (const k of anchors) s[k] = op.selector[k];
  // GH #359 (v2): beforeAlt/afterAlt (adapter.cjs's attachAnchorAlternates) are planner metadata on
  // op.selector, not one of ANCHOR_FIELDS -- carry them into the terminal selector too, or
  // resolveStableTarget's matchesAnchor never sees them and a neighbour rewritten by another
  // operation of this task fails this check even though classify()'s own top-level resolution
  // (which reads op.selector directly) already accepts it.
  if (op.selector && op.selector.beforeAlt !== undefined) s.beforeAlt = op.selector.beforeAlt;
  if (op.selector && op.selector.afterAlt !== undefined) s.afterAlt = op.selector.afterAlt;
  return s;
}

/**
 * GH #479 U2: when track mode is on, `classify()` already delegated the DECISION to
 * `track-replace.cjs` (`classifyUnderTrackMode`) -- this, the EXECUTION-time resolution path
 * (adapter.cjs's `resolveTarget` calls it, with `ctx.operation` set), must re-resolve through the
 * SAME delegate shape, or the dispatch would see a target `classify()` never agreed to (the SAME
 * "execution must re-resolve what classify approved" discipline the list-item fallback below
 * already follows). The resolved target is tagged `__trackedDelegate: true` so
 * `preDispatchCheck`/`lower()` (below) can tell a tracked dispatch apart from an untracked one
 * without needing `primary` themselves (their own call signature does not carry it).
 */
function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (op && isTrackModeOn(primary)) {
    const targetText = resolvedTargetTextForTrackMode(primary, op);
    if (targetText === null) return { ok: false, target: null, selector, ambiguity: 'NOT_FOUND' };
    const r = trackReplace.resolve(primary, selector, { operation: buildTrackedDelegateOp(targetText, op) });
    return r.ok ? { ...r, target: { ...r.target, __trackedDelegate: true } } : r;
  }
  const r = resolveStableTarget(primary, selector);
  if (r.ok) {
    if (!REWRITABLE_KINDS.includes(r.target.kind)) return { ok: false, target: null, selector, ambiguity: 'UNSUPPORTED_TARGET_KIND', kind: r.target.kind };
    return r;
  }
  // GH #425 U2: the SAME list-item fallback classifyInner() uses -- this is the EXECUTION-time
  // resolution path (adapter.cjs's resolveTarget calls it), so a target classify() already
  // approved must resolve here too, or the dispatch would see a target it never agreed to.
  if (r.ambiguity === 'NOT_FOUND') {
    const fb = resolveListItemFallback(primary, selector);
    if (fb) return fb;
  }
  return r;
}

/**
 * The editor command. The body re-expresses the source's measured runtime behaviour (the facts are
 * recorded in the source header, coedit-docx-target-text.cjs:1-29): exact Search range, unique;
 * GetParagraph(0); the exact target must occur once in its paragraph; ApiRange has no SetText, so
 * the replacement is inserted BEFORE the intact target, re-formatted with the old run properties,
 * and the OLD text is deleted through a FRESH exact range (the original range is stale after
 * AddText). Any failed step rolls back what it inserted. An empty replacement deletes the target.
 * The old text is verified at its KNOWN post-insert offset (targetOffset + replacement.length), never searched for: a replacement that CONTAINS the old text (GH #228) is a normal case.
 *
 * `meta` is a structured description of the same intent, for test transports that cannot run the
 * editor API. The real driver executes `body`; nothing else.
 */
function lower(op, target) {
  // GH #479 U2: resolve()'s own `__trackedDelegate` tag -- dispatch via the #476
  // replace_text_tracked primitive (track-replace.cjs's own `lower()`/`commandBody()`), never a
  // new tracked-write mechanism. `target.text` is the SAME old full text `resolve()` already
  // used to build its own delegate op -- rebuilt here, not carried on `target` itself, so this
  // never trusts a stale value the executor might have cached across calls.
  if (target && target.__trackedDelegate === true) {
    return trackReplace.lower(buildTrackedDelegateOp(target.text, op));
  }
  // GH #307: `emptyDocument` has no OLD TEXT to search by -- EXACT_PARAGRAPH_LOOKUP's whole premise
  // (find the paragraph that contains this exact string) does not apply to an empty string, so this
  // is a DIFFERENT command, not a degenerate case of the text-anchored one (measured live, GH #307
  // probe: commandBody('', newText) runs the text-anchored command and does nothing at all, via its
  // own `if (!doc || !targetText) return;`).
  if (op.selector && op.selector.emptyDocument === true) {
    const newText = String(op.text == null ? '' : op.text);
    return {
      kind: 'callCommand',
      body: emptyDocumentCommandBody(newText),
      meta: Object.freeze({ family: 'text', action: 'rewriteEmptyDocument', newText }),
    };
  }
  // GH #420 U2 round 19 (the round's own finding): a `contains: true` selector resolves `target`
  // to the WHOLE containing block (resolver.cjs's own `unique(hits, ...)` always returns the
  // matched BLOCK, never a sub-range) -- `target.text` is therefore the block's FULL text, not
  // the literal substring the caller named. Using it as the live command's own search string
  // would search for the WHOLE paragraph live, never the plain span or single control the
  // caller actually meant (classifyResolvedTarget's own control-aware narrowing, and the live
  // command body's literal-control-match / plain-run primitives, both key off `op.selector.text`
  // directly for exactly this reason). The literal selector text is used here whenever it is
  // present and `contains` was set -- identical to `target.text` for every EXISTING, non-`contains`
  // caller (there, `op.selector.text` and `target.text` are the SAME string by construction of
  // the exact-match resolution above), so this never changes behaviour for an unmodified caller.
  const literalContainsText = op.selector && op.selector.contains === true && typeof op.selector.text === 'string' ? op.selector.text : null;
  const oldText = String(literalContainsText !== null ? literalContainsText : (target.text || ''));
  const newText = String(op.text == null ? '' : op.text);
  // GH #422 U5: a field-holding target takes the run-level primitive (commandBody's fieldHolding branch) -- every other target is dispatched exactly as before.
  const fieldHolding = holdsFieldShape(target);
  // GH #422 U7: a field-holding target whose new text carries the placeholder opener takes the Bridge-backed field-spans body (classify() already refused every shape that is not a valid, whole-paragraph, complex-field one).
  const fieldSpans = fieldHolding && literalContainsText === null && fieldPlaceholdersOf(newText).present;
  if (fieldSpans) {
    return {
      kind: 'callCommand',
      body: commandBody(oldText, newText, { fieldHolding: true, fieldSpans: true }),
      meta: Object.freeze({ family: 'text', action: 'rewrite', oldText, newText, fieldHolding: true, fieldSpans: true, bridgeFieldSpansRead: true }),
    };
  }
  return {
    kind: 'callCommand',
    body: fieldHolding ? commandBody(oldText, newText, { fieldHolding: true }) : commandBody(oldText, newText),
    meta: Object.freeze(fieldHolding ? { family: 'text', action: 'rewrite', oldText, newText, fieldHolding: true } : { family: 'text', action: 'rewrite', oldText, newText }),
  };
}

/**
 * GH #422 U5 (the card's own technique probe, LIVE on the prod DS bd27de63: RUN WORKS on a simple field, a complex field and a field-first paragraph; RANGE and the generic dance do NOT): the
 * live primitive for a paragraph that holds a field. The span (the whole paragraph's text, or a `contains` literal) must lie entirely inside ONE direct, non-empty plain run -- that run alone is
 * rewritten (ClearContent + AddText keeps its own run formatting), so no field run is ever touched. A span that crosses a run / field boundary is refused by name with zero mutation (decision:
 * no multi-run split for a field paragraph; the engine's GetText does not carry a field's cached result, so a boundary-crossing span cannot be located exactly). Same rollback discipline as the
 * control paragraph's plain-run primitive: a failed write is restored and re-read, never assumed.
 */
const FIELD_PARAGRAPH_BRANCH = `
  if (true) {
    const fieldRuns = [];
    let fieldConcat = '';
    paragraphEls.forEach(x => {
      if (x.kind !== 'run') return;
      const t = String(x.e.GetText(textOpts) || '');
      fieldRuns.push({ run: x.e, start: fieldConcat.length, end: fieldConcat.length + t.length, text: t });
      fieldConcat += t;
    });
    // GH #422 U5 v2 (code-review finding): run-OWNERSHIP-by-text alone cannot tell a plain run from a field's own internal run when that
    // run's own text happens to be non-empty (a fldSimple's or a complex field's own CACHED RESULT) -- a \`contains\` span landing on exactly that text would otherwise
    // overwrite the field's own displayed value. Classify every direct run by its OWN ToJSON type tag (the SAME walk docx-driver.cjs's inlineTypesOf already uses at the
    // paragraph level, GH #289/#422's own classes: pgNum = a whole fldSimple collapses to ONE run; fldChar / instrText = a complex field's begin/instrText/separate/end
    // markers, each its own run). A fldSimple run is field-owned alone; a complex field's markers bracket a SPAN of runs (first fldChar .. last fldChar, inclusive) that
    // is field-owned even when an in-between run's own tag reads plain -- that in-between run IS the cached result. More than one field-tagged group, or a fldChar count
    // that is not at least two (begin+end), is a shape this round does not resolve -- refused by name, never guessed. Any UNREAD run (ToJSON/parse/walk failure) refuses
    // too: an unobservable run could BE the field, so it is treated as worse-than-plain, never assumed safe.
    const FIELD_RUN_PLAIN_JSON_TYPES = ['paragraph', 'paraPr', 'endRun', 'run', 'textPr'];
    const runFieldTag = e => {
      let raw; try { raw = e.ToJSON(false, false); } catch (_e) { return 'UNREAD'; }
      let o; try { o = typeof raw === 'string' ? JSON.parse(raw) : raw; } catch (_e) { return 'UNREAD'; }
      if (!o || typeof o !== 'object') return 'UNREAD';
      try {
        const seen = new Set();
        const walk = (v, depth) => {
          if (!v || typeof v !== 'object' || depth > 10) return;
          if (typeof v.type === 'string' && !FIELD_RUN_PLAIN_JSON_TYPES.includes(v.type)) seen.add(v.type);
          for (const k of Object.keys(v)) walk(v[k], depth + 1);
        };
        walk(o, 0);
        if (seen.has('pgNum')) return 'pgNum';
        if (seen.has('fldChar')) return 'fldChar';
        if (seen.has('instrText')) return 'instrText';
        return 'plain';
      } catch (_e) { return 'UNREAD'; }
    };
    const fieldTags = fieldRuns.map(s => runFieldTag(s.run));
    if (fieldTags.includes('UNREAD')) return 'rewrite-live-field-paragraph-run-class-unreadable';
    const pgNumIdx = []; const fldCharIdx = [];
    fieldTags.forEach((t, i) => { if (t === 'pgNum') pgNumIdx.push(i); if (t === 'fldChar') fldCharIdx.push(i); });
    const fieldOwnedIdx = new Set();
    if (pgNumIdx.length === 1 && fldCharIdx.length === 0) {
      fieldOwnedIdx.add(pgNumIdx[0]);
    } else if (pgNumIdx.length === 0 && fldCharIdx.length >= 2) {
      const lo = Math.min.apply(null, fldCharIdx);
      const hi = Math.max.apply(null, fldCharIdx);
      for (let i = lo; i <= hi; i += 1) fieldOwnedIdx.add(i);
    } else {
      // zero field-tagged runs found live (contradicts classifyResolvedTarget's own target.inline read at classify time), OR more than one field-shaped group, OR an
      // fldChar count under two (no recognizable begin+end pair) -- never guessed, refused by name.
      return 'rewrite-live-field-paragraph-run-shape-unrecognized';
    }
    const fAt = fieldConcat.indexOf(targetText);
    // (a span occurring twice in the paragraph never gets here: the shared lookup above already refused it, named, as rewrite-live-target-text-ambiguous-within-paragraph)
    if (fAt < 0) return 'rewrite-live-field-paragraph-span-not-found';
    const fEnd = fAt + targetText.length;
    const fOwners = fieldRuns.filter(s => s.start <= fAt && s.end >= fEnd);
    if (fOwners.length !== 1) return 'rewrite-live-field-paragraph-span-not-in-one-run';
    const fOwnerIdx = fieldRuns.indexOf(fOwners[0]);
    if (fieldOwnedIdx.has(fOwnerIdx) || fieldTags[fOwnerIdx] !== 'plain') return 'rewrite-live-field-paragraph-span-in-field-result';
    const fOwner = fOwners[0];
    if (typeof fOwner.run.ClearContent !== 'function' || typeof fOwner.run.AddText !== 'function') return 'rewrite-live-field-paragraph-run-no-clear-or-addtext';
    const fNew = fOwner.text.slice(0, fAt - fOwner.start) + replacement + fOwner.text.slice(fEnd - fOwner.start);
    const fRestore = () => {
      try { fOwner.run.ClearContent(); fOwner.run.AddText(fOwner.text); } catch (_e) { /* the re-read below is the actual proof */ }
      return String(fOwner.run.GetText(textOpts) || '') === fOwner.text;
    };
    let fClear; try { fClear = fOwner.run.ClearContent(); } catch (_e) { fClear = false; }
    if (fClear === false) return 'rewrite-live-field-paragraph-run-clear-failed';
    let fAdd; try { fAdd = fOwner.run.AddText(fNew); } catch (_e) { fAdd = false; }
    if (fAdd !== true) return fRestore() ? 'rewrite-live-field-paragraph-run-addtext-failed-rolled-back' : 'rewrite-field-paragraph-run-rollback-failed';
    if (String(fOwner.run.GetText(textOpts) || '') !== fNew) return fRestore() ? 'rewrite-live-field-paragraph-run-verify-failed-rolled-back' : 'rewrite-field-paragraph-run-rollback-failed';
    return 'ok';
  }`;

/**
 * GH #422 U7: the live primitive for a field paragraph whose new text carries `{{field:N}}` placeholders. The paragraph's complex-field spans are READ through the word /15 Bridge (docx.paragraph.fieldSpans.read/v1:
 * PUBLIC run indexes of every field's begin / separate / end marker, code runs and result runs -- the one thing the public run API cannot tell), never guessed from run text. The text OUTSIDE the fields is the
 * k + 1 GAPS between them: each gap's ONE non-empty plain run is rewritten (ClearContent + AddText keeps its run formatting), so no field run (begin / code / separate / result / end) is ever touched. A gap that
 * holds no run to write into, more than one non-empty run, a non-run element, or would be EMPTIED, a nested field, an unresolved field, a field count that differs from the placeholders, a run-count mismatch
 * between the raw and the public list -- every one refuses by name with zero mutation. A failed write is restored and re-read, never assumed; and after the writes EVERY run's text is re-read against the expected one
 * (a field run that changed in any way rolls the whole thing back).
 */
const FIELD_SPANS_BRANCH = `
  if (true) {
    const phs = []; { const phRe = /\\{\\{field:(\\d+)\\}\\}/g; let m; while ((m = phRe.exec(replacement)) !== null) phs.push({ n: Number(m[1]), at: m.index, end: m.index + m[0].length }); }
    if (phs.length === 0) return 'rewrite-live-field-spans-no-placeholder';
    for (let i = 0; i < phs.length; i += 1) if (phs[i].n !== i) return 'rewrite-live-field-placeholder-sequence';
    const segs = []; { let prev = 0; for (const p of phs) { segs.push(replacement.slice(prev, p.at)); prev = p.end; } segs.push(replacement.slice(prev)); }
    if (segs.some(x => x.indexOf('{{field:') >= 0)) return 'rewrite-live-field-placeholder-sequence';
    if (targetText.indexOf('{{field:') >= 0) return 'rewrite-live-field-placeholder-literal-collision';
    if (innerParagraph) return 'rewrite-live-field-spans-paragraph-index-unresolved';
    let docIndex = -1; let hits = 0;
    { const dn = doc.GetElementsCount(); for (let i = 0; i < dn; i += 1) { const e = doc.GetElement(i); if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && lookupTextOf(e) === targetText) { hits += 1; docIndex = i; } } }
    if (hits !== 1) return 'rewrite-live-field-spans-paragraph-index-unresolved';
    if (typeof __eoGh422FieldSpans !== 'function') return 'rewrite-live-field-spans-bridge-read-failed';
    const spans = __eoGh422FieldSpans(docIndex);
    if (!spans.ok) return { reason: 'rewrite-live-field-spans-bridge-read-failed', detail: String(spans.reason).slice(0, 120) };
    const sv = spans.value;
    if (sv.runCount !== paragraphEls.length) return 'rewrite-live-field-spans-run-count-mismatch';
    if (sv.fields.some(f => typeof f.unresolved === 'string')) return 'rewrite-live-field-spans-field-unresolved';
    if (sv.fields.some(f => f.nestedIn !== null)) return 'rewrite-live-field-spans-nested';
    const fields = sv.fields.slice().sort((a, b) => a.beginRun - b.beginRun);
    if (fields.length !== phs.length) return 'rewrite-live-field-spans-field-count-mismatch';
    const gaps = []; { let from = 0; for (let g = 0; g <= fields.length; g += 1) { const to = g < fields.length ? fields[g].beginRun - 1 : paragraphEls.length - 1; if (to < from - 1) return 'rewrite-live-field-spans-field-unresolved'; gaps.push({ lo: from, hi: to }); if (g < fields.length) from = fields[g].endRun + 1; } }
    const textOfRun = x => String(x.e.GetText(textOpts) || '');
    const plans = [];
    for (let g = 0; g < gaps.length; g += 1) {
      const runsHere = [];
      for (let i = gaps[g].lo; i <= gaps[g].hi; i += 1) { const x = paragraphEls[i]; if (!x || x.kind !== 'run') return 'rewrite-live-field-spans-gap-non-run'; runsHere.push({ idx: i, run: x.e, text: textOfRun(x) }); }
      const nonEmpty = runsHere.filter(r => r.text !== '');
      if (nonEmpty.length > 1) return 'rewrite-live-field-spans-gap-multiple-runs';
      let owner = nonEmpty.length === 1 ? nonEmpty[0] : null;
      if (owner && segs[g] === '') return 'rewrite-live-field-spans-gap-empty-replacement-unsupported';
      if (!owner && segs[g] !== '') { if (runsHere.length === 0) return 'rewrite-live-field-spans-gap-no-plain-run'; if (runsHere.length > 1) return 'rewrite-live-field-spans-gap-multiple-runs'; owner = runsHere[0]; }
      if (owner && (typeof owner.run.ClearContent !== 'function' || typeof owner.run.AddText !== 'function')) return 'rewrite-live-field-spans-run-no-clear-or-addtext';
      plans.push({ g, owner, seg: segs[g] });
    }
    const changed = plans.filter(p => p.owner && p.seg !== p.owner.text);
    const expectedOf = new Map(); paragraphEls.forEach((x, i) => { if (x && x.kind === 'run') expectedOf.set(i, textOfRun(x)); });
    for (const p of changed) expectedOf.set(p.owner.idx, p.seg);
    const done = [];
    const restoreAll = () => { let ok = true; for (const d of done.slice().reverse()) { try { d.owner.run.ClearContent(); if (d.owner.text !== '') d.owner.run.AddText(d.owner.text); } catch (_e) { /* the re-read below is the actual proof */ } if (String(d.owner.run.GetText(textOpts) || '') !== d.owner.text) ok = false; } return ok; };
    for (const p of changed) {
      done.push(p);
      let c; try { c = p.owner.run.ClearContent(); } catch (_e) { c = false; }
      if (c === false) return restoreAll() ? 'rewrite-live-field-spans-run-clear-failed' : 'rewrite-field-spans-rollback-failed';
      let a; try { a = p.owner.run.AddText(p.seg); } catch (_e) { a = false; }
      if (a !== true) return restoreAll() ? 'rewrite-live-field-spans-run-addtext-failed-rolled-back' : 'rewrite-field-spans-rollback-failed';
      if (String(p.owner.run.GetText(textOpts) || '') !== p.seg) return restoreAll() ? 'rewrite-live-field-spans-run-verify-failed-rolled-back' : 'rewrite-field-spans-rollback-failed';
    }
    for (const [i, want] of expectedOf) { if (textOfRun(paragraphEls[i]) !== want) return restoreAll() ? 'rewrite-live-field-spans-verify-failed-rolled-back' : 'rewrite-field-spans-rollback-failed'; }
    return 'ok';
  }`;

function commandBody(targetText, replacement, opts) {
  const fieldHolding = !!(opts && opts.fieldHolding === true);
  const fieldSpans = fieldHolding && !!(opts && opts.fieldSpans === true);
  return `
try {
  const targetText = ${JSON.stringify(targetText)};
  const replacement = ${JSON.stringify(replacement)};
  const textOpts = { Numbering: false, NewLineSeparator: '\\n' };
  const doc = Api.GetDocument();
  if (!doc || !targetText) return 'rewrite-live-no-document-or-empty-target';
${EXACT_PARAGRAPH_LOOKUP}
  // GH #491 U2: a paragraph INSIDE a block-level content control is not a top-level element -- the shared lookup above never sees it. When the top-level lookup finds nothing (or only a substring
  // match, never the exact text), the paragraphs of every block control are searched for the ONE exact match (GH #491 U1 LIVE: GetContent().GetElement(i) gives the real paragraph, and the range
  // mechanism below works on it). Local to this body -- the shared macro every other family uses is untouched.
  const innerBlockSdtParagraphOf = t => {
    if (!t) return null;
    const hits = [];
    const dn = doc.GetElementsCount();
    for (let i = 0; i < dn; i += 1) {
      const e = doc.GetElement(i);
      if (!e || typeof e.GetClassType !== 'function' || e.GetClassType() !== 'blockLvlSdt' || typeof e.GetContent !== 'function') continue;
      const content = e.GetContent();
      const cn = content ? content.GetElementsCount() : 0;
      for (let j = 0; j < cn; j += 1) {
        const p = content.GetElement(j);
        if (p && typeof p.GetClassType === 'function' && p.GetClassType() === 'paragraph' && lookupTextOf(p) === t) hits.push(p);
      }
    }
    return hits.length === 1 ? hits[0] : null;
  };
  const topParagraph = exactParagraphOf(targetText);
  const innerParagraph = (!topParagraph || lookupTextOf(topParagraph) !== targetText) ? innerBlockSdtParagraphOf(targetText) : null;
  const paragraph = innerParagraph || topParagraph;
  if (!paragraph || typeof paragraph.GetRange !== 'function') {
    // r25 (a LIVE finding): a contains:true selector hands this function the LITERAL
    // substring as targetText (lower()'s own comment, above, explains why) -- exactParagraphOf's
    // own fallback (EXACT_PARAGRAPH_LOOKUP's unitOf, already in scope) already tries a CONTAINS
    // search once no whole-paragraph match exists, but it collapses "genuinely absent
    // everywhere" and "found, but ambiguous" (twice in ONE paragraph, the SAME plainAmbiguous
    // shape text.cjs's own later plain-run logic separately detects and names) into the SAME
    // null, hence the SAME generic reason here. A small, LOCAL re-check -- never touching the
    // shared macro every other family using EXACT_PARAGRAPH_LOOKUP also relies on -- names the
    // within-one-paragraph-duplicate case specifically, since that is the exact shape this
    // round's own certainty-axis test (the span appearing twice before a control) exercises.
    let ambiguousWithinOneParagraph = false;
    const docElCount = doc.GetElementsCount();
    for (let i = 0; i < docElCount && !ambiguousWithinOneParagraph; i += 1) {
      const e = doc.GetElement(i);
      if (!e || typeof e.GetClassType !== 'function' || e.GetClassType() !== 'paragraph') continue;
      const s = lookupTextOf(e);
      const at = s.indexOf(targetText);
      if (at >= 0 && s.indexOf(targetText, at + targetText.length) !== -1) ambiguousWithinOneParagraph = true;
    }
    return ambiguousWithinOneParagraph ? 'rewrite-live-target-text-ambiguous-within-paragraph' : 'rewrite-live-paragraph-not-found';
  }
  // GH #420 U2 round 15 (the round's own design decision): a paragraph whose SOLE content is
  // exactly one rich-text inline content control, with exactly one non-empty run, not
  // content-locked, takes a SEPARATE, control-PRESERVING primitive (ClearContent+AddText on the
  // control's own run -- the SAME measured mechanism GH #289's header/footer family and GH #433's
  // XLSX shape-text-replace family already use for a formatting-preserving in-place run edit;
  // 'run bold / font / size, paragraph style and alignment kept', per GH289's own decision doc),
  // never the destructive search/insert/delete dance below, which is what silently DELETED the
  // control in the first place (this card's own confirmed production bug, round 5-12).
  //
  // classifyResolvedTarget's own pre-dispatch narrowing (text.cjs, above) is a CONSERVATIVE
  // snapshot filter -- it only ever decides whether dispatch is ATTEMPTED. THIS live check is the
  // actual, authoritative, final gate: a snapshot false-positive there (e.g. the control's own
  // text is only PART of this paragraph, or it carries more than one formatted run) still never
  // reaches a mutating call -- every shape this check does not recognise refuses here, named,
  // with zero mutation, exactly like the hyperlink/rollback refusals elsewhere in this body.
  // GH #420 U2 round 16 (the round's own design decision): generalized from round 15's "exactly
  // one control, and it IS the whole paragraph" -- now searches EVERY inline control in the
  // paragraph for the ONE whose OWN live text equals targetText exactly, regardless of what
  // else (other plain text, other controls) shares the paragraph. If none match, this is NOT
  // necessarily a defect: it falls through to the generic dance below UNCHANGED, which may
  // correctly rewrite a PLAIN-text span elsewhere in this SAME paragraph while every control in
  // it is never touched -- MEASURED, not assumed, by the live harness, not guessed here.
  // r25 (a LIVE finding, round r24's own follow-up): every GetElement() call on the paragraph
  // returns a FRESH wrapper object on the real engine -- a LATER elementsOf(paragraph) call's
  // own entries are never strictly equal to the entries THIS call returned for the SAME
  // underlying element, so an object-identity comparison between two SEPARATE calls' entries
  // (what this code used to do) always fails. ONE snapshot, taken here before any mutation
  // happens on this paragraph (the two branches that DO mutate, directly below and the plain-run
  // case (b) further down, both return immediately on their own path -- neither falls through to
  // the whole-paragraph-split code with a stale snapshot), reused for every later lookup against
  // THESE elements (plainSpans, controlIdx, further down) -- and even within this ONE snapshot,
  // those lookups decide by ARRAY POSITION (a plain number), never by comparing wrapper objects
  // again, so nothing downstream depends on object identity being stable at all.
  const paragraphEls = elementsOf(paragraph);
${fieldHolding ? (fieldSpans ? FIELD_SPANS_BRANCH : FIELD_PARAGRAPH_BRANCH) : ''}
  const controlsHere = paragraphEls.filter(x => x.kind === 'inlineLvlSdt');
  if (controlsHere.length > 0) {
    const controlTextOf = control => {
      try { const r = typeof control.GetRange === 'function' ? control.GetRange() : null; return r ? String(r.GetText(textOpts) || '') : null; }
      catch (_e) { return null; }
    };
    const matchingControls = controlsHere.filter(x => controlTextOf(x.e) === targetText);
    // two or more controls in this paragraph happen to carry the EXACT same text -- ambiguous
    // which one the caller means; refused by name rather than guessed (the SAME reason round 15
    // used for "more than one control in the paragraph", generalized to "more than one MATCH").
    if (matchingControls.length > 1) return 'rewrite-live-control-paragraph-multiple-controls';
    if (matchingControls.length === 1) {
      const control = matchingControls[0].e;
      // Type probe reuses the SAME three measured, side-effect-ful getters
      // docx-content-controls-read.cjs already uses (IsCheckBoxChecked/IsDropDownList/GetDate) --
      // nothing new, never guessed from the visible text.
      let controlType = 'richText';
      try { if (typeof control.IsCheckBoxChecked === 'function' && (control.IsCheckBoxChecked() === true || control.IsCheckBoxChecked() === false)) controlType = 'checkbox'; } catch (_e) { /* not a checkbox */ }
      try { if (controlType === 'richText' && typeof control.IsDropDownList === 'function' && control.IsDropDownList() === true) controlType = 'dropdown'; } catch (_e) { /* not a dropdown */ }
      try { if (controlType === 'richText' && typeof control.GetDate === 'function' && control.GetDate()) controlType = 'date'; } catch (_e) { /* not a date picker */ }
      if (controlType !== 'richText') return 'rewrite-live-control-typed-unsupported';
      let lock = null;
      try { lock = typeof control.GetLock === 'function' ? control.GetLock() : null; } catch (_e) { lock = 'unreadable'; }
      if (lock === 'sdtContentLocked' || lock === 'contentLocked') return 'rewrite-live-control-content-locked';
      const nonEmptyRuns = elementsOf(control).filter(x => x.kind === 'run' && String(x.e.GetText(textOpts) || '') !== '');
      if (nonEmptyRuns.length === 0) return 'rewrite-live-control-run-shape-unsupported';
      if (!replacement) return 'rewrite-live-control-empty-replacement-unsupported';
      if (nonEmptyRuns.some(x => typeof x.e.ClearContent !== 'function' || typeof x.e.AddText !== 'function')) return 'rewrite-live-control-run-no-clear-or-addtext';
      // GH #420 U2 round 16: a control with MORE THAN ONE non-empty run collapses to the FIRST
      // one -- the SAME "a property the source runs disagree on falls back to the first source
      // run's own value" convention derivedExpectation() already uses for a plain multi-run
      // paragraph rewrite elsewhere in this file, applied here to the TEXT itself: the new text
      // goes into the first run (keeping ITS OWN rPr untouched), every OTHER non-empty run is
      // cleared to empty (never removed as an element -- RemoveElement risks a reindexing
      // complexity this primitive does not need; an emptied run is the SAME benign shape this
      // card's own normalization discussion elsewhere already documents).
      const runs = nonEmptyRuns.map(x => x.e);
      const originalTexts = runs.map(r => String(r.GetText(textOpts) || ''));
      const first = runs[0];
      // GH #420 U2 round 15/16: rollback uses the SAME primitive, in reverse -- clear EVERY
      // touched run and re-add its OWN ORIGINAL text, then re-read to PROVE it landed, never
      // assumed. If the rollback's own re-read does not confirm the original text, that is named
      // and never silent (rewrite-control-rollback-failed) -- the "...-rolled-back" reasons
      // below are the ONLY outcomes where the re-read DID confirm the rollback worked.
      const restoreOld = () => {
        try {
          first.ClearContent(); first.AddText(originalTexts[0]);
          for (let i = 1; i < runs.length; i += 1) { runs[i].ClearContent(); runs[i].AddText(originalTexts[i]); }
        } catch (_e) { /* best-effort; the re-read below is the actual proof */ }
      };
      let clearOk;
      try { clearOk = first.ClearContent(); } catch (_e) { clearOk = false; }
      if (clearOk === false) return 'rewrite-live-control-clear-failed';
      let addOk;
      try { addOk = first.AddText(replacement); } catch (_e) { addOk = false; }
      if (addOk !== true) {
        restoreOld();
        return controlTextOf(control) === targetText ? 'rewrite-live-control-addtext-failed-rolled-back' : 'rewrite-control-rollback-failed';
      }
      let othersClearOk = true;
      for (let i = 1; i < runs.length; i += 1) {
        let ok2; try { ok2 = runs[i].ClearContent(); } catch (_e) { ok2 = false; }
        if (ok2 === false) { othersClearOk = false; break; }
      }
      if (!othersClearOk) {
        restoreOld();
        return controlTextOf(control) === targetText ? 'rewrite-live-control-secondary-run-clear-failed-rolled-back' : 'rewrite-control-rollback-failed';
      }
      if (controlTextOf(control) !== replacement) {
        restoreOld();
        return controlTextOf(control) === targetText ? 'rewrite-live-control-verify-failed-rolled-back' : 'rewrite-control-rollback-failed';
      }
      return 'ok';
    }
    // GH #420 U2 round 17 (the round's own live finding): round 16's plain fallthrough for
    // "zero controls match" was a measurement-first choice, left to the live harness to decide --
    // it decided. The generic dance below is NOT reliable for a paragraph that also holds a
    // control (LIVE: a plain-text-plus-field paragraph returned a dispatched-but-unproven
    // outcome, the SAME class of risk the hyperlink range-shift finding already names: an
    // element with its own range-position bookkeeping that the flat GetText() offset arithmetic
    // does not account for). Two DEDICATED, run-level primitives replace the fallthrough -- never
    // touching paragraph.GetRange(absoluteOffset, ...) for a control-bearing paragraph again:
    //
    // (b) the target is a PLAIN-TEXT span, found in the paragraph's OWN direct runs only (a
    //     control's inner runs are never direct children of the paragraph -- elementsOf(paragraph)
    //     cannot see them, by construction, the SAME property the control branch above already
    //     relies on). Entirely within ONE run: ClearContent+AddText the combined
    //     prefix+replacement+suffix into THAT run alone, never touching the control.
    // (c) the target is the WHOLE paragraph's own text (plain text AND the control's text
    //     together) -- splittable only when there is exactly ONE control, the control's own text
    //     appears in the replacement text exactly once (so the field's own content is meant to survive
    //     unchanged), and at most one plain run sits on each side of the control (a second run on
    //     either side would need its own multi-run collapse decision this round does not make --
    //     named refusal instead of a guess).
    //
    // Neither primitive is reachable unless matchingControls.length is 0 (a literal control
    // match always wins, unambiguously, above). If NEITHER resolves, this paragraph's shape is
    // refused by name -- never silently handed to the old dance, which round 16 already proved
    // uncertain for this element mix.
    // r25: the SAME single snapshot (paragraphEls, above) -- never a second elementsOf(paragraph)
    // call. Each plain run's OWN paragraphIndex (its position within paragraphEls, via forEach's
    // own iteration index -- never an object-identity lookup) is kept alongside it, so
    // beforeRuns/afterRuns below (further down) can decide by comparing plain NUMBERS against
    // controlIdx, never by searching for a wrapper object match again.
    const plainSpans = [];
    let plainConcat = '';
    paragraphEls.forEach((x, paragraphIndex) => {
      if (x.kind !== 'run') return;
      const t = String(x.e.GetText(textOpts) || '');
      plainSpans.push({ run: x.e, paragraphIndex, start: plainConcat.length, end: plainConcat.length + t.length, text: t });
      plainConcat += t;
    });
    const replaceRunText = (run, newFullText) => {
      let clearOk; try { clearOk = run.ClearContent(); } catch (_e) { clearOk = false; }
      if (clearOk === false) return 'clear-failed';
      let addOk; try { addOk = run.AddText(newFullText); } catch (_e) { addOk = false; }
      if (addOk !== true) return 'addtext-failed';
      if (String(run.GetText(textOpts) || '') !== newFullText) return 'verify-failed';
      return 'ok';
    };
    const restoreRunText = (run, oldFullText) => {
      try { run.ClearContent(); run.AddText(oldFullText); } catch (_e) { /* the re-read below is the actual proof */ }
      return String(run.GetText(textOpts) || '') === oldFullText;
    };
    const plainAt = plainConcat.indexOf(targetText);
    const plainAmbiguous = plainAt >= 0 && plainConcat.indexOf(targetText, plainAt + targetText.length) !== -1;
    if (plainAt >= 0 && !plainAmbiguous && targetText !== '') {
      const plainEndAt = plainAt + targetText.length;
      const owner = plainSpans.find(s => s.start <= plainAt && s.end >= plainEndAt);
      if (owner) {
        if (typeof owner.run.ClearContent !== 'function' || typeof owner.run.AddText !== 'function') return 'rewrite-live-plain-run-no-clear-or-addtext';
        const localPrefix = owner.text.slice(0, plainAt - owner.start);
        const localSuffix = owner.text.slice(plainEndAt - owner.start);
        const newFull = localPrefix + replacement + localSuffix;
        const outcome = replaceRunText(owner.run, newFull);
        if (outcome === 'ok') return 'ok';
        if (outcome === 'addtext-failed') {
          return restoreRunText(owner.run, owner.text) ? 'rewrite-live-plain-run-addtext-failed-rolled-back' : 'rewrite-plain-run-rollback-failed';
        }
        if (outcome === 'clear-failed') return 'rewrite-live-plain-run-clear-failed';
        // outcome === 'verify-failed': ClearContent+AddText both reported success but the re-read
        // disagrees -- a write was attempted, so this is rolled back, not a no-write reason.
        return restoreRunText(owner.run, owner.text) ? 'rewrite-live-plain-run-verify-failed-rolled-back' : 'rewrite-plain-run-rollback-failed';
      }
      // the match spans more than one plain run (or sits across the control's own position) --
      // not attempted as a guess; falls through to the whole-paragraph check below, then refuses.
    }
    // r22 DIAG2 LIVE (an owner-authorized core decision's own follow-up finding): the engine's
    // paragraph.GetText() carries the paragraph mark as a trailing \\r\\n (the SAME artifact
    // GH #307 named for an "empty" paragraph), while targetText is the node-side, already
    // normalized whole-paragraph text -- a raw strict-equality compare against it never matches,
    // even when this IS the target paragraph. lookupTextOf (EXACT_PARAGRAPH_LOOKUP, already in
    // scope above) strips exactly that trailing break; reused here rather than a second,
    // independently-written stripper, since every sibling family with the SAME whole-paragraph
    // GetText comparison (section-break-insert.cjs, shape-insert.cjs, table-insert.cjs,
    // image-insert.cjs, chart-insert.cjs) already strips it the same way.
    const paragraphFullText = lookupTextOf(paragraph);
    if (targetText === paragraphFullText && controlsHere.length === 1) {
      const control = controlsHere[0].e;
      const controlText = controlTextOf(control);
      // r25 (a LIVE finding, round r24's own follow-up -- the no-anchor-run regression this round
      // traced and fixed): controlIdx is the control's own POSITION in paragraphEls, found by
      // KIND, never by comparing it against a wrapper object fetched some other way (a second
      // elementsOf(paragraph) call would have handed back instances a strict-equality check
      // against control could never match on the real engine -- exactly the defect this fix
      // removes). beforeRuns/afterRuns
      // then decide by comparing each plain span's own paragraphIndex (a plain number, set when
      // plainSpans was built, above) against controlIdx -- position, never object identity.
      const controlIdx = paragraphEls.findIndex(x => x.kind === 'inlineLvlSdt');
      const beforeRuns = plainSpans.filter(s => s.paragraphIndex < controlIdx);
      const afterRuns = plainSpans.filter(s => s.paragraphIndex > controlIdx);
      if (typeof controlText === 'string' && controlText !== '' && beforeRuns.length <= 1 && afterRuns.length <= 1) {
        const cAt = replacement.indexOf(controlText);
        const cAmbiguous = cAt >= 0 && replacement.indexOf(controlText, cAt + controlText.length) !== -1;
        if (cAt >= 0 && !cAmbiguous) {
          const newPrefix = replacement.slice(0, cAt);
          const newSuffix = replacement.slice(cAt + controlText.length);
          const prefixRun0 = beforeRuns[0] ? beforeRuns[0].run : null;
          const suffixRun0 = afterRuns[0] ? afterRuns[0].run : null;
          // r24 (a LIVE finding, round r23's own follow-up): a control at the paragraph's edge
          // (e.g. nothing AFTER it) has NO run at all on that side -- this is not, by itself, a
          // refusal. When the replacement's own portion for the missing side is EMPTY, there is
          // simply nothing to write there (the write blocks below never run for that side at all).
          // Only when the replacement DOES need text there is a NEW run created -- cloning the
          // OTHER, EXISTING anchor run's own text properties (Api.CreateRun/AddElement, the SAME
          // measured mechanism image-insert.cjs/table-insert.cjs/table.cjs already use for an
          // inserted run, never a guessed/default format). If NEITHER side has an existing run to
          // clone from, there is no formatting reference at all -- refused by name, as before.
          const cloneTextPrOf = run => { try { return run && typeof run.GetRange === 'function' ? run.GetRange().GetTextPr() : null; } catch (_e) { return null; } };
          const createAnchorRun = (insertAt, formatFrom) => {
            if (typeof Api.CreateRun !== 'function' || typeof paragraph.AddElement !== 'function') return { reason: 'rewrite-live-whole-paragraph-split-create-run-unsupported' };
            let run; try { run = Api.CreateRun(); } catch (_e) { run = null; }
            // CreateRun() itself failing/throwing is still strictly PRE-mutation: no engine call
            // that could have touched the document has run yet.
            if (!run || typeof run.AddText !== 'function' || typeof run.ClearContent !== 'function') return { reason: 'rewrite-live-whole-paragraph-split-create-run-failed' };
            const pr = cloneTextPrOf(formatFrom);
            if (pr && typeof run.SetTextPr === 'function') { try { run.SetTextPr(pr); } catch (_e) { /* best-effort; the write+verify below is the actual proof of the run itself */ } }
            // AddElement() is ITSELF the first mutating engine call on this path -- a thrown
            // exception here is the SAME class as ClearContent/AddText throwing elsewhere in this
            // file: it does not prove nothing landed, so this gets its OWN, DIFFERENT reason,
            // deliberately excluded from REWRITE_NO_WRITE_REASONS (caught by the dedicated test
            // in test/static/docx-driver-rewrite-named-reason-vm.test.cjs).
            try { paragraph.AddElement(run, insertAt); } catch (_e) { return { reason: 'rewrite-live-whole-paragraph-split-create-run-insert-failed' }; }
            return { run };
          };
          let prefixRun = prefixRun0;
          let suffixRun = suffixRun0;
          let prefixCreated = false;
          let suffixCreated = false;
          // r25: the index EACH created run was inserted AT -- tracked directly from the call
          // that made it, never re-found afterward by searching elementsOf(paragraph) for a
          // strictly-equal object match (the SAME identity mismatch this round's own LIVE finding
          // traced controlIdx/beforeRuns/afterRuns to, above). This script runs synchronously with
          // no other writer touching this paragraph between insertion and removal, so a tracked
          // index stays valid until a rollback (below) removes it, at most once -- see rollbackSplit's
          // own comment for why prefixCreated/suffixCreated are never both true in one call.
          let prefixInsertedAt = null;
          let suffixInsertedAt = null;
          if (newPrefix !== '' && !prefixRun) {
            if (!suffixRun0) return 'rewrite-live-whole-paragraph-split-no-anchor-run';
            const created = createAnchorRun(controlIdx, suffixRun0);
            if (created.reason) return created.reason;
            prefixRun = created.run;
            prefixCreated = true;
            prefixInsertedAt = controlIdx;
          }
          if (newSuffix !== '' && !suffixRun) {
            if (!prefixRun0) return 'rewrite-live-whole-paragraph-split-no-anchor-run';
            // controlIdx shifts by one if a prefix run was just inserted ahead of the control.
            const insertAt = controlIdx + (prefixCreated ? 2 : 1);
            const created = createAnchorRun(insertAt, prefixRun0);
            if (created.reason) return created.reason;
            suffixRun = created.run;
            suffixCreated = true;
            suffixInsertedAt = insertAt;
          }
          const prefixOld = beforeRuns[0] ? beforeRuns[0].text : '';
          const suffixOld = afterRuns[0] ? afterRuns[0].text : '';
          let prefixDone = false;
          let suffixDone = false;
          const removeCreatedRunAt = insertedAt => {
            try { paragraph.RemoveElement(insertedAt); } catch (_e) { return false; }
            return true;
          };
          // r25: prefixCreated and suffixCreated can never BOTH be true -- creating a run on one
          // side requires the OTHER side's ORIGINAL run as its own format source (createAnchorRun's
          // formatFrom argument above), which means that other side was never missing to begin
          // with, so ITS OWN creation branch never triggers. No index-shift-on-double-removal case
          // exists to handle; removeCreatedRunAt is always called at most once per rollback.
          //
          // r25 (a SECOND defect, found writing this round's own offline rollback test -- no
          // pre-existing test ever forced a write to fail AFTER a run was created): a CREATED run
          // must be removed on EVERY rollback, independent of whether its OWN write was ever
          // reached or succeeded (Done) -- it was inserted purely for this operation, and the
          // operation is being undone either way. The OLD shape (remove only when BOTH xDone AND
          // xCreated held) skipped the removal whenever the created run's own write failed or was
          // never attempted (e.g. the OTHER side's write failed first) -- xDone only ever means
          // "restore-worthy" for a PRE-EXISTING run (gates restoreRunText, which must never run on
          // an untouched run); for a created one, xCreated alone is the correct, sufficient gate.
          const rollbackSplit = () => {
            let ok = true;
            if (prefixCreated) { if (!removeCreatedRunAt(prefixInsertedAt)) ok = false; }
            else if (prefixDone && !restoreRunText(prefixRun, prefixOld)) ok = false;
            if (suffixCreated) { if (!removeCreatedRunAt(suffixInsertedAt)) ok = false; }
            else if (suffixDone && !restoreRunText(suffixRun, suffixOld)) ok = false;
            return ok;
          };
          if (prefixRun) {
            const r1 = replaceRunText(prefixRun, newPrefix);
            // ClearContent() IS the mutating call, the SAME reasoning that excludes
            // rewrite-live-control-clear-failed above from REWRITE_NO_WRITE_REASONS: a false
            // return does not prove nothing landed, so this is never a no-write reason, even
            // though nothing else in this split was touched yet.
            if (r1 === 'clear-failed') return 'rewrite-live-whole-paragraph-split-prefix-clear-failed';
            if (r1 !== 'ok') return rollbackSplit() ? 'rewrite-live-whole-paragraph-split-prefix-failed-rolled-back' : 'rewrite-whole-paragraph-split-rollback-failed';
            prefixDone = true;
          }
          if (suffixRun) {
            const r2 = replaceRunText(suffixRun, newSuffix);
            if (r2 === 'clear-failed') {
              return rollbackSplit() ? 'rewrite-live-whole-paragraph-split-suffix-clear-failed-rolled-back' : 'rewrite-whole-paragraph-split-rollback-failed';
            }
            if (r2 !== 'ok') return rollbackSplit() ? 'rewrite-live-whole-paragraph-split-suffix-failed-rolled-back' : 'rewrite-whole-paragraph-split-rollback-failed';
            suffixDone = true;
          }
          return 'ok';
        }
      }
    }
    return 'rewrite-live-control-paragraph-unresolved-target';
  }
  const range = innerParagraph ? rangeAt(paragraph, 0, targetText, false) : unitRangeOf(targetText);
  if (!range || String(range.GetText(textOpts) || '') !== targetText) return 'rewrite-live-range-text-mismatch';
  // a rewrite over a hyperlink's text deletes the link (measured LIVE, docs/evidence/paragraph-lookup-hyperlink-shift-probe-20261030.json W2):
  // not decided, so a paragraph holding one is not rewritten -- refused before any insert, as before the lookup mapped link positions
  if (holdsHyperlink(paragraph)) return 'rewrite-live-hyperlink-refused';
  if (typeof paragraph.GetClassType === 'function' && paragraph.GetClassType() !== 'paragraph') return 'rewrite-live-not-paragraph';
  const paragraphText = String(paragraph.GetText(textOpts) || '');
  const targetOffset = paragraphText.indexOf(targetText);
  if (targetOffset < 0 || paragraphText.indexOf(targetText, targetOffset + targetText.length) !== -1) return 'rewrite-live-paragraph-text-not-unique';
  // GH #359 (2/2): plainRunPadBudget comes from EXACT_PARAGRAPH_LOOKUP above -- the same run-boundary
  // widening unitRangeOf uses at the top of this body. A single-run paragraph keeps the original
  // [-1, 0, +1] window unchanged; a multi-run one widens past +1 as the measured run count demands.
  // GH #420 (LIVE finding, round 5): this helper has the SAME structural weakness
  // unitRangeOf had -- a control-only paragraph (no run anchor) never matches any pad here either,
  // so the post-insert re-verification (inserted/rollback/freshOld below) would fail even after
  // unitRangeOf's own inline-SDT fallback let the INITIAL check through. Falls back to the SAME
  // inlineSdtContentRangeOf (already in scope from EXACT_PARAGRAPH_LOOKUP above), never a second,
  // re-derived lookup.
  const exactRange = (p, start, text) => {
    const baseEnd = start + text.length;
    const maxPad = plainRunPadBudget(p);
    for (let pad = -1; pad <= maxPad + 1; pad += 1) {
      const end = baseEnd + pad;
      if (end < start) continue;
      try { const c = p.GetRange(start, end); if (c && String(c.GetText(textOpts) || '') === text) return c; } catch (_) {}
    }
    return inlineSdtContentRangeOf(p, text);
  };
  if (!replacement) { range.Delete(); return 'ok'; }
  const oldTextPr = range.GetTextPr();
  if (range.AddText(replacement, 'before') !== true) return 'rewrite-live-addtext-failed';
  const rollback = () => { try { const r = exactRange(paragraph, targetOffset, replacement); if (r) r.Delete(); } catch (_) {} };
  const inserted = exactRange(paragraph, targetOffset, replacement);
  if (!inserted) { rollback(); return 'rewrite-live-rollback-insert-not-found'; }
  if (oldTextPr) {
    if (typeof inserted.SetTextPr !== 'function' || inserted.SetTextPr(oldTextPr) == null) { rollback(); return 'rewrite-live-rollback-settextpr-failed'; }
  }
  if (String(inserted.GetText(textOpts) || '') !== replacement) { rollback(); return 'rewrite-live-rollback-inserted-text-mismatch'; }
  const afterInsert = String(paragraph.GetText(textOpts) || '');
  // GH #228: the old text stands at a KNOWN offset after the insert -- check it THERE (a search would also find the old text inside a replacement that contains it)
  const oldOffset = targetOffset + replacement.length;
  if (afterInsert.slice(targetOffset, oldOffset) !== replacement || afterInsert.slice(oldOffset, oldOffset + targetText.length) !== targetText) { rollback(); return 'rewrite-live-rollback-after-insert-mismatch'; }
  const freshOld = exactRange(paragraph, oldOffset, targetText);
  if (!freshOld || String(freshOld.GetText(textOpts) || '') !== targetText) { rollback(); return 'rewrite-live-rollback-old-text-not-found'; }
  if (freshOld.Delete() !== true) { rollback(); return 'rewrite-live-rollback-delete-failed'; }
  return 'ok';
} catch (_) { return 'rewrite-live-exception'; }
`;
}

/**
 * GH #307: the `emptyDocument` command. The precondition (exactly one element, a paragraph, trimmed
 * text empty) is checked INSIDE the command too -- defense in depth, the same discipline
 * REWRITE_SELECTOR's rewriteSelectorBranch uses at the schema layer: the resolver proved it against
 * a FRESH pre-dispatch observation, but the live document may have moved by the time this body
 * actually runs, so the command refuses to write rather than trust a stale proof. A blank
 * replacement is refused too -- there is no "old text" to delete here, so an empty replacement is
 * not a meaningful operation (unlike `commandBody`, where it deletes the target).
 */
function emptyDocumentCommandBody(replacement) {
  return `
try {
  const replacement = ${JSON.stringify(replacement)};
  if (!replacement) return;
  const doc = Api.GetDocument();
  if (!doc || doc.GetElementsCount() !== 1) return;
  const paragraph = doc.GetElement(0);
  if (!paragraph || typeof paragraph.GetClassType !== 'function' || paragraph.GetClassType() !== 'paragraph') return;
  const textOpts = { Numbering: false };
  const text = String(typeof paragraph.GetText === 'function' ? paragraph.GetText(textOpts) : '');
  if (text.trim() !== '') return;
  if (typeof paragraph.AddText !== 'function') return;
  paragraph.AddText(replacement);
} catch (_) {}
`;
}

/**
 * Pre-dispatch refusal: without a readable property baseline the preservation requirement cannot
 * be proven afterwards, so the write is refused BEFORE dispatch (source BE:47, same rule).
 *
 * GH #307: `emptyDocument` is EXEMPT -- its target carries no run by construction (an empty
 * paragraph has nothing to read a baseline FROM), so an unreadable baseline here is the EXPECTED
 * shape, not a suspicious one. Requiring `target.props` for this branch would refuse every write
 * this selector could ever make.
 */
function preDispatchCheck(op, target) {
  if (op.selector && op.selector.emptyDocument === true) return { ok: true };
  // GH #479 U2: a tracked dispatch (resolve()'s own `__trackedDelegate` tag -- see its header
  // comment for why `primary`/track-mode cannot be read here directly) never copies the OLD
  // run's own formatting explicitly (track-replace.cjs's own header comment: the inserted run
  // AMBIENTLY inherits it) -- `target.props` is never read for this path, so its absence must
  // not refuse a dispatch that never needed it.
  if (target && target.__trackedDelegate === true) {
    return typeof target.text === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'rewrite-tracked-target-unresolved' };
  }
  if (!target.props) return { ok: false, dispatched: false, detail: 'rewrite-property-baseline-unreadable' };
  return { ok: true };
}

/** GH #425 U2: `countExact` (flat `primary.blocks` search) cannot see a list item's own text at
 * all -- its containing `{kind:'list'}` block's blockText is the JOINED text of every item, never
 * one item's. `textUnits()` (paragraph/heading units built the SAME way blocks already give them,
 * PLUS the flattened list_item units) counts correctly for both kinds uniformly. */
const countTextUnitOccurrences = (primary, text) => textUnits(primary).filter(u => norm(u.text) === norm(text)).length;

/** L1: the fresh LIVE terminal state. Dispatch success is never enough.
 *
 * GH #425 U2: when the BEFORE target is a list item, presence/absence is counted via
 * `textUnits()` (see countTextUnitOccurrences above), not the blind-to-list-items `countExact`,
 * and the item's OWN numPr (numId + level) is additionally required to survive -- the ONE
 * property a text-only rewrite could silently disturb that a text-presence check alone would
 * never catch (numPr lives on the paragraph object, not any run/range, but this call site, not
 * L3/verifyPreservation, is the one this card's own U1 LIVE finding named for it). */
function verifyPrimitive(op, before, after) {
  // GH #479 U2: a track-mode-on dispatch went through `track-replace.cjs`'s OWN mechanism
  // (classifyUnderTrackMode/lower, above) -- its own L1/L3 proof (a NEW pending deletion carrying
  // the OLD full text + a NEW pending insertion carrying `op.text`, both paragraph-bound) is the
  // correct postcondition here, never the plain-text/run-property proof below (that proof is
  // for an UNTRACKED rewrite; this op never dispatched as one). `before.primary` is read, not
  // `after.primary` -- the SAME "decide the shape from the PRE-dispatch state" discipline
  // `classify()` itself uses (track mode is not toggled mid-task).
  if (before && isTrackModeOn(before.primary)) {
    const targetText = resolvedTargetTextForTrackMode(before.primary, op);
    if (targetText === null) return { ok: false, evidence: { reason: 'rewrite-tracked-target-unresolved' } };
    return trackReplace.verifyPrimitive(buildTrackedDelegateOp(targetText, op), before, after);
  }
  const target = before ? resolveTargetWithListItemFallback(before.primary, op.selector) : null;
  const oldText = target ? target.text : null;
  // GH #420 U2 round 15/16 (the round's own design decision): a control-preserving rewrite's own
  // terminal proof is keyed by the control's TAG, not a flat text search -- the tag (not the
  // paragraph's text) is the identity that survives this write, since the paragraph's text IS
  // the change. `preservableControlRowFor` is re-run on the SAME BEFORE snapshot
  // classifyResolvedTarget used (never guessed, never re-derived on `after`) to name which
  // control this rewrite targeted. round 16: matched by `op.selector.text` (the control's OWN
  // old text), not the paragraph's -- the two differ whenever the control shares its paragraph
  // with other content.
  const hasLiteralSelectorText = !!(op.selector && typeof op.selector.text === 'string');
  const preservableRow = oldText !== null && before && hasLiteralSelectorText ? preservableControlRowFor(before.primary, oldText, op.selector.text) : null;
  if (preservableRow) {
    const afterControls = (after && after.primary && after.primary.document && Array.isArray(after.primary.document.contentControls)) ? after.primary.document.contentControls : [];
    const afterRow = afterControls.find(r => r && r.tag === preservableRow.tag);
    // round 16: the control's OWN new text (`afterRow.text`), never the paragraph's -- the
    // paragraph's own text may carry OTHER, untouched content around the control.
    const ok = !!afterRow && typeof op.text === 'string' && norm(afterRow.text) === norm(op.text);
    // core (mutationCertainty): `unchanged` -- the control's OWN text, read fresh in AFTER, still
    // equals what it was BEFORE (`op.selector.text`, the control's own old text used to find it)
    // -- the generic, family-agnostic signal a dispatch-proven-no-write check needs; see
    // core/execution/uncertainty.cjs's own header comment for why this is never derived from `ok`
    // alone (a FAIL here can also mean the write landed WRONG, not that nothing moved).
    // review (live, pre-LIVE): the control's own text alone is NOT ENOUGH -- the control can stay
    // untouched while plain text elsewhere in its HOST paragraph is corrupted by the same failed
    // dispatch. `row.paragraph` (round 15/16's own field) carries the whole host paragraph's text
    // on BOTH the before row (`preservableRow`) and the after row (`afterRow`); requiring that pair
    // to match too is what distinguishes "truly nothing moved" from "the control survived, but its
    // paragraph did not".
    const hostParagraphUnchanged = typeof preservableRow.paragraph === 'string' && typeof afterRow?.paragraph === 'string'
      && norm(afterRow.paragraph) === norm(preservableRow.paragraph);
    const unchanged = !!afterRow && norm(afterRow.text) === norm(op.selector.text) && hostParagraphUnchanged;
    return { ok, evidence: { tag: preservableRow.tag, text: op.text, oldText, afterControlText: afterRow ? afterRow.text : null, unchanged, proof: 'fresh-live-control-tag-survives-with-new-text' } };
  }
  // GH #420 U2 round 19/20 -- case (a): `op.selector.text` is a PLAIN span inside a paragraph
  // that also holds one or more UNTOUCHED controls. The terminal proof here is keyed by one of
  // those controls' own (unchanged) `.paragraph` field, re-read fresh in `after` -- that field
  // carries the paragraph's CURRENT full text. Never `countExact(after.primary, op.text)` (the
  // generic path below): `op.text` is only ever the SPAN's new value here, not the whole
  // paragraph's, so that check would always read 0. round 20 (a live review finding): the
  // proof is EXACT equality against the one unambiguous occurrence replaced -- not a
  // presence/absence `includes()` check, which false-UNKNOWNs whenever the new span happens to
  // contain the old one ('ab' -> 'abc'), and is blind to any OTHER change elsewhere in the same
  // paragraph's plain text.
  const plainSpanRows = oldText !== null && before && hasLiteralSelectorText ? plainSpanControlRowsFor(before.primary, oldText, op.selector.text) : null;
  if (plainSpanRows) {
    const afterControls = (after && after.primary && after.primary.document && Array.isArray(after.primary.document.contentControls)) ? after.primary.document.contentControls : [];
    const anchor = plainSpanRows.map(r => afterControls.find(a => a && a.tag === r.tag)).find(Boolean);
    const anchorParagraph = anchor && typeof anchor.paragraph === 'string' ? anchor.paragraph : null;
    const expectedParagraph = typeof op.text === 'string' ? expectedAfterPlainSpanReplace(oldText, op.selector.text, op.text) : null;
    const ok = anchorParagraph !== null && expectedParagraph !== null && norm(anchorParagraph) === norm(expectedParagraph);
    // core (mutationCertainty): the paragraph's CURRENT full text, read fresh in AFTER, still
    // equals its OLD full text -- the span was never actually replaced.
    const unchanged = anchorParagraph !== null && norm(anchorParagraph) === norm(oldText);
    return { ok, evidence: { plainSpanTags: plainSpanRows.map(r => r.tag), anchorParagraph, expectedParagraph, oldSpan: op.selector.text, newSpan: op.text, unchanged, proof: 'fresh-live-plain-span-exact-replacement' } };
  }
  // GH #422 U5: a field-holding target (the run-level primitive wrote ONE plain run): the terminal proof is EXACT equality of the paragraph's new text against the one unambiguous occurrence
  // replaced (never an includes check, the SAME reasoning as the control plain-span proof above) -- counted before AND after, so a twin paragraph elsewhere cannot mask a wrong write.
  if (target && holdsFieldShape(target) && oldText !== null && typeof op.text === 'string' && fieldPlaceholdersOf(op.text).present) {
    // GH #422 U7: the placeholder rewrite -- the paragraph's new full text is not knowable from the request alone (the fields' own text is not in it), so the proof is the SHAPE: the new text segments in order,
    // the fields' untouched text found in order in the OLD paragraph text, counted before AND after (a twin paragraph elsewhere cannot mask a wrong write, the SAME reasoning as the exact-replacement proof below).
    if (!fieldPlaceholdersOf(op.text).valid) return { ok: false, evidence: { reason: 'rewrite-field-placeholder-invalid', proof: 'fresh-live-field-placeholder-paragraph-shape' } };
    const segments = fieldPlaceholderSegments(op.text);
    const countShaped = primary => ((primary && primary.blocks) || []).filter(b => b && typeof b.text === 'string' && fieldPlaceholderParagraphMatches(segments, oldText, b.text)).length;
    const shapedBefore = countShaped(before.primary);
    const shapedAfter = countShaped(after.primary);
    const oldBefore = countExact(before.primary, oldText);
    const oldAfter = countExact(after.primary, oldText);
    const ok = shapedAfter === shapedBefore + 1 && oldAfter === oldBefore - 1;
    const unchanged = shapedAfter === shapedBefore && oldAfter === oldBefore;
    return { ok, evidence: { text: op.text, oldText, segmentCount: segments.length, shapedCountBefore: shapedBefore, shapedCountAfter: shapedAfter, oldCountBefore: oldBefore, oldCountAfter: oldAfter, unchanged, proof: 'fresh-live-field-placeholder-paragraph-shape', targetKind: target.kind } };
  }
  if (target && holdsFieldShape(target) && oldText !== null && typeof op.text === 'string') {
    const span = fieldRewriteSpanOf(op, target);
    const expectedParagraph = expectedAfterPlainSpanReplace(oldText, span, op.text);
    if (expectedParagraph !== null) {
      const expBefore = countExact(before.primary, expectedParagraph);
      const oldBefore = countExact(before.primary, oldText);
      const expAfter = countExact(after.primary, expectedParagraph);
      const oldAfter = countExact(after.primary, oldText);
      const ok = expAfter === expBefore + 1 && oldAfter === oldBefore - 1;
      const unchanged = expAfter === expBefore && oldAfter === oldBefore;
      return { ok, evidence: { text: op.text, oldText, expectedParagraph, expectedCountBefore: expBefore, expectedCountAfter: expAfter, oldCountBefore: oldBefore, oldCountAfter: oldAfter, unchanged, proof: 'fresh-live-field-paragraph-exact-replacement', targetKind: target.kind } };
    }
  }
  if (target && target.kind === 'list_item') {
    const oldCountBefore = oldText === null ? null : countTextUnitOccurrences(before.primary, oldText);
    const newCountBefore = op.text ? countTextUnitOccurrences(before.primary, op.text) : 0;
    const oldCount = oldText === null ? null : countTextUnitOccurrences(after.primary, oldText);
    const newCount = op.text ? countTextUnitOccurrences(after.primary, op.text) : 0;
    const afterTarget = op.text ? resolveTargetWithListItemFallback(after.primary, { text: op.text }) : null;
    const numIdPreserved = !!(target.numbering && afterTarget && afterTarget.numbering && target.numbering.numId === afterTarget.numbering.numId);
    const levelPreserved = !!(target.numbering && afterTarget && afterTarget.numbering && target.numbering.level === afterTarget.numbering.level);
    const ok = oldText !== null && oldCount === 0 && (op.text ? newCount === 1 && numIdPreserved && levelPreserved : true);
    // core (mutationCertainty), review (live, pre-LIVE): BEFORE-vs-AFTER count equality, not just
    // "old present / new absent" read on AFTER alone. A twin occurrence of oldText elsewhere in
    // the document (one the dispatch never touched) would keep the after-only check's `oldCount
    // >= 1` true even if the TARGETED item was corrupted into a third, unrelated text -- the
    // after-only read cannot tell "nothing moved" from "something moved, but a sibling still
    // matches". Requiring both counts to equal their own before-state is the family-agnostic,
    // position-independent signal: it is false whenever the live document's occurrence counts
    // moved at all, regardless of which specific occurrence changed.
    const unchanged = oldCount !== null && oldCountBefore !== null
      && oldCount === oldCountBefore && newCount === newCountBefore;
    return { ok, evidence: { text: op.text, oldText, oldCount, newCount, numIdPreserved, levelPreserved, unchanged, proof: 'fresh-live-terminal-state-list-item' } };
  }
  const oldCountBefore = oldText === null ? null : countExact(before.primary, oldText);
  const newCountBefore = op.text ? countExact(before.primary, op.text) : 0;
  const oldCount = oldText === null ? null : countExact(after.primary, oldText);
  const newCount = op.text ? countExact(after.primary, op.text) : 0;
  const ok = oldText !== null && oldCount === 0 && (op.text ? newCount === 1 : true);
  // core (mutationCertainty, an owner-authorized core decision), review (live, pre-LIVE): the
  // SAME before-vs-after count equality as the list-item branch above, for the SAME reason -- an
  // after-only "old>=1, new===0" read is blind to a twin occurrence of oldText elsewhere in the
  // document masking a corrupted (neither-old-nor-new) rewrite of the ACTUAL target. Never derived
  // from `ok` alone: `ok` can also be false because the write landed WRONG (a different,
  // unrequested change), which is NOT "unchanged".
  const unchanged = oldCount !== null && oldCountBefore !== null
    && oldCount === oldCountBefore && newCount === newCountBefore;
  // GH #422 v3 (tocMayBeStale): the resolved target's own kind, from the SAME before-state
  // resolution this function already does -- this evidence object (not classify()'s, which the
  // executor discards once dispatch succeeds) is what reaches the task's appliedOperations
  // record, so it is the only place in this family that can carry targetKind through to
  // docx-write-tools.cjs's own receipt augmentation.
  return { ok, evidence: { text: op.text, oldText, oldCount, newCount, unchanged, proof: 'fresh-live-terminal-state', targetKind: target ? target.kind : null } };
}

function comparable(props) {
  const out = {};
  for (const k of PRESERVED_PROPERTIES) if (props && props[k] !== undefined) out[k] = props[k];
  return out;
}

/**
 * L3, PRIMITIVE_INTEGRAL: the rewritten run carries the DERIVED expectation -- the seven properties
 * of the target in the fresh pre-mutation observation (`before`), compared as the source does.
 * Operation-scoped, never persisted: not a mutation target, not a receipt, not a persistence authority.
 */
/**
 * GH #479 U1: every pending revision's own author/date/content must survive a rewrite that was
 * allowed through BECAUSE its target carried none of them (classify()'s own narrowing, above) --
 * the owner's rule that an unrelated normal write never implicitly touches an existing pending
 * change. Compared by CONTENT signature (type+author+date+value), never by the engine's own raw
 * id/count/position: the #477 probe's own measured finding is that a single logical change's raw
 * run-count is NOT stable across a save (3 fragments measured before, 4 after, same author/date/
 * content) -- the SAME canonicalization #469's own identifier derivation already treats as the
 * stable signature for a change, reused here rather than re-derived.
 *
 * Vacuous pass when there is nothing pending on the BEFORE document (the common case, and every
 * pre-existing fixture/test that never modeled trackChanges at all) -- this function only ever
 * NARROWS an existing pass into a fail, never the reverse.
 */
function pendingRevisionPreservationCheck(before, after) {
  const beforeDoc = before && before.primary && before.primary.document;
  const tc = beforeDoc && typeof beforeDoc.trackChanges === 'object' ? beforeDoc.trackChanges : null;
  if (!tc || !Number.isInteger(tc.pendingRevisionCount) || tc.pendingRevisionCount === 0) {
    return { ok: true, evidence: { reason: 'no-pending-revisions-to-preserve' } };
  }
  const afterDoc = after && after.primary && after.primary.document;
  const beforeList = trackedChangesListOf(beforeDoc, before.primary.blocks);
  const afterList = afterDoc ? trackedChangesListOf(afterDoc, after.primary.blocks) : null;
  if (!beforeList || !afterList) {
    return { ok: false, evidence: { reason: 'pending-revision-list-unobservable' } };
  }
  const signatureOf = c => JSON.stringify([c.type, c.author, c.date, c.value]);
  const beforeSigs = beforeList.changes.map(signatureOf).sort();
  const afterSigs = afterList.changes.map(signatureOf).sort();
  const ok = beforeSigs.length === afterSigs.length && beforeSigs.every((s, i) => s === afterSigs[i]);
  return {
    ok,
    evidence: {
      reason: ok ? 'pending-revisions-unchanged-by-signature' : 'pending-revisions-changed',
      beforeCount: beforeSigs.length, afterCount: afterSigs.length,
      proof: 'canonical-type-author-date-value-signature-set',
    },
  };
}

/**
 * GH #479 U2: `pendingRevisionPreservationCheck` (above) requires the SAME pending-revision COUNT
 * before and after -- correct for U1's own untracked rewrite (which must add none), but a tracked
 * write is EXPECTED to add exactly two (the deletion + the insertion this op itself just created),
 * so that check would always fail here even when nothing is actually wrong. This checks the
 * WEAKER, correct postcondition for a tracked write: every EXISTING (before) signature is STILL
 * present after -- a SUBSET check, not an exact-size match -- never asserting anything about the
 * two new entries (verifyPrimitive, delegated to track-replace.cjs, already proves those).
 */
function existingPendingRevisionsSurviveTrackedWrite(before, after) {
  const beforeDoc = before && before.primary && before.primary.document;
  const tc = beforeDoc && typeof beforeDoc.trackChanges === 'object' ? beforeDoc.trackChanges : null;
  if (!tc || !Number.isInteger(tc.pendingRevisionCount) || tc.pendingRevisionCount === 0) {
    return { ok: true, evidence: { reason: 'no-pending-revisions-to-preserve' } };
  }
  const afterDoc = after && after.primary && after.primary.document;
  const beforeList = trackedChangesListOf(beforeDoc, before.primary.blocks);
  const afterList = afterDoc ? trackedChangesListOf(afterDoc, after.primary.blocks) : null;
  if (!beforeList || !afterList) return { ok: false, evidence: { reason: 'pending-revision-list-unobservable' } };
  const signatureOf = c => JSON.stringify([c.type, c.author, c.date, c.value]);
  const beforeSigs = beforeList.changes.map(signatureOf);
  const afterSigSet = new Set(afterList.changes.map(signatureOf));
  const missingCount = beforeSigs.filter(s => !afterSigSet.has(s)).length;
  const ok = missingCount === 0;
  return {
    ok,
    evidence: {
      reason: ok ? 'existing-pending-revisions-survived-by-signature' : 'existing-pending-revisions-changed',
      beforeCount: beforeSigs.length, afterCount: afterList.changes.length, missingCount,
      proof: 'canonical-type-author-date-value-signature-subset',
    },
  };
}

function verifyPreservation(op, before, after) {
  // GH #479 U2: see verifyPrimitive's own header comment -- a track-mode-on dispatch went through
  // track-replace.cjs's own mechanism, so its own L1/L3 proof is the correct `core` here, and the
  // EXISTING-revisions check must tolerate the two NEW entries this op itself creates
  // (existingPendingRevisionsSurviveTrackedWrite, not the exact-count pendingRevisionPreservationCheck).
  if (before && isTrackModeOn(before.primary)) {
    const targetText = resolvedTargetTextForTrackMode(before.primary, op);
    const core = targetText === null
      ? { ok: false, evidence: { reason: 'rewrite-tracked-target-unresolved' } }
      : trackReplace.verifyPrimitive(buildTrackedDelegateOp(targetText, op), before, after);
    const revision = existingPendingRevisionsSurviveTrackedWrite(before, after);
    if (revision.ok) return core;
    return { ok: false, evidence: { ...core.evidence, pendingRevisionPreservation: revision.evidence } };
  }
  const core = verifyPreservationCore(op, before, after);
  const revision = pendingRevisionPreservationCheck(before, after);
  if (revision.ok) return core;
  return { ok: false, evidence: { ...core.evidence, pendingRevisionPreservation: revision.evidence } };
}

/**
 * GH #491 U2: the preservation proof for a rewrite of a paragraph INSIDE a block-level content control. Everything is read from the driver's fresh BEFORE and AFTER observations
 * (document.sdtParagraphs + the blocks): the control's tag / alias / lock on every paragraph of its group, the paragraph count, each OTHER paragraph's text and inline types, the rewritten
 * paragraph's new text and UNCHANGED inline types, and every block outside the control. An unread side (no sdtParagraphs) is { ok:false } -- never a guessed pass.
 */
function verifySdtInnerPreservation(op, before, after, target) {
  const ctrl = target.sdtControl;
  const bs = before && before.primary && before.primary.document && before.primary.document.sdtParagraphs;
  const as = after && after.primary && after.primary.document && after.primary.document.sdtParagraphs;
  if (!Array.isArray(bs) || !Array.isArray(as)) return { ok: false, evidence: { reason: 'block-control-paragraphs-unread', before: Array.isArray(bs), after: Array.isArray(as) } };
  const group = list => list.filter(p => p.hostIndex === ctrl.hostIndex);
  const bg = group(bs); const ag = group(as);
  const sameInline = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  const metaKept = ag.length > 0 && ag.every(p => p.tag === ctrl.tag && p.alias === ctrl.alias && p.lock === ctrl.lock);
  const countKept = bg.length === ag.length;
  const idx = bg.findIndex(p => norm(p.text) === norm(target.text));
  // the run formatting the rewrite keeps: the paragraph's own text properties BEFORE (the baseline the dispatch required) must read the same AFTER
  const propsKept = idx >= 0 && !!ag[idx] && (!bg[idx].props || (!!ag[idx].props && JSON.stringify(bg[idx].props) === JSON.stringify(ag[idx].props)));
  const targetOk = idx >= 0 && !!ag[idx] && norm(ag[idx].text) === norm(op.text) && sameInline(ag[idx].inline, bg[idx].inline) && propsKept;
  const othersKept = countKept && bg.every((p, i) => i === idx || (!!ag[i] && ag[i].text === p.text && sameInline(ag[i].inline, p.inline)));
  const bb = (before.primary && before.primary.blocks) || []; const ab = (after.primary && after.primary.blocks) || [];
  const bi = bb.findIndex(b => norm(b.text) === norm(target.text));
  const blocksKept = bi >= 0 && bb.length === ab.length && bb.every((b, i) => (i === bi ? norm(ab[i].text) === norm(op.text) : norm(ab[i].text) === norm(b.text)));
  return { ok: metaKept && countKept && targetOk && othersKept && blocksKept, evidence: { tag: ctrl.tag, lock: ctrl.lock, metaKept, countKept, targetOk, propsKept, othersKept, blocksKept, proof: 'fresh-live-block-control-and-neighbours-kept' } };
}

function verifyPreservationCore(op, before, after) {
  // GH #307: an empty target has no run property to preserve -- what the write must preserve instead is
  // the document's SHAPE: before it, exactly one empty paragraph (the resolver's own precondition);
  // after it, still exactly one block, a paragraph, holding the task's own text. Anything else (an
  // extra paragraph, a different kind, other text) fails -- not a vacuous pass.
  if (op.selector && op.selector.emptyDocument === true) {
    const blocks = (after && after.primary && after.primary.blocks) || [];
    const ok = blocks.length === 1 && blocks[0].kind === 'paragraph' && norm(blocks[0].text) === norm(op.text);
    return { ok, evidence: { reason: ok ? 'empty-document: one paragraph, the task text' : 'empty-document: the document is not exactly one paragraph holding the task text', blocks: blocks.length } };
  }
  // GH #425 U2: the SAME list-item fallback classify()/resolve() use -- target.props/.runs are
  // already populated for a list item (inventory.cjs's attachTo() enriches every list item THE
  // SAME way it enriches a paragraph/heading block), so derivedExpectation/comparable below need
  // no change at all once the target itself resolves.
  const target = before ? resolveTargetWithListItemFallback(before.primary, op.selector) : null;
  // GH #491 U2: a paragraph inside a block-level content control has no top-level property read (props stay null) -- its preservation proof is the CONTROL and its NEIGHBOURS: tag / alias / lock and every
  // other paragraph of the control (text + inline types) and every paragraph outside it unchanged, the rewritten paragraph's own inline types unchanged.
  if (target && target.sdtControl) return verifySdtInnerPreservation(op, before, after, target);
  // GH #420 U2 round 15/16 (the round's own design decision): L3 for a control-preserving
  // rewrite is "every OTHER control + every neighbouring paragraph unchanged, and THIS
  // control's own lock unchanged" -- never the run-property JSON-equality check below, which
  // assumes a PLAIN run was replaced. The control-preserving primitive never replaces the run
  // object at all (only ClearContent+AddText on the SAME run), so that comparison would be moot
  // here, not merely redundant -- this branch replaces it entirely for this one shape. round 16:
  // matched by `op.selector.text` (the control's OWN old text), not the paragraph's.
  const beforeOldText = target ? target.text : null;
  const hasLiteralSelectorText = !!(op.selector && typeof op.selector.text === 'string');
  const preservableRow = beforeOldText !== null && before && hasLiteralSelectorText ? preservableControlRowFor(before.primary, beforeOldText, op.selector.text) : null;
  if (preservableRow) {
    const beforeControls = (before.primary && before.primary.document && Array.isArray(before.primary.document.contentControls)) ? before.primary.document.contentControls : [];
    const afterControls = (after.primary && after.primary.document && Array.isArray(after.primary.document.contentControls)) ? after.primary.document.contentControls : [];
    const others = beforeControls.filter(r => r && r.tag !== preservableRow.tag);
    // round 16: "kept" is judged by the OTHER control's OWN text (`.text`), never the
    // paragraph's -- two controls can share one paragraph (round 16's own multi-field case), and
    // rewriting ONE of them changes the SIBLING's `.paragraph` field too (the paragraph's own
    // text changed) even though the sibling control itself is completely untouched.
    const othersKept = others.every(b => afterControls.some(a => a && a.tag === b.tag && a.lock === b.lock && a.text === b.text));
    const self = afterControls.find(r => r && r.tag === preservableRow.tag);
    const lockKept = !!self && self.lock === preservableRow.lock;
    const beforeBlocks = (before.primary && before.primary.blocks) || [];
    const afterBlocks = (after.primary && after.primary.blocks) || [];
    const idx = beforeBlocks.findIndex(b => norm(b.text) === norm(beforeOldText));
    const blockTextEq = (a, b) => norm(a && a.text) === norm(b && b.text);
    const neighboursKept = idx < 0 ? false
      : (idx === 0 || blockTextEq(afterBlocks[idx - 1], beforeBlocks[idx - 1]))
        && (idx === beforeBlocks.length - 1 || blockTextEq(afterBlocks[idx + 1], beforeBlocks[idx + 1]));
    return {
      ok: othersKept && lockKept && neighboursKept,
      evidence: { tag: preservableRow.tag, othersKept, lockKept, neighboursKept, otherControlsCount: others.length, proof: 'fresh-live-other-controls-and-neighbours-kept' },
    };
  }
  // GH #422 U5: L3 for a field-holding paragraph. The primitive rewrites ONE plain run and never touches a field run; what must hold in the fresh AFTER observation: the rewritten paragraph
  // (found by its EXPECTED new text) carries the SAME inline types and the SAME fields[] (kind / instruction) and paragraph properties as BEFORE, the block count is unchanged, and the
  // neighbours are unchanged. The field's stored bytes themselves are proven by the LIVE release-acceptance harness (the stored document.xml), not by this read.
  if (target && holdsFieldShape(target) && typeof op.text === 'string') {
    // GH #422 U7: a PLACEHOLDER rewrite has no knowable full expected text (the fields' own text is not in the request) -- the rewritten paragraph is found BY POSITION (the block count is unchanged and every
    // other block must be too), then held to the SAME inline / fields / props comparison below.
    const placeholderRewrite = fieldPlaceholdersOf(op.text).present;
    const phBlocks = (before.primary && before.primary.blocks) || [];
    const phAfterBlocks = (after.primary && after.primary.blocks) || [];
    const phIdx = placeholderRewrite ? phBlocks.findIndex(b => norm(b.text) === norm(beforeOldText)) : -1;
    const expectedParagraph = placeholderRewrite ? null : expectedAfterPlainSpanReplace(beforeOldText, fieldRewriteSpanOf(op, target), op.text);
    const now = placeholderRewrite ? (phIdx >= 0 && phBlocks.length === phAfterBlocks.length ? phAfterBlocks[phIdx] : null) : (expectedParagraph !== null ? resolveTargetWithListItemFallback(after.primary, { text: expectedParagraph }) : null);
    const sameJson = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    const inlineKept = !!now && sameJson(now.inline, target.inline);
    const fieldsKept = !!now && sameJson(now.fields, target.fields);
    const propsKept = !!now && !!now.props && !!target.props && sameJson(comparable(now.props), comparable(target.props));
    const beforeBlocks = (before.primary && before.primary.blocks) || [];
    const afterBlocks = (after.primary && after.primary.blocks) || [];
    const idx = beforeBlocks.findIndex(b => norm(b.text) === norm(beforeOldText));
    const blockTextEq = (a, b) => norm(a && a.text) === norm(b && b.text);
    const neighboursKept = idx >= 0 && beforeBlocks.length === afterBlocks.length
      && (idx === 0 || blockTextEq(afterBlocks[idx - 1], beforeBlocks[idx - 1]))
      && (idx === beforeBlocks.length - 1 || blockTextEq(afterBlocks[idx + 1], beforeBlocks[idx + 1]));
    return {
      ok: inlineKept && fieldsKept && propsKept && neighboursKept,
      evidence: { expectedParagraph, inlineKept, fieldsKept, propsKept, neighboursKept, proof: 'fresh-live-field-types-fields-props-and-neighbours-kept' },
    };
  }
  // GH #420 U2 round 19: case (a) -- a PLAIN span rewritten inside a paragraph that also holds
  // one or more UNTOUCHED controls. L3 here is "every control in this paragraph is kept, by its
  // OWN (tag/lock/text) -- never run-property JSON equality, the SAME reasoning the preservableRow
  // branch above already applies, just for a sibling control instead of the targeted one.
  const plainSpanRows = beforeOldText !== null && before && hasLiteralSelectorText ? plainSpanControlRowsFor(before.primary, beforeOldText, op.selector.text) : null;
  if (plainSpanRows) {
    const afterControls = (after.primary && after.primary.document && Array.isArray(after.primary.document.contentControls)) ? after.primary.document.contentControls : [];
    const othersKept = plainSpanRows.every(b => afterControls.some(a => a && a.tag === b.tag && a.lock === b.lock && a.text === b.text));
    const beforeBlocks = (before.primary && before.primary.blocks) || [];
    const afterBlocks = (after.primary && after.primary.blocks) || [];
    const idx = beforeBlocks.findIndex(b => norm(b.text) === norm(beforeOldText));
    const blockTextEq = (a, b) => norm(a && a.text) === norm(b && b.text);
    const neighboursKept = idx < 0 ? false
      : (idx === 0 || blockTextEq(afterBlocks[idx - 1], beforeBlocks[idx - 1]))
        && (idx === beforeBlocks.length - 1 || blockTextEq(afterBlocks[idx + 1], beforeBlocks[idx + 1]));
    return {
      ok: othersKept && neighboursKept,
      evidence: { plainSpanTags: plainSpanRows.map(r => r.tag), othersKept, neighboursKept, proof: 'fresh-live-plain-span-controls-and-neighbours-kept' },
    };
  }
  const expected = derivedExpectation(target);
  if (!expected) return { ok: false, evidence: { reason: 'no derived preservation expectation (before-properties unreadable)' } };
  if (!op.text) return { ok: true, evidence: { reason: 'target deleted; no run left to compare' } };
  const now = resolveTargetWithListItemFallback(after.primary, { text: op.text });
  if (!now || !now.props) return { ok: false, evidence: { reason: 'after-properties unreadable' } };
  const actual = comparable(now.props);
  // GH #359 (3/3): name which properties derivedExpectation filled in from the first source run
  // (target.props itself omitted them) -- so a caller can see that the SECOND run's own
  // formatting did not survive the rewrite, without re-deriving it from target.props/target.runs.
  const formattingCollapsedToFirstRun = target && target.props
    ? PRESERVED_PROPERTIES.filter(k => target.props[k] === undefined && expected[k] !== undefined)
    : [];
  return {
    ok: JSON.stringify(expected) === JSON.stringify(actual),
    evidence: {
      expected, after: actual, expectationSource: 'derived-from-fresh-pre-mutation-observation', properties: PRESERVED_PROPERTIES,
      ...(formattingCollapsedToFirstRun.length ? { formattingCollapsedToFirstRun } : {}),
    },
  };
}

/** L2 contribution for one rewrite operation, read-only against the final observation. */
/**
 * W2.1 successor-aware L2: a LATER operation of this task declaredly turned the rewritten paragraph
 * into a list item (planner metadata `successorTransforms`). The rewrite's final postconditions are
 * then checked on the representation-free TEXT UNIT: the new text exactly once as a unit, its
 * structural anchors kept -- `kind: paragraph` accepts a list item (the declared transform), a
 * heading requirement is NOT relaxed; before/after are the neighbouring units; the heading path is
 * the containing block's.
 */
const hasSuccessor = op => Array.isArray(op.successorTransforms) && op.successorTransforms.length > 0;

/** The rewrite's terminal text unit under a declared successor, with its anchors checked. */
function terminalUnit(primary, op, anchors) {
  const u = resolveTextUnit(primary, op.text);
  if (!u.ok) return { ok: false, present: false, reason: u.reason };
  const sel = op.selector;
  const kinds = sel.kind === 'paragraph' ? ['paragraph', 'list_item'] : [sel.kind];
  const inContext = (sel.kind === undefined || kinds.includes(u.unit.kind))
    && (!sel.before || u.unit.prev.includes(norm(sel.before)))
    && (!sel.after || u.unit.next.includes(norm(sel.after)))
    && (!sel.headingPath || samePath(u.unit.block.locator && u.unit.block.locator.headingPath, sel.headingPath));
  return { ok: inContext || anchors.length === 0, present: true, unit: u.unit, node: u.unit.node };
}

function successorAwareChecks(op, primary, anchors) {
  const t = terminalUnit(primary, op, anchors);
  const checks = [{ name: `${op.id}: final text present once (as a text unit; declared successor ${op.successorTransforms.join(', ')})`, ok: t.present }];
  if (anchors.length) checks.push({ name: `${op.id}: final text in its structural context (${anchors.join(', ')}; representation-free)`, ok: t.ok });
  return checks;
}

const samePath = (a, b) => Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((x, i) => x.level === b[i].level && norm(x.text) === norm(b[i].text));

function wholeTaskChecks(op, finalObservation) {
  const primary = finalObservation.primary;
  const checks = [];
  // GH #479 U2: unlike verifyPrimitive/verifyPreservation (which have a BEFORE snapshot and can
  // therefore resolve the target's own old text, L1/L3's own proof), this L2 check only ever gets
  // the FINAL observation -- the paragraph's own old, pre-write text (needed as track-replace.cjs's
  // own `findText` for its own wholeTaskChecks) is not reconstructible from it alone. Checked
  // here, self-contained, at the precision this ONE observation actually supports: the new text
  // is tracked as a pending insertion SOMEWHERE in the final document -- the stronger,
  // paragraph-bound proof already lives in L1/L3, which this check does not repeat or weaken.
  //
  // GH #479 U2 v2 (this round's own review, point 3, NEM-MERT stated rather than worked around): this
  // is "an insertion with this text exists" evidence, NOT "exactly this task's own two new entries
  // were created" evidence -- a pending insertion of the IDENTICAL text value that already existed
  // BEFORE this op ran (unrelated to it) would also satisfy `insertionOk`, a false positive this
  // check cannot distinguish from its own genuine result with only a final observation to read.
  // `adapter.cjs`'s own call site (`familyFor(op).wholeTaskChecks(op, finalObservation)`) passes no
  // `before` snapshot to this function at all, so that distinction is not reconstructible here --
  // deliberately left as the named gap rather than papered over with a guessed/derived `before`.
  if (isTrackModeOn(primary)) {
    const list = trackedChangesListOf(primary.document, primary.blocks);
    const insertionOk = !!list && list.changes.some(c => c.type === 'insertion' && c.value === op.text);
    return [{ name: `${op.id}: the new text is tracked as a pending insertion (track mode on -- the paragraph-bound proof is L1/L3's)`, ok: insertionOk }];
  }
  if (op.text && hasSuccessor(op)) {
    checks.push(...successorAwareChecks(op, primary, anchorsOf(op.selector)));
    // GH #425 U2: resolveStableTarget alone cannot see a list item at all (never mind whether the
    // original text survives in one) -- the list-item fallback closes that blind-pass risk here too.
    const originalStillThere = resolveTargetWithListItemFallback(primary, op.selector);
    checks.push({ name: `${op.id}: original target text absent`, ok: !originalStillThere || norm(originalStillThere.text) === norm(op.text) });
    return checks;
  }
  // GH #420 r21 (a live production finding): `contains: true` (round 19/20's plain-span and
  // second-field-among-several cases) resolves against a SPAN inside a shared paragraph -- `op.text`
  // is only ever that span's own new value, never the whole paragraph's. The two checks below
  // mirror L1's own round-20 contains-mode proof (verifyPrimitive's `plainSpanRows`/
  // `expectedAfterPlainSpanReplace` branch) rather than the generic, whole-unit-text checks, which
  // always read as absent/not-found for a span embedded in a larger, untouched paragraph.
  const containsMode = !!(op.selector && op.selector.contains === true);
  if (op.text) {
    if (containsMode) {
      // The terminal proof: the new span is present, once, inside SOME block -- the same `contains`
      // search the selector that created this task already used, scoped to the new text instead.
      const found = resolveStableTarget(primary, { text: op.text, contains: true });
      checks.push({ name: `${op.id}: final text present once (contains-mode span)`, ok: found.ok === true });
    } else {
      // GH #425 U2: countExact's flat block search cannot see a list item's own text at all --
      // textUnits()-based counting is a strict superset (identical result for paragraph/heading,
      // the correct non-zero result for a list item too).
      checks.push({ name: `${op.id}: final text present once`, ok: countTextUnitOccurrences(primary, op.text) === 1 });
    }
  }
  const anchors = anchorsOf(op.selector);
  if (anchors.length && op.text) {
    const terminal = resolveStableTarget(primary, terminalSelector(op, anchors));
    checks.push({ name: `${op.id}: final text in its structural context (${anchors.join(', ')})`, ok: terminal.ok });
  }
  // The original target must not survive. Resolved by the task's own selector against the FINAL
  // state: if it still resolves to a block whose text is not the terminal text, the rewrite is not
  // done. GH #425 U2: the SAME list-item fallback -- a bare resolveStableTarget would never see
  // a list item surviving unchanged, and would therefore vacuously PASS this check every time.
  if (containsMode && typeof op.selector.text === 'string' && typeof op.text === 'string' && op.text.includes(op.selector.text)) {
    // GH #420 r21: the SAME containment guard round 20's L1 already applies (`expectedAfterPlainSpan
    // Replace`'s own "'ab' -> 'abc'" case) -- when the new span legitimately CONTAINS the old one,
    // the old span's continued presence in the paragraph is not a leftover, it IS the new text.
    // Resolving the selector against the final state would (correctly) still find it there, and a
    // bare presence check would misread that as the rewrite never landing. Vacuous pass, named so
    // it is never confused with the generic absence check below actually having run.
    checks.push({ name: `${op.id}: original target text absent (contains-mode, new span contains old span -- vacuous)`, ok: true });
  } else {
    const originalStillThere = resolveTargetWithListItemFallback(primary, op.selector);
    checks.push({
      name: `${op.id}: original target text absent`,
      ok: !originalStillThere || norm(originalStillThere.text) === norm(op.text),
    });
  }
  return checks;
}

/** The semantic text a rewrite leaves behind (for a later operation's ref). */
function producedText(op) {
  return typeof op.text === 'string' ? op.text : null;
}

module.exports = {
  plan, classify, resolve, lower, commandBody, emptyDocumentCommandBody, preDispatchCheck, verifyPrimitive, verifyPreservation,
  fieldPlaceholdersOf, fieldPlaceholderSegments, fieldPlaceholderParagraphMatches,
  wholeTaskChecks, anchorsOf, derivedExpectation, PRESERVED_PROPERTIES, UNRESOLVED, producedText, REWRITE_NO_WRITE_REASONS,
  preservableControlRowFor, rewriteTargetCarriesPendingRevision, pendingRevisionPreservationCheck, diagnosePendingRevisionGate,
  trackedRewriteStructuralRisk,
  // core (mutationCertainty, an owner-authorized core decision): the SAME list, under the
  // GENERIC family-interface name the core reads -- never a text.cjs-specific branch in core code.
  noWriteReasons: REWRITE_NO_WRITE_REASONS,
};
