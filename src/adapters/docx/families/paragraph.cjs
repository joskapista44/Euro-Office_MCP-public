'use strict';

const { EXACT_PARAGRAPH_LOOKUP, trackChangesRefusal } = require('./paragraph-lookup.cjs');
const { norm, blockText, textUnits, resolveTextUnit, pendingRevisionCarryAt, selectorTextOverlapsPendingChange, trackedChangesListOf } = require('../inventory.cjs');
const { resolveStableTarget } = require('../resolver.cjs');

/**
 * DOCX `paragraph-structure` family (M4 Wave 1): insert_paragraph_before/after, delete_paragraph,
 * move_paragraph_before/after. Preservation placement: NONE (P0, preservation audit) -- but the
 * STRUCTURAL terminal semantics are strong (owner brief Wave 1 points 5-8).
 *
 * Source oracle (joskapista44/euro-mcp f8c6d6cf, read-only):
 *   lower       coedit-docx-paragraph-operations.cjs:15-18 (CreateParagraph + InsertParagraph,
 *               Delete, Copy + InsertParagraph + Delete; all through callCommand)
 *   classifier  docx-agent-idempotency.cjs:74-90
 *   verify      docx-session-paragraph-operations.cjs:33 (relation) / docx-agent-whole-verify.cjs
 *
 * Where the target is STRONGER than the source, stated:
 *   insert      the source classifier and whole-task verify were position-blind ("text present
 *               once"). Here SATISFIED, L1 and L2 all require the new paragraph exactly once AND
 *               immediately on the requested side of its anchor: before -> NEW TARGET, after -> TARGET NEW.
 *   delete      the source called ANY absent text SATISFIED (a typo'd text included). Here an absent
 *               target is SATISFIED only if the task's own context anchors (before + after) are now
 *               adjacent -- the surviving context. L1 checks the target is gone and its neighbours
 *               from the fresh pre-mutation state closed up; the deleted target is never used as a
 *               locator afterwards.
 *   move        target exactly once, destination exactly once, adjacent on the requested side, and
 *               the old position closed (the old neighbours now adjacent). "Both exist" is not a pass.
 *
 * Identity: a moved paragraph and an insert anchor are identified by their unique text (and kind /
 * headingPath when given) -- their positional context changes by design, so `before`/`after` are
 * not used for them. Only paragraphs and headings are targets in Wave 1 (list items: list family).
 *
 * CONTRACT (GH #427, LIVE-measured, both insert directions): `insert_paragraph_before`/`_after`
 * does NOT copy any of the ANCHOR's own paragraph- or run-level properties onto the new paragraph
 * -- neither a paragraph-level flag (keepNext/keepLines/pageBreakBefore/widowControl) nor a
 * run-level one (language). This is a direct consequence of `preservationMode: 'NONE'` above: the
 * `operation` object this family builds for these two intents carries ONLY `id`/`intent`/
 * `selector`/`preservationMode`/`text`(/`dependsOn`) -- no property-copying field exists for the
 * executor to read from the anchor in the first place. Measured LIVE on an anchor carrying BOTH a
 * paragraph-level `keepNext` AND a run-level `language` override together, in both directions: the
 * new paragraph came back with every one of those flags false/absent and its own run with no
 * `language` at all -- a plain, default paragraph, never the anchor's state. Callers that need the
 * new paragraph to carry any of these must send a SEPARATE `format_text` step against it.
 */

const TARGET_KINDS = Object.freeze(['paragraph', 'heading']);
const INSERT = Object.freeze({ insert_paragraph_before: 'before', insert_paragraph_after: 'after' });
const MOVE = Object.freeze({ move_paragraph_before: 'before', move_paragraph_after: 'after' });

function plan(step, index) {
  const id = step.id || `s${index}`;
  const dependsOn = Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {};
  if (!step.selector || typeof step.selector !== 'object') return { ok: false, detail: `step ${index}: ${step.intent} requires a selector` };
  const base = { id, intent: step.intent, selector: step.selector, preservationMode: 'NONE', ...dependsOn };
  if (INSERT[step.intent]) {
    if (typeof step.text !== 'string' || !step.text.trim()) return { ok: false, detail: `step ${index}: ${step.intent} requires a non-empty text` };
    return { ok: true, operation: { ...base, text: step.text } };
  }
  if (step.intent === 'delete_paragraph') return { ok: true, operation: base };
  if (MOVE[step.intent]) {
    const d = step.destinationSelector;
    if (!d || typeof d !== 'object') return { ok: false, detail: `step ${index}: ${step.intent} requires a destinationSelector` };
    if (d.ref !== undefined) return { ok: false, detail: `step ${index}: a destination ref is not part of the M3 ref contract (only selector.ref); use a semantic destinationSelector with dependsOn` };
    return { ok: true, operation: { ...base, destinationSelector: d } };
  }
  return { ok: false, detail: `step ${index}: ${step.intent} is not a paragraph-structure intent` };
}

// ---- identity ----------------------------------------------------------------------------------

/** A selector without positional context (before/after), for identities whose context moves. */
function contextFree(selector) {
  if (!selector) return selector;
  const { before: _b, after: _a, ...rest } = selector;
  return rest;
}

/** The selector an operation resolves its SUBJECT by: a ref resolves to the planned semantic text. */
function subjectSelector(op, { positional = true } = {}) {
  if (op.selector && op.selector.ref !== undefined) return typeof op.refText === 'string' ? { text: op.refText } : null;
  return positional ? op.selector : contextFree(op.selector);
}

function resolveKind(primary, selector) {
  if (!selector) return { ok: false, target: null, selector, ambiguity: 'REF_WITHOUT_TEXT' };
  const r = resolveStableTarget(primary, selector);
  if (r.ok && !TARGET_KINDS.includes(r.target.kind)) return { ok: false, target: null, selector, ambiguity: 'UNSUPPORTED_TARGET_KIND', kind: r.target.kind };
  return r;
}

/**
 * GH #390: delete_paragraph's subject may ALSO be a LIST ITEM -- not a block, so resolveKind (which
 * only ever sees `primary.blocks`, and a list item is never one of them) cannot find it; the
 * EXISTING `present-as-an-unsupported-unit` refuse (GH #293 N5, below) fired for it unconditionally.
 * Resolved by its own unique text among EVERY text unit (textUnits -- the same flattening
 * comment-write.cjs's add_comment_on_match already uses for the identical "which paragraph-like
 * thing owns this text" question), with `before`/`after` (when given) checked against its
 * immediate neighbour UNIT -- the unit-level equivalent of resolver.cjs's own `matchesAnchor` (a
 * substring match against the normalized neighbour text, same convention). A present item whose
 * named context does not match is a genuine selector mismatch, refused by its own name rather than
 * falling through to the generic "unsupported unit" message (which would say we don't support list
 * items at all -- we do now, just not under the WRONG claimed neighbours).
 *
 * A SINGLE-item list is a SECOND way resolveKind can miss it: that list's own `blockText` (every
 * item's text joined -- inventory.cjs) equals the one item's text, so resolveStableTarget matches
 * the BLOCK itself (kind 'list'), and resolveKind's kind-gate reports UNSUPPORTED_TARGET_KIND, not
 * NOT_FOUND -- the measured GH #389 trap (paragraph-list-anchor.cjs's own header comment), here on
 * the delete side. Both shapes fall through to the same list-item lookup below.
 */
function resolveDeleteSubject(primary, selector) {
  const r = resolveKind(primary, selector);
  const miss = r.ambiguity === 'NOT_FOUND' || (r.ambiguity === 'UNSUPPORTED_TARGET_KIND' && r.kind === 'list');
  if (r.ok || !miss || !selector || typeof selector.text !== 'string') return r;
  const u = resolveTextUnit(primary, selector.text);
  if (!u.ok || u.unit.kind !== 'list_item') return r;
  const beforeOk = !selector.before || u.unit.prev.includes(norm(selector.before));
  const afterOk = !selector.after || u.unit.next.includes(norm(selector.after));
  if (!beforeOk || !afterOk) return { ok: false, target: null, selector, ambiguity: 'LIST_ITEM_CONTEXT_MISMATCH' };
  return { ok: true, target: u.unit.node, selector, ambiguity: null, listItem: u.unit };
}

const blocksOf = primary => (primary && primary.blocks) || [];
const sameBlock = (a, b) => !!a && !!b && a.kind === b.kind && norm(blockText(a)) === norm(blockText(b));
const indexesOf = (primary, text) => blocksOf(primary).map((b, i) => (TARGET_KINDS.includes(b.kind) && norm(b.text) === norm(text) ? i : -1)).filter(i => i >= 0);

/** Exactly-once position of a paragraph/heading text, or the count when it is not exactly one. */
function uniqueIndex(primary, text) {
  const idx = indexesOf(primary, text);
  return idx.length === 1 ? { ok: true, index: idx[0] } : { ok: false, count: idx.length };
}

/** `side`: the subject must sit immediately before / after the anchor. */
function adjacent(subjectIndex, anchorIndex, side) {
  return side === 'before' ? subjectIndex === anchorIndex - 1 : subjectIndex === anchorIndex + 1;
}

/** The neighbours of a block in a state (whole blocks, any kind), for the surviving-context proof. */
function neighbours(primary, index) {
  const blocks = blocksOf(primary);
  return { prev: index > 0 ? blocks[index - 1] : null, next: index + 1 < blocks.length ? blocks[index + 1] : null };
}

/** Is block `a` immediately followed by block `b` in `primary`? (null = document edge.) */
function closedUp(primary, a, b) {
  const blocks = blocksOf(primary);
  if (!a && !b) return blocks.length === 0;
  if (!a) return sameBlock(blocks[0], b);
  if (!b) return sameBlock(blocks[blocks.length - 1], a);
  for (let i = 0; i + 1 < blocks.length; i += 1) if (sameBlock(blocks[i], a) && sameBlock(blocks[i + 1], b)) return true;
  return false;
}

/**
 * GH #390: the UNIT-level analogue of `closedUp`, for a deleted LIST ITEM's surviving-context
 * proof -- removing one item from the middle of a list never moves the containing list BLOCK, so
 * `closedUp` (block-granularity) never sees anything change. `textUnits()` already flattens
 * paragraphs/headings/list items into one ordered, by-text sequence (the same one every other
 * family already reads list items through); this checks adjacency IN THAT sequence instead.
 * `prevText`/`nextText` are plain text (or null for a document edge), matching `textUnits()`'s own
 * `.prev`/`.next` convention (already normalized, '' re-mapped to null by the caller).
 */
function unitClosedUp(primary, prevText, nextText) {
  const units = textUnits(primary);
  if (prevText === null && nextText === null) return units.length === 0;
  if (prevText === null) return units.length > 0 && norm(units[0].text) === norm(nextText);
  if (nextText === null) return units.length > 0 && norm(units[units.length - 1].text) === norm(prevText);
  for (let i = 0; i + 1 < units.length; i += 1) if (norm(units[i].text) === norm(prevText) && norm(units[i + 1].text) === norm(nextText)) return true;
  return false;
}

/**
 * GH #413 (P1, ELES HIBA): does deleting/moving `node` (a paragraph, heading, or -- GH #390 -- a
 * list item; all carry their own `sectionIndex`, inventory.cjs's per-unit attach) remove a
 * NON-FINAL section's own closing sectPr? OOXML: every section but the last owns its sectPr in the
 * w:pPr of its own LAST paragraph; the final section's sectPr lives on w:body, no paragraph carries
 * it -- so deleting/moving away the LAST paragraph of a non-final section silently merges it into
 * the one after it (measured LIVE: a two-section fixture's section 0 closer, deleted, left ONE
 * section in the stored document -- section 0's own orientation/columns/footer gone).
 *
 * The signal is the per-unit `sectionIndex` (docx-driver.cjs's sectionIndexOf, GH #313 R2 -- a
 * VALUE chain-walk, never an identity compare: see that function's own comment on why the earlier
 * closingBlockIndex field was removed), read the SAME way section-break-insert.cjs's own
 * `nextIndexedBlockAfter` already does for the sibling "does this anchor already close a boundary"
 * question -- here over `textUnits()` instead of `blocksOf()` alone, so a closing LIST ITEM (GH
 * #390: a list item is a released delete_paragraph target) is covered too, not just a plain
 * paragraph/heading.
 *
 * Fail-closed on every unreadable signal (document.sections entirely unread, this unit's own
 * sectionIndex unread, the unit not locatable among the ordered units, or no later unit with a
 * readable index to confirm where the boundary sits): none of these can be told apart from the
 * risky case from here, so none of them APPLY. Only a genuinely single/no-section document, or a
 * unit provably NOT the last readable one in a NON-final section, is safe.
 */
function closesSectionBoundary(primary, node) {
  const sections = primary && primary.document && Array.isArray(primary.document.sections) ? primary.document.sections : null;
  if (!sections) return true; // the document's section structure is entirely unread -- cannot prove this is safe
  if (sections.length < 2) return false; // genuinely one section (or zero): nothing to merge into
  const idx = node && node.sectionIndex;
  if (!Number.isInteger(idx)) return true; // can't prove this unit isn't the closer
  if (idx >= sections.length - 1) return false; // the FINAL section's sectPr lives on w:body, not on any paragraph
  const units = textUnits(primary);
  const i = units.findIndex(u => u.node === node);
  if (i < 0) return true; // can't locate it among the ordered units
  for (let j = i + 1; j < units.length; j += 1) {
    const nextIdx = units[j].node && units[j].node.sectionIndex;
    if (Number.isInteger(nextIdx)) return nextIdx > idx; // a later unit still in section `idx` -> not the closer; a higher one -> it was
  }
  return true; // idx is not the final section, yet no later readable unit confirms where the boundary sits
}

/**
 * GH #413 (L1 defense in depth): the document's section STRUCTURE -- section count and each
 * section's own page-setup/columns and which header/footer parts exist -- read the same way
 * page-setup.cjs/header-footer.cjs already read it (`primary.document.sections`). delete_paragraph
 * and move_paragraph are not section operations (that is a different capability, #382); if this
 * structure differs before/after, the operation merged/split sections regardless of what the
 * surviving-context proof says about the moved/deleted text itself.
 *
 * titlePage/evenAndOdd are DELIBERATELY excluded: their own read is a Word /3 Bridge capability
 * (propertyQuery's own `sectionVariantState` comment), independently measured to flip between two
 * reads with no write between them (the same class of noise tablesContent's own comment documents
 * for gridCalc) -- comparing them here would fail this check on unrelated bridge noise, not on
 * anything this family's own write did.
 */
function sectionsStructuralCensus(primary) {
  const sections = primary && primary.document && Array.isArray(primary.document.sections) ? primary.document.sections : null;
  if (!sections) return null;
  const present = part => part !== null;
  return sections.map(s => ({
    pageWidth: s.pageWidth, pageHeight: s.pageHeight, margins: s.margins,
    columnsCount: s.columnsCount, columnsSpaces: s.columnsSpaces, startPageNumber: s.startPageNumber, type: s.type,
    header: { default: present(s.header.default), even: present(s.header.even), title: present(s.header.title) },
    footer: { default: present(s.footer.default), even: present(s.footer.even), title: present(s.footer.title) },
  }));
}

/** Unreadable on either side counts as NOT proven unchanged -- a required proof that cannot run fails. */
const sameSectionsStructure = (a, b) => !!a && !!b && JSON.stringify(a) === JSON.stringify(b);

// ---- classify ----------------------------------------------------------------------------------

/**
 * GH #479 U3 (reusing the U1 mechanism, past text.cjs's own resolution -- inventory.cjs's
 * `pendingRevisionCarryAt`, never a new mechanism): does an insert_paragraph_before/after op's
 * own ANCHOR -- the SAME block `classifyInsert` already resolves via
 * `resolveKind(primary, subjectSelector(op, { positional: false }))` -- carry one of the
 * document's pending revisions. Named `rewriteTargetCarriesPendingRevision` (the family-
 * interface method name `adapterTrackChangesGate` reads, unchanged across every family that
 * implements it) even though this family's own subject here is an anchor, not a rewrite target
 * -- the SAME boolean/null contract, resolution-independent from this point on.
 *
 * GH #479 U4 (this card's own next opening, per its MI A KIMENET: "a CEL -- torles: a torolt
 * bekezdes; mozgatas: a mozgatott bekezdes ES a horgony -- bizonyithatoan NEM hordoz fuggo
 * valtozast"): `delete_paragraph` checks its own resolved subject the SAME way; `move_paragraph_
 * before`/`move_paragraph_after` check BOTH the source AND the destination -- carrying EITHER
 * refuses, both must be provably clean to let the write through. Resolution mirrors each
 * intent's own `classifyInner` branch exactly (`resolveDeleteSubject`/`resolveKind` with the
 * SAME positional convention), so this gate is asking about the EXACT target the write would act
 * on, never a different one.
 *
 * NAMED BOUNDARY (not a guess): a `delete_paragraph` whose subject resolves to a LIST ITEM (no
 * top-level `blockIndex` of its own -- `pendingRevisionCarryAt` cannot place it) stays at the
 * UNCONDITIONAL blanket refusal, the SAME as before this round -- list items are out of this
 * round's own scope (the card's own wording: "a torolt bekezdes", a paragraph).
 */
function diagnosePendingRevisionGate(primary, op) {
  if (INSERT[op.intent]) {
    const selector = subjectSelector(op, { positional: false });
    const anchor = resolveKind(primary, selector);
    // GH #479 U3 v3 (a LIVE finding): the SAME fix as
    // formatting.cjs's own diagnosePendingRevisionGate (comment there has the full reasoning) --
    // an anchor selector that does not resolve here (e.g. GH393DEL's own live text) previously
    // always reported `target-unresolved`, masking the pending-revisions cause behind this
    // family's own generic not-found message via adapter.cjs's r7 rule.
    const selText = selector && typeof selector.text === 'string' ? selector.text : '';
    const overlapReason = () => (selectorTextOverlapsPendingChange(primary.document, primary.blocks, selText) ? 'target-in-pending-change' : 'target-unresolved');
    if (!anchor.ok) return { carries: null, reason: overlapReason() };
    const blockIndex = blocksOf(primary).indexOf(anchor.target);
    if (blockIndex < 0) return { carries: null, reason: overlapReason() };
    return pendingRevisionCarryAt(primary.document, primary.blocks, blockIndex);
  }
  if (op.intent === 'delete_paragraph') {
    const selector = subjectSelector(op);
    const r = resolveDeleteSubject(primary, selector);
    const selText = selector && typeof selector.text === 'string' ? selector.text : '';
    const overlapReason = () => (selectorTextOverlapsPendingChange(primary.document, primary.blocks, selText) ? 'target-in-pending-change' : 'target-unresolved');
    if (!r.ok) return { carries: null, reason: overlapReason() };
    if (r.listItem) return { carries: null, reason: 'target-unresolved' }; // named boundary, see header comment
    const blockIndex = blocksOf(primary).indexOf(r.target);
    if (blockIndex < 0) return { carries: null, reason: overlapReason() };
    return pendingRevisionCarryAt(primary.document, primary.blocks, blockIndex);
  }
  if (MOVE[op.intent]) {
    const srcSelector = subjectSelector(op, { positional: false });
    const src = resolveKind(primary, srcSelector);
    const srcText = srcSelector && typeof srcSelector.text === 'string' ? srcSelector.text : '';
    const srcOverlapReason = () => (selectorTextOverlapsPendingChange(primary.document, primary.blocks, srcText) ? 'target-in-pending-change' : 'target-unresolved');
    if (!src.ok) return { carries: null, reason: srcOverlapReason() };
    const srcIndex = blocksOf(primary).indexOf(src.target);
    if (srcIndex < 0) return { carries: null, reason: srcOverlapReason() };
    const srcCarry = pendingRevisionCarryAt(primary.document, primary.blocks, srcIndex);
    if (srcCarry.carries !== false) return srcCarry; // true, or an unresolved pending-change location -- named by the SOURCE's own diagnosis, destination not checked

    const dstSelector = contextFree(op.destinationSelector);
    const dst = resolveKind(primary, dstSelector);
    const dstText = dstSelector && typeof dstSelector.text === 'string' ? dstSelector.text : '';
    const dstOverlapReason = () => (selectorTextOverlapsPendingChange(primary.document, primary.blocks, dstText) ? 'target-in-pending-change' : 'target-unresolved');
    if (!dst.ok) return { carries: null, reason: dstOverlapReason() };
    const dstIndex = blocksOf(primary).indexOf(dst.target);
    if (dstIndex < 0) return { carries: null, reason: dstOverlapReason() };
    return pendingRevisionCarryAt(primary.document, primary.blocks, dstIndex);
  }
  return { carries: null, reason: 'target-unresolved' };
}

function rewriteTargetCarriesPendingRevision(primary, op) {
  return diagnosePendingRevisionGate(primary, op).carries;
}

/**
 * GH #418 v2: a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from this family's own
 * classifyInner() (e.g. a feature-specific unreadable-list refusal) always wins -- the
 * document-wide tracked-changes check only overrides a result that was about to let a
 * write through (APPLY/SATISFIED). This still refuses EVERY dispatch on a document whose
 * track-changes state is unobservable or carries a pending revision (paragraph-lookup.cjs's
 * own header comment has the full reasoning), it just never masks a MORE specific existing
 * refusal with the generic one.
 *
 * GH #479 U3/U4 (reusing the U1 pattern verbatim -- text.cjs's own classify()):
 * `document-has-pending-revisions` is narrowed for every intent this family's own
 * `diagnosePendingRevisionGate` understands (insert's own anchor, delete's own subject,
 * move's own source AND destination) when it provably carries none of the document's pending
 * revisions -- scoped by adapter.cjs's own intent list (`PENDING_REVISIONS_DEFERRED_TO_FAMILY_
 * INTENTS`), not by a per-intent check in this function.
 */
function classify(primary, op) {
  const result = classifyInner(primary, op);
  if (result.state === 'SATISFIED') return result;
  if (result.state !== 'FAIL_CLOSED') {
    const trackGate = trackChangesRefusal(primary);
    if (trackGate) {
      const reason = trackGate.evidence && trackGate.evidence.reason;
      // GH #479 U5a: document-track-changes-on-unsupported is deferred to this family's own
      // classifyUnderTrackMode for insert_paragraph_before/insert_paragraph_after ONLY --
      // move_paragraph_before/move_paragraph_after stay at the blanket refusal below (U5b scope,
      // unchanged by this round). adapter.cjs's own
      // TRACK_MODE_DEFERRED_TO_FAMILY_PARAGRAPH_STRUCTURE_INTENTS never names move, so the
      // adapter-level gate already short-circuits before this classify() is ever reached for it;
      // this intent check is a second, explicit guard, the SAME defense-in-depth every other
      // intent-scoped branch in this family already uses (e.g. diagnosePendingRevisionGate's own
      // INSERT[op.intent] checks).
      // GH #479 U5a v3 (a LIVE finding -- the ROUND_N decision): delete_paragraph was REMOVED
      // from this branch -- MEASURED, LIVE, to dispatch an untracked, physical delete under
      // track mode on this engine (whole-paragraph `ApiParagraph.Delete()`: freshBlockCount
      // 10 -> 9, no new pending deletion at all), never the "paragraph stays, pending-deleted"
      // shape this card wanted. Deferred to a SEPARATE, future unit (U5c) to measure a different
      // engine mechanism (a RANGE-level delete) before building on it.
      //
      // GH #479 U5c (a LIVE finding -- the deferred measurement is in): delete_paragraph REJOINS
      // this branch, through its own `classifyDelete`'s resolved subject -- EXCEPT a subject that
      // resolves to a LIST ITEM, which stays at the UNCONDITIONAL blanket refusal below (out of
      // this round's own scope, the SAME boundary `diagnosePendingRevisionGate`'s own header
      // comment already draws for the OFF-track-mode pending-revisions gate; checked here,
      // directly, rather than left to `classifyUnderTrackMode`/`diagnosePendingRevisionGate`'s own
      // list-item branch, which would otherwise surface as `document-has-pending-revisions`, a
      // DIFFERENT named reason than the blanket one this boundary is meant to keep).
      if (reason === 'document-track-changes-on-unsupported') {
        if (INSERT[op.intent]) return classifyUnderTrackMode(primary, op, result);
        if (op.intent === 'delete_paragraph') {
          const subject = resolveDeleteSubject(primary, subjectSelector(op));
          if (subject.ok && subject.listItem) return trackGate;
          return classifyUnderTrackMode(primary, op, result);
        }
        return trackGate;
      }
      if (reason !== 'document-has-pending-revisions') return trackGate;
      const diagnosis = diagnosePendingRevisionGate(primary, op);
      if (diagnosis.carries === false) return result;
      const diagnosisFields = { ...diagnosis };
      delete diagnosisFields.carries;
      return { ...trackGate, evidence: { ...trackGate.evidence, targetRevisionGate: diagnosisFields } };
    }
  }
  return result;
}

/**
 * GH #479 U5a (Track Changes 10/10 follow-up, parent #467): reached only when classifyInner()
 * already said APPLY (SATISFIED/FAIL_CLOSED from classifyInner are handled by classify() above,
 * before this is ever called) AND the document's track mode is on, for insert_paragraph_before/
 * insert_paragraph_after (classify()'s own intent check, above). GH #479 U5c (a LIVE finding):
 * delete_paragraph reaches here too, EXCEPT a subject resolving to a list item (classify()'s own
 * check, above, before this is called -- see adapter.cjs's own header comment on
 * TRACK_MODE_DEFERRED_TO_FAMILY_PARAGRAPH_STRUCTURE_INTENTS for the full reasoning on both
 * rounds). One gate, then the SAME dispatch classifyInner already decided -- the write mechanism
 * changes (resolve()/lower(), below), never the target-selection rules this function would
 * otherwise have to re-derive:
 *
 *   The U1 rule, reused verbatim via diagnosePendingRevisionGate (the SAME function U3/U4 already
 *   extended to cover insert's own anchor): a target that carries one of the document's EXISTING
 *   pending revisions stays refused (document-has-pending-revisions) -- tracking the NEW edit
 *   does not make disturbing an UNRELATED EXISTING one safe. A target that could not be resolved
 *   at all (`carries === null`) stays refused too, the SAME fail-closed direction every other
 *   U1-descended check in this card takes.
 *
 * Otherwise (`carries === false`, a provably clean anchor): this returns classifyInner's OWN
 * already-computed APPLY verbatim (never a second, independently re-derived resolution of the
 * SAME target classifyInner already resolved -- this fleet's own "two measurements, one truth"
 * risk) -- resolve()/lower() (below) separately detect track mode is on and route the dispatch
 * through this family's OWN tracked write mechanism (trackedInsertBody), LIVE-measured to fit
 * (unlike track-insert.cjs/track-delete.cjs, which operate on a substring inside an EXISTING
 * paragraph, never on a whole paragraph BLOCK) rather than a new write mechanism invented here.
 */
function classifyUnderTrackMode(primary, op, result) {
  const diagnosis = diagnosePendingRevisionGate(primary, op);
  if (diagnosis.carries !== false) {
    const diagnosisFields = { ...diagnosis };
    delete diagnosisFields.carries;
    return { state: 'FAIL_CLOSED', evidence: { reason: 'document-has-pending-revisions', targetRevisionGate: diagnosisFields } };
  }
  return result;
}

/** GH #479 U5a: the SAME field paragraph-lookup.cjs's own `trackChangesRefusal` reads
 * (`primary.document.trackChanges.trackModeOn`) -- never re-derived, read directly, the SAME
 * helper text.cjs's own `isTrackModeOn` (GH #479 U2) already defines for the identical purpose,
 * duplicated here rather than imported because neither family exports it (a shared helper across
 * two unrelated families is not this round's own scope). */
function isTrackModeOn(primary) {
  return !!(primary && primary.document && primary.document.trackChanges && primary.document.trackChanges.trackModeOn === true);
}

/** GH #479 U5a: the target's own `engineInternalId`, when it resolves to a real one (never
 * 'UNOBSERVABLE:...') -- the SAME paragraph-binding track-delete.cjs's/track-insert.cjs's own
 * verifyPrimitive already uses, so an unrelated pending change bearing the SAME text in a
 * DIFFERENT paragraph can never satisfy this family's own tracked-write verification. */
function engineIdOf(target) {
  return target && typeof target.engineInternalId === 'string' && target.engineInternalId.indexOf('UNOBSERVABLE:') !== 0 ? target.engineInternalId : null;
}

function trackedListOf(primary) {
  return trackedChangesListOf((primary && primary.document) || null, (primary && primary.blocks) || []);
}

function classifyInner(primary, op) {

  if (INSERT[op.intent]) return classifyInsert(primary, op, INSERT[op.intent]);
  if (op.intent === 'delete_paragraph') return classifyDelete(primary, op);
  return classifyMove(primary, op, MOVE[op.intent]);
}

const usesOrdinal = sel => !!sel && (sel.sectionHeading !== undefined || sel.paragraphOrdinal !== undefined);

/**
 * M5 gate 3 (source proven LIVE: m5-srcdiff run ...61251a): an insert anchored by sectionHeading +
 * paragraphOrdinal N. The anchor's ordinal SHIFTS with the write, so the terminal position is stated
 * as ordinals of the same section: before -> the new paragraph IS ordinal N and the anchor N+1; after
 * -> the anchor stays N and the new paragraph is N+1. Stronger than the source ("the text is present
 * once"): the position is proven, and a selector precondition is re-checked on the anchor.
 */
function ordinalTerminal(primary, op, side) {
  const n = op.selector.paragraphOrdinal;
  const at = k => resolveStableTarget(primary, { sectionHeading: op.selector.sectionHeading, paragraphOrdinal: k });
  const produced = at(side === 'before' ? n : n + 1);
  const anchor = at(side === 'before' ? n + 1 : n);
  const pre = !op.precondition || (anchor.ok && norm(anchor.target.text) === norm(op.precondition.text));
  const ok = produced.ok && norm(produced.target.text) === norm(op.text) && anchor.ok && pre;
  return { ok, anchorText: anchor.ok ? anchor.target.text : null, preconditionHolds: pre };
}

function classifyInsert(primary, op, side) {
  if (usesOrdinal(op.selector)) {
    const produced = indexesOf(primary, op.text);
    if (produced.length > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'insert-produced-text-ambiguous', count: produced.length } };
    if (produced.length === 0) {
      const a = resolveKind(primary, contextFree(op.selector));
      if (!a.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `insert-anchor-${String(a.ambiguity).toLowerCase().replace(/_/g, '-')}` } };
      return { state: 'APPLY', evidence: { anchor: a.target.text, side, ordinal: op.selector.paragraphOrdinal } };
    }
    const t = ordinalTerminal(primary, op, side);
    if (t.ok) return { state: 'SATISFIED', evidence: { text: op.text, anchor: t.anchorText, side, proof: 'fresh-live-ordinal-terminal-position' } };
    return { state: 'FAIL_CLOSED', evidence: { reason: t.preconditionHolds ? 'insert-produced-text-in-wrong-position' : 'insert-anchor-precondition-mismatch-at-terminal', side } };
  }
  const anchor = resolveKind(primary, subjectSelector(op, { positional: false }));
  if (!anchor.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `insert-anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` } };
  // GH #387: an anchor that is the document's SOLE paragraph with no addressable text (the GH #307
  // "empty document" shape -- a brand-new document's own first paragraph) cannot be located by
  // EXACT_PARAGRAPH_LOOKUP's in-editor search: the live-view text this JS side resolved the anchor
  // from carries the paragraph's own trailing end-of-paragraph artifact (measured LIVE, GH #307
  // probe: "\r\n", not the normalized ""), while the in-editor lookup strips exactly that trailing
  // artifact off its own GetText() before comparing -- the two sides disagree on the literal string,
  // `exactParagraphOf` finds nothing, and the command's own `if (!anchor) return;` makes the whole
  // write a silent no-op: DISPATCHED_OUTCOME_UNKNOWN, nothing landed (LIVE run 73f630, T1 naiveFill).
  // Refused here, NAMED, before any dispatch, rather than left to resolve into that uncertainty --
  // the measured, reliable way to populate this exact paragraph is rewrite_paragraph with
  // `{ emptyDocument: true }` (GH #307), which never searches for an anchor by text at all.
  if (blocksOf(primary).length === 1 && anchor.target.kind === 'paragraph' && norm(blockText(anchor.target)) === '') {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'insert-anchor-empty-document-use-rewrite-paragraph-empty-document' } };
  }
  const produced = indexesOf(primary, op.text);
  if (produced.length > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'insert-produced-text-ambiguous', count: produced.length } };
  if (produced.length === 0) return { state: 'APPLY', evidence: { anchor: anchor.target.text, side } };
  const anchorIndex = blocksOf(primary).indexOf(anchor.target);
  if (adjacent(produced[0], anchorIndex, side)) {
    return { state: 'SATISFIED', evidence: { text: op.text, anchor: anchor.target.text, side, proof: 'fresh-live-directional-adjacency' } };
  }
  return { state: 'FAIL_CLOSED', evidence: { reason: 'insert-produced-text-in-wrong-position', anchor: anchor.target.text, side } };
}

function classifyDelete(primary, op) {
  const r = resolveDeleteSubject(primary, subjectSelector(op));
  if (r.ok) {
    // GH #413 (P1, ELES HIBA): a paragraph (or list item) that carries its own section's closing
    // sectPr merges two sections into one when deleted -- delete_paragraph does not create or
    // remove sections (that is a different capability, #382); refused here, named, before any
    // dispatch, ahead of every other check below (a surviving-context proof on the TEXT says
    // nothing about the SECTION STRUCTURE this delete would also change).
    if (closesSectionBoundary(primary, r.target)) {
      return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-target-carries-section-break' } };
    }
    const sel = op.selector || {};
    // GH #489 U2c (LIVE-measured, U1's own C1/C2 technique probe: ApiParagraph.Delete() and
    // doc.RemoveElement() on a list's SOLE remaining item both WORKS -- no empty paragraph is left
    // where the item was, the list itself is simply gone from a fresh read, the rest of the
    // document is untouched). Deleting a list's LAST remaining item is released, the SAME way as
    // any other list item (`deleteBody`, unchanged -- `ApiParagraph.Delete()` via `exactParagraph`,
    // GH #390's own mechanism, never special-cased by item count). The GH #390 era's own blanket
    // refusal here ("not measured/released") is superseded by that measurement -- NOT because the
    // engine behaviour changed. NAMED, left as-is (not a defect to fix): the list's own numbering
    // DEFINITION (word/numbering.xml) survives unreferenced by any paragraph afterward -- U1's own
    // finding is that Word's own save leaves the SAME orphan, so this family does not clean it up
    // either. A list item has no block-level document edge, so the GH #321 edge-sentinel check
    // right below (which indexes into `blocksOf`) does not apply to it at all.
    if (r.listItem) {
      return { state: 'APPLY', evidence: { text: r.target.text } };
    }
    // GH #321: an empty `before` / `after` names the document EDGE. The resolver filters on a non-empty neighbour only, so the edge is
    // proven here, BEFORE dispatch: a wrong '' is refused with 0 writes (it used to apply, save and only then report ok:false). Both
    // sides empty would delete the document's only paragraph -- not released.
    if (sel.before === '' || sel.after === '') {
      if (sel.before === '' && sel.after === '') return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-only-paragraph-not-released' } };
      const blocks = blocksOf(primary);
      const index = blocks.indexOf(r.target);
      if (sel.before === '' && index !== 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-target-not-at-document-start' } };
      if (sel.after === '' && index !== blocks.length - 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-target-not-at-document-end' } };
    }
    return { state: 'APPLY', evidence: { text: r.target.text } };
  }
  // GH #390: a list item PRESENT under the wrong claimed neighbours -- a genuine selector mismatch,
  // named precisely (not the generic "unsupported unit" message below, which would say list items
  // are not supported at all -- they are, just not under this context).
  if (r.ambiguity === 'LIST_ITEM_CONTEXT_MISMATCH') return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-target-list-item-context-mismatch' } };
  if (r.ambiguity === 'AMBIGUOUS') return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-target-ambiguous', candidates: r.candidates } };
  if (r.ambiguity !== 'NOT_FOUND') return { state: 'FAIL_CLOSED', evidence: { reason: `delete-target-${String(r.ambiguity).toLowerCase()}` } };
  // Absent. SATISFIED only if the task's own context proves the deletion: the neighbours it named are
  // adjacent now. Without both anchors an absent text proves nothing (a typo is absent too).
  const sel = op.selector || {};
  // GH #293 N5 (LIVE finding, docs/evidence/gh293-n5-word-shared-abstractnum-run3-false-delete-satisfied-20261022.json): "not found" here
  // means "not a released target kind" -- a LIST ITEM (or a table cell) with this exact text is still in the document, and the containment
  // context check below matched the whole list block, reporting a deletion that never happened. Present in any text unit -> never SATISFIED.
  // GH #390: a list item is now a released target kind -- but resolveDeleteSubject already returned it ok:true (above) or a named
  // LIST_ITEM_CONTEXT_MISMATCH (also handled above), so reaching THIS check with present.kind === 'list_item' means an AMBIGUOUS one
  // (more than one unit shares the text) -- still correctly unsupported: no disambiguation among same-text list items is released.
  const present = typeof sel.text === 'string' ? textUnits(primary).find(u => norm(u.text) === norm(sel.text)) : null;
  if (present) return { state: 'FAIL_CLOSED', evidence: { reason: `delete-target-present-as-an-unsupported-unit:${present.kind}` } };
  if (typeof sel.before !== 'string' || typeof sel.after !== 'string') {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-terminal-identity-insufficient-selector' } };
  }
  const blocks = blocksOf(primary);
  const snip = b => norm(blockText(b)).slice(0, 80);
  const matchBefore = b => (sel.before === '' ? b === null : !!b && snip(b).includes(norm(sel.before)));
  const matchAfter = b => (sel.after === '' ? b === null : !!b && snip(b).includes(norm(sel.after)));
  let found = 0;
  for (let i = -1; i < blocks.length; i += 1) {
    const a = i >= 0 ? blocks[i] : null;
    const b = i + 1 < blocks.length ? blocks[i + 1] : null;
    if (a === null && b === null) continue;
    if (matchBefore(a) && matchAfter(b)) found += 1;
  }
  if (found === 1) return { state: 'SATISFIED', evidence: { text: sel.text, proof: 'fresh-live-surviving-context-adjacent' } };
  if (found > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-surviving-context-ambiguous' } };
  // GH #390: a deleted LIST ITEM's neighbours never show up as a block-level closing-up (the
  // containing list block itself never moves) -- tried only as a FALLBACK, after the block-level
  // scan above found NOTHING, so a plain-paragraph document (where the unit sequence is identical
  // to the block sequence) never double-counts the same adjacency on both scans.
  const units = textUnits(primary);
  const matchBeforeU = t => (sel.before === '' ? t === null : t !== null && norm(t).includes(norm(sel.before)));
  const matchAfterU = t => (sel.after === '' ? t === null : t !== null && norm(t).includes(norm(sel.after)));
  let foundU = 0;
  for (let i = -1; i < units.length; i += 1) {
    const a = i >= 0 ? units[i].text : null;
    const b = i + 1 < units.length ? units[i + 1].text : null;
    if (a === null && b === null) continue;
    if (matchBeforeU(a) && matchAfterU(b)) foundU += 1;
  }
  if (foundU === 1) return { state: 'SATISFIED', evidence: { text: sel.text, proof: 'fresh-live-surviving-context-adjacent-unit-level' } };
  return { state: 'FAIL_CLOSED', evidence: { reason: foundU ? 'delete-surviving-context-ambiguous' : 'delete-surviving-context-not-found' } };
}

function classifyMove(primary, op, side) {
  const src = resolveKind(primary, subjectSelector(op, { positional: false }));
  if (!src.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `move-target-${String(src.ambiguity).toLowerCase()}` } };
  // GH #413: the same section-closing guard as delete -- Copy()+Delete() removes the sectPr from
  // the source position exactly the same way a plain delete would (and may plant it somewhere
  // structurally wrong at the destination); refused here, before any dispatch.
  if (closesSectionBoundary(primary, src.target)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'move-source-carries-section-break' } };
  }
  const dst = resolveKind(primary, contextFree(op.destinationSelector));
  if (!dst.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `move-destination-${String(dst.ambiguity).toLowerCase()}` } };
  if (sameBlock(src.target, dst.target)) return { state: 'FAIL_CLOSED', evidence: { reason: 'move-source-equals-destination' } };
  const blocks = blocksOf(primary);
  if (adjacent(blocks.indexOf(src.target), blocks.indexOf(dst.target), side)) {
    return { state: 'SATISFIED', evidence: { text: src.target.text, destination: dst.target.text, side, proof: 'fresh-live-directional-adjacency' } };
  }
  return { state: 'APPLY', evidence: { text: src.target.text, destination: dst.target.text, side } };
}

// ---- resolve / lower -----------------------------------------------------------------------------

/**
 * Resolve against the FRESH targeting observation. A `selector.ref` names an earlier operation's
 * semantic result: its text comes from the ref evidence and must equal the planned `op.refText`.
 * For a move, the destination is resolved in the same observation and returned with the target.
 */
function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation || {};
  let sel = selector;
  if (selector && selector.ref !== undefined) {
    const ref = ctx.refs && ctx.refs[selector.ref];
    const text = ref && ref.evidence && ref.evidence.text;
    if (typeof text !== 'string') return { ok: false, target: null, selector, ambiguity: 'REF_WITHOUT_TEXT' };
    if (typeof op.refText === 'string' && norm(op.refText) !== norm(text)) return { ok: false, target: null, selector, ambiguity: 'REF_RESULT_MISMATCH' };
    sel = { text };
  } else if (INSERT[op.intent] || MOVE[op.intent]) {
    sel = contextFree(selector);
  }
  // GH #390: delete_paragraph's subject may be a list item -- resolveDeleteSubject is the ONLY
  // branch that looks for one (every other intent's subject is a block, resolveKind unchanged).
  const r = op.intent === 'delete_paragraph' ? resolveDeleteSubject(primary, sel) : resolveKind(primary, sel);
  if (!r.ok || !MOVE[op.intent]) {
    // GH #479 U5a: tag the resolved target so lower() (which has no `primary` of its own) can
    // pick the tracked write path -- the SAME isTrackModeOn() read classify()'s own
    // trackChangesRefusal call already relies on, re-derived here at the EXECUTION-time
    // resolution path (the "classify must re-resolve what execution approved" pairing text.cjs's
    // own resolve() already documents for its own `__trackedDelegate` tag, GH #479 U2). Move
    // stays out of this round's scope (classify() never reaches APPLY for it under track mode in
    // the first place -- see adapter.cjs's own gate), so this branch is correctly unreachable for
    // it. GH #479 U5c (a LIVE finding): delete_paragraph joins insert here -- `!r.listItem` mirrors
    // classify()'s own list-item boundary (a list-item target never reaches APPLY under track
    // mode any more, so `resolve()` is never even called for that case in practice; checked here
    // too, defensively, the SAME "never trust a prior stage's own gate alone" discipline this
    // file's own `resolveDeleteSubject`/`classifyDelete` pairing already follows elsewhere).
    if (r.ok && (INSERT[op.intent] || (op.intent === 'delete_paragraph' && !r.listItem)) && isTrackModeOn(primary)) {
      return { ...r, target: { ...r.target, __trackedWrite: true } };
    }
    return r;
  }
  const dst = resolveKind(primary, contextFree(op.destinationSelector));
  if (!dst.ok) return { ok: false, target: null, selector, ambiguity: `DESTINATION_${dst.ambiguity}` };
  if (sameBlock(r.target, dst.target)) return { ok: false, target: null, selector, ambiguity: 'SOURCE_EQUALS_DESTINATION' };
  return { ok: true, target: { ...r.target, destination: dst.target }, selector, ambiguity: null };
}

function lower(op, target) {
  const sourceText = String(target.text || '');
  if (INSERT[op.intent]) {
    // GH #479 U5a: resolve()'s own `__trackedWrite` tag -- dispatch via this family's own
    // tracked write mechanism (trackedInsertBody, below), never the untracked insertBody.
    if (target.__trackedWrite === true) {
      return { kind: 'callCommand', body: trackedInsertBody(sourceText, INSERT[op.intent], op.text),
        meta: Object.freeze({ family: 'paragraph', action: 'insertTracked', sourceText, side: INSERT[op.intent], text: op.text, sessionAuthor: true, publicReceipt: true }) };
    }
    return { kind: 'callCommand', body: insertBody(sourceText, INSERT[op.intent], op.text),
      meta: Object.freeze({ family: 'paragraph', action: 'insert', sourceText, side: INSERT[op.intent], text: op.text }) };
  }
  if (op.intent === 'delete_paragraph') {
    // GH #479 U5c (a LIVE finding): resolve()'s own `__trackedWrite` tag -- dispatch via this
    // family's own tracked write mechanism (trackedDeleteBody, below, a RANGE-level delete,
    // NEVER `ApiParagraph.Delete()` -- see trackedDeleteBody's own header comment for why), never
    // the untracked deleteBody.
    if (target.__trackedWrite === true) {
      return { kind: 'callCommand', body: trackedDeleteBody(sourceText),
        meta: Object.freeze({ family: 'paragraph', action: 'deleteTracked', sourceText, sessionAuthor: true, publicReceipt: true }) };
    }
    return { kind: 'callCommand', body: deleteBody(sourceText), meta: Object.freeze({ family: 'paragraph', action: 'delete', sourceText }) };
  }
  const destinationText = String(target.destination.text || '');
  return { kind: 'callCommand', body: moveBody(sourceText, MOVE[op.intent], destinationText),
    meta: Object.freeze({ family: 'paragraph', action: 'move', sourceText, side: MOVE[op.intent], destinationText }) };
}

// The three editor commands re-express coedit-docx-paragraph-operations.cjs:15-18 (same API calls).
const exactParagraph = `${EXACT_PARAGRAPH_LOOKUP}
  const exactParagraph = t => exactParagraphOf(t);`;

function insertBody(sourceText, side, text) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return;${exactParagraph}
  const anchor = exactParagraph(${JSON.stringify(sourceText)});
  if (!anchor) return;
  const paragraph = Api.CreateParagraph();
  paragraph.AddText(${JSON.stringify(text)});
  anchor.InsertParagraph(paragraph, ${JSON.stringify(side)}, true);
} catch (_) {}
`;
}

function deleteBody(sourceText) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return;${exactParagraph}
  const target = exactParagraph(${JSON.stringify(sourceText)});
  if (!target) return;
  target.Delete();
} catch (_) {}
`;
}

/**
 * GH #479 U5a: the SAME document-global SetTrackRevisions(true)->op->restore bracket GH
 * #474/#475/#476 already proved LIVE at the run/range level (see track-insert.cjs's own header
 * comment for the full A/B measurement and the no-author-argument decision), applied here to the
 * SAME paragraph-level Api.CreateParagraph()/anchor.InsertParagraph() calls insertBody() above
 * already uses -- not a new engine mechanism, measured at the WHOLE-PARAGRAPH level for the first
 * time by this round's own LIVE harness (ROUND_M). The anchor lookup (EXACT_PARAGRAPH_LOOKUP's
 * own exactParagraphOf) is UNCHANGED from insertBody(); only the bracket and the returned receipt
 * shape (named `{ ok, reason, stage }`, this family's FIRST publicReceipt-shaped command, the
 * SAME shape track-insert.cjs's own commandBody already returns) are new.
 *
 * `anchor.InsertParagraph(paragraph, side, true)`'s own return value is NOT measured by
 * insertBody() above (a fire-and-forget `try {} catch(_) {}` this round does not touch) or by any
 * prior card -- here it is checked the SAME TOLERANT way GH #474 v6/#475/#476 already check
 * AddText/Delete's own return value (`true`, OR an object whose GetClassType() names the
 * inserted node -- 'paragraph' is the shape the Builder docs state for InsertParagraph's own
 * return; `undefined` is ALSO accepted, the SAME as this file's own untracked insertBody never
 * checking it at all, since no prior measurement on THIS engine proves it returns anything).
 * Never re-guessed: a FOURTH shape names itself (`insertedType`/`insertedClass`) in the refusal
 * rather than being silently accepted or leaking the raw object -- the SAME discipline every
 * other tracked primitive's commandBody in this adapter already follows.
 */
function trackedInsertBody(sourceText, side, text) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };${exactParagraph}
  const anchor = exactParagraph(${JSON.stringify(sourceText)});
  if (!anchor) return { ok: false, reason: 'insert-paragraph-tracked-anchor-not_found', stage: 'ANCHOR' };
  let wasTrackOn;
  try { wasTrackOn = doc.IsTrackRevisions(); } catch (err) { return { ok: false, reason: 'track-read-threw', stage: 'TRACK_READ', error: String(err).slice(0, 200) }; }
  window.__eoCommandPhase = 'track-on';
  try { doc.SetTrackRevisions(true); } catch (err) { return { ok: false, reason: 'track-on-threw', stage: 'TRACK_ON', error: String(err).slice(0, 200), wasTrackOn }; }
  let insResult;
  try {
    window.__eoCommandPhase = 'insert';
    const paragraph = Api.CreateParagraph();
    paragraph.AddText(${JSON.stringify(text)});
    const inserted = anchor.InsertParagraph(paragraph, ${JSON.stringify(side)}, true);
    const insertedType = typeof inserted;
    let insertedClass = null;
    if (inserted && insertedType === 'object') {
      try { insertedClass = typeof inserted.GetClassType === 'function' ? inserted.GetClassType() : 'UNOBSERVABLE:no-GetClassType'; }
      catch (err) { insertedClass = 'UNOBSERVABLE:' + String(err).slice(0, 80); }
    }
    const insertedIsParagraph = insertedClass === 'paragraph';
    insResult = (inserted === true || inserted === undefined || insertedIsParagraph) ? { ok: true } : { ok: false, reason: 'insert-paragraph-tracked-refused', stage: 'INSERT', insertedType, insertedClass };
  } catch (err) {
    insResult = { ok: false, reason: 'insert-paragraph-tracked-threw', stage: 'INSERT', error: String(err).slice(0, 200) };
  }
  // The restore ALWAYS runs here, whatever insResult says -- the SAME never-skipped,
  // never-silently-swallowed restore discipline every other tracked primitive's commandBody uses.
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
    return { ok: false, reason: 'track-restore-failed', stage: 'TRACK_RESTORE', wasTrackOn, trackAfterRestore, error: restoreError, insertOutcome: insResult };
  }
  window.__eoCommandPhase = 'done';
  return insResult.ok ? { ok: true } : insResult;
} catch (err) { return { ok: false, reason: 'threw', stage: 'UNEXPECTED', error: String(err).slice(0, 200) }; }
`;
}

/**
 * GH #479 U5c (a LIVE finding): a whole-paragraph `ApiParagraph.Delete()` under track mode was
 * MEASURED (U5a v3's own ROUND_N) to be an UNTRACKED, physical delete on this engine -- never
 * tried again here. This instead applies the SAME document-global SetTrackRevisions(true)->
 * op->restore bracket GH #474/#475/#476 already proved LIVE, to `ApiRange.Delete()` over the
 * target's own FULL content range, `target.GetRange()` called with NO ARGUMENTS -- MEASURED
 * (a LIVE finding, two independent diagnostic rounds, both found the SAME shape) to cover the
 * paragraph's text AND its own paragraph mark together on this engine (the zero-argument shape
 * `GetRange(0, n)` -- the paragraph-lookup.cjs convention every OTHER intent in this family uses
 * -- was separately measured NOT to exclude the mark here, so `GetRange()` is used directly,
 * never `GetRange(0, n)`): the block stays a top-level element (never excised, unlike
 * `ApiParagraph.Delete()`), a NEW pending 'deletion' change carries the paragraph's own full
 * text, and a NEW 'ParaRem'-rawType change carries the paragraph mark's own deletion, both bound
 * to the SAME element. The anchor lookup (EXACT_PARAGRAPH_LOOKUP's own `exactParagraphOf`) is
 * UNCHANGED from `deleteBody()`; only the bracket and the returned receipt shape (this family's
 * second `publicReceipt`-shaped command, the SAME shape `trackedInsertBody` above already
 * returns) are new.
 *
 * `range.Delete()`'s own return value is checked the SAME TOLERANT way `track-delete.cjs`'s own
 * commandBody already checks `ApiRange.Delete()` on a substring range (`true`, OR an object
 * whose `GetClassType()` names a 'run') -- the SAME underlying engine method, reused rather than
 * re-guessed; a THIRD shape names itself (`deletedType`/`deletedClass`) in the refusal rather
 * than being silently accepted or leaking the raw object, the SAME discipline every other
 * tracked primitive's commandBody in this adapter already follows.
 */
function trackedDeleteBody(sourceText) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };${exactParagraph}
  const target = exactParagraph(${JSON.stringify(sourceText)});
  if (!target) return { ok: false, reason: 'delete-paragraph-tracked-target-not_found', stage: 'TARGET' };
  let range = null;
  try { range = target.GetRange(); } catch (err) { return { ok: false, reason: 'delete-paragraph-tracked-range-threw', stage: 'RANGE', error: String(err).slice(0, 200) }; }
  if (!range) return { ok: false, reason: 'delete-paragraph-tracked-range-returned-null', stage: 'RANGE' };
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
    delResult = (deleted === true || deletedIsRun) ? { ok: true } : { ok: false, reason: 'delete-paragraph-tracked-refused', stage: 'DELETE', deletedType, deletedClass };
  } catch (err) {
    delResult = { ok: false, reason: 'delete-paragraph-tracked-threw', stage: 'DELETE', error: String(err).slice(0, 200) };
  }
  // The restore ALWAYS runs here, whatever delResult says -- the SAME never-skipped,
  // never-silently-swallowed restore discipline every other tracked primitive's commandBody uses.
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

function moveBody(sourceText, side, destinationText) {
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return;${exactParagraph}
  const source = exactParagraph(${JSON.stringify(sourceText)});
  const destination = exactParagraph(${JSON.stringify(destinationText)});
  if (!source || !destination) return;
  const moved = source.Copy();
  if (!moved) return;
  if (!destination.InsertParagraph(moved, ${JSON.stringify(side)}, true)) return;
  source.Delete();
} catch (_) {}
`;
}

// ---- verification --------------------------------------------------------------------------------

/**
 * L1 from the FRESH after-state. The before-state is the fresh pre-mutation targeting observation
 * (the same one the operation was resolved in); nothing is carried from an earlier state.
 */
function verifyPrimitive(op, before, after) {
  // GH #479 U5a: the before-state's own track-mode flag decides which verification shape applies
  // -- the SAME `before.primary` isTrackModeOn() read classify()/resolve() already rely on,
  // re-derived at verify-time rather than cached from either of them (never trusting a flag the
  // dispatch side set, the SAME "fresh read" discipline this file's own resolve()/lower() pairing
  // already follows for `__trackedWrite`).
  if (INSERT[op.intent]) return isTrackModeOn(before.primary) ? verifyInsertTracked(op, before, after, INSERT[op.intent]) : verifyInsert(op, before, after, INSERT[op.intent]);
  // GH #479 U5c (a LIVE finding): delete_paragraph joins the SAME track-mode branch insert
  // already has -- a subject resolving to a list item never dispatches as __trackedWrite in the
  // first place (resolve()'s own comment), so isTrackModeOn(before.primary) alone, without a
  // list-item check here, is the correct, sufficient discriminator (the SAME shape INSERT above
  // already uses, unconditionally).
  if (op.intent === 'delete_paragraph') return isTrackModeOn(before.primary) ? verifyDeleteTracked(op, before, after) : verifyDelete(op, before, after);
  return verifyMove(op, before, after, MOVE[op.intent]);
}

/**
 * GH #479 U5a: the SAME physical-structure proof verifyInsert() above makes (the new paragraph
 * present exactly once, directionally adjacent to its anchor) -- a tracked insertion is STILL a
 * REAL new paragraph BLOCK, never excised or hidden, so the untracked shape's own structural
 * check is reused verbatim, not replaced. ADDED on top: a NEW pending 'insertion' change whose own
 * value is `op.text`, not already present before this operation ran (the SAME before/after
 * novelty discipline track-insert.cjs's own verifyPrimitive uses), bound to the newly-inserted
 * paragraph's own `engineInternalId` when that resolves (the GH #474 v8 paragraph-binding,
 * applied here) -- proving the insertion actually landed as a TRACKED one, not merely that track
 * mode happened to be on while an ordinary, untracked-looking write occurred.
 */
function verifyInsertTracked(op, before, after, side) {
  const anchor = resolveKind(before.primary, subjectSelector(op, { positional: false }));
  if (!anchor.ok) return { ok: false, evidence: { reason: 'anchor not resolvable in the before-state' } };
  const n = uniqueIndex(after.primary, op.text);
  const a = uniqueIndex(after.primary, anchor.target.text);
  const directional = n.ok && a.ok && adjacent(n.index, a.index, side);
  const beforeList = trackedListOf(before.primary);
  if (!beforeList) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable' } };
  const afterList = trackedListOf(after.primary);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable' } };
  const beforeIds = new Set(beforeList.changes.filter(c => c.identifier).map(c => c.identifier));
  const insertionMatches = afterList.changes.filter(c => c.type === 'insertion' && c.value === op.text && (!c.identifier || !beforeIds.has(c.identifier)));
  const targetBlock = resolveStableTarget(after.primary, { text: op.text });
  const targetEngineId = engineIdOf(targetBlock.ok ? targetBlock.target : null);
  const paragraphBound = targetEngineId !== null;
  const matches = paragraphBound ? insertionMatches.filter(c => c.object && c.object.engineInternalId === targetEngineId) : insertionMatches;
  const ok = directional && matches.length === 1;
  return { ok, evidence: { text: op.text, anchor: anchor.target.text, side, directional, matchCount: matches.length, paragraphBound } };
}

/**
 * GH #479 U5c (a LIVE finding): the mirror image of verifyInsertTracked() above, for a RANGE-
 * level tracked delete (trackedDeleteBody, above) instead of a tracked insertion. A tracked
 * delete is STILL a REAL paragraph BLOCK -- unlike the untracked verifyDelete() below, this never
 * checks "deleted text absent": `ApiParagraph.Delete()`'s own MEASURED (U5a v3) physical removal
 * is exactly the shape this family moved AWAY from for a tracked write, so re-using that check
 * here would always fail a correct tracked delete. Proven instead, from the FRESH after-state:
 *   (a) the target's own block, by `engineInternalId`, is STILL a top-level element (never
 *       excised -- the SAME physical-structure proof verifyInsertTracked makes for the new block
 *       it creates, applied here to the block this write is SUPPOSED to leave in place);
 *   (b) a NEW pending 'deletion' change carries the target's own FULL text, not already present
 *       before this operation ran (the SAME before/after novelty discipline verifyInsertTracked
 *       uses), bound to the target's own `engineInternalId` when that resolves;
 *   (c) a NEW 'ParaRem'-rawType change (inventory.cjs's own CHANGE_TYPE_OF only maps TextAdd/
 *       TextRem -- ParaRem surfaces as `type: 'other'`, located by `reviewedElement` rather than
 *       a run-text match, inventory.cjs's own r4 mechanism, unchanged by this round) is ALSO new,
 *       bound the SAME way -- proving the paragraph MARK's own deletion landed too, not only the
 *       text (the two-entry shape both diagnostic rounds measured LIVE).
 * Both (b) and (c) are required together: either alone would also pass a mechanism that tracked
 * only the text OR only the mark, never the whole-paragraph shape this round asked for.
 */
/**
 * GH #479 U5c v2 (a LIVE finding -- v1's own verify was structurally unable to pass, ever): a
 * tracked delete's own NEW 'deletion'/'ParaRem' rows resolve their `object` through inventory.
 * cjs's own reviewedElement-fallback path (`locateChangeBlockByReviewedElement`), whose
 * `engineInternalId` comes from the BLOCK's own `attachTo()` attachment -- TEXT-MATCH based, and
 * MEASURED LIVE (inventory.cjs's own GH #479 U2 v6 finding, quoted there verbatim: "can leave
 * `null` even when the raw engine genuinely has that id for a block ... measured: a track-mode
 * pending-deletion paragraph") to come back `null` for EXACTLY this paragraph -- the one that is
 * itself the subject of the pending change this function is trying to verify. v1 bound both rows
 * to `object.engineInternalId === targetEngineId`, which can therefore never match a CORRECT
 * tracked delete: `object.engineInternalId` is null, `targetEngineId` is not, and `null !== it`
 * always. `object.blockIndex` and the raw `reviewedElement` (read directly off the engine's own
 * change record, never through `attachTo()`) both resolve fine regardless. Bound here by
 * `reviewedElement === targetEngineId` first (both ultimately the SAME engine handle -- the SAME
 * value-space `locateChangeBlockByReviewedElement` itself already compares against every block's
 * own `engineInternalId`), falling back to `object.blockIndex === beforeIndex` when
 * `reviewedElement` is absent. The physical-structure proof is `blockCountUnchanged` (never a
 * post-mutation `engineInternalId` re-lookup on the block itself, exposed to the SAME broken
 * attachment) -- a tracked delete never removes a block, so an unchanged count is already the
 * correct, available proof; the deletion/ParaRem rows' own resolved `blockIndex === beforeIndex`
 * (inside `boundTo`) separately proves the write landed on the RIGHT paragraph, not merely that
 * blocks were not added or removed anywhere.
 */
function verifyDeleteTracked(op, before, after) {
  const r = resolveDeleteSubject(before.primary, subjectSelector(op));
  if (!r.ok) return { ok: false, evidence: { reason: 'target not resolvable in the before-state' } };
  const targetText = r.target.text;
  const targetEngineId = engineIdOf(r.target);
  const paragraphBound = targetEngineId !== null;
  const beforeIndex = blocksOf(before.primary).indexOf(r.target);

  const blockCountUnchanged = blocksOf(after.primary).length === blocksOf(before.primary).length;

  const beforeList = trackedListOf(before.primary);
  if (!beforeList) return { ok: false, evidence: { reason: 'before-tracked-changes-unreadable' } };
  const afterList = trackedListOf(after.primary);
  if (!afterList) return { ok: false, evidence: { reason: 'after-tracked-changes-unreadable' } };
  const beforeIds = new Set(beforeList.changes.filter(c => c.identifier).map(c => c.identifier));

  const boundTo = c => {
    if (paragraphBound && c.reviewedElement !== null && c.reviewedElement !== undefined && String(c.reviewedElement) === String(targetEngineId)) return true;
    return beforeIndex >= 0 && !!c.object && c.object.blockIndex === beforeIndex;
  };

  const deletionMatches = afterList.changes.filter(c => c.type === 'deletion' && c.value === targetText && (!c.identifier || !beforeIds.has(c.identifier)) && boundTo(c));

  const beforeOtherSignatures = new Set(beforeList.changes.filter(c => c.type === 'other').map(c => `${c.rawType}\u0000${c.author}\u0000${String(c.date)}\u0000${c.reviewedElement}`));
  const paraRemMatches = afterList.changes.filter(c => c.type === 'other' && c.rawType === 'ParaRem'
    && !beforeOtherSignatures.has(`${c.rawType}\u0000${c.author}\u0000${String(c.date)}\u0000${c.reviewedElement}`)
    && boundTo(c));

  const ok = blockCountUnchanged && deletionMatches.length === 1 && paraRemMatches.length === 1;
  return { ok, evidence: { text: targetText, paragraphBound, blockCountUnchanged, beforeIndex, deletionMatchCount: deletionMatches.length, paraRemMatchCount: paraRemMatches.length } };
}

function verifyInsert(op, before, after, side) {
  const anchor = resolveKind(before.primary, subjectSelector(op, { positional: false }));
  if (!anchor.ok) return { ok: false, evidence: { reason: 'anchor not resolvable in the before-state' } };
  const n = uniqueIndex(after.primary, op.text);
  const a = uniqueIndex(after.primary, anchor.target.text);
  const directional = n.ok && a.ok && adjacent(n.index, a.index, side);
  // M5 gate 3: an ordinal anchor also proves the terminal ORDINAL position in its section
  const ordinal = usesOrdinal(op.selector) ? ordinalTerminal(after.primary, op, side).ok : null;
  const ok = directional && ordinal !== false;
  return { ok, evidence: { text: op.text, anchor: anchor.target.text, side, insertedCount: n.ok ? 1 : n.count, anchorCount: a.ok ? 1 : a.count, directional, ...(ordinal === null ? {} : { ordinalTerminal: ordinal }) } };
}

function verifyDelete(op, before, after) {
  const r = resolveDeleteSubject(before.primary, subjectSelector(op));
  if (!r.ok) return { ok: false, evidence: { reason: 'target not resolvable in the before-state' } };
  // GH #413 (L1 defense in depth): the document's section structure must be identical before/after
  // -- delete_paragraph is not a section operation (#382), so if it moved, this never reads as PASS
  // regardless of what the surviving-context proof below says about the deleted text itself.
  const sectionsUnchanged = sameSectionsStructure(sectionsStructuralCensus(before.primary), sectionsStructuralCensus(after.primary));
  // GH #390: a list item's own "remaining"/"survived" need the UNIT sequence (textUnits), not the
  // block one -- indexesOf/neighbours/closedUp only ever see paragraph/heading BLOCKS, so for a
  // list item they would read as vacuously 0-remaining / never-closed-up regardless of whether the
  // write actually happened.
  if (r.listItem) {
    const deleted = r.target.text;
    const prevText = r.listItem.prev === '' ? null : r.listItem.prev;
    const nextText = r.listItem.next === '' ? null : r.listItem.next;
    const remaining = textUnits(after.primary).filter(u => u.kind === 'list_item' && norm(u.text) === norm(deleted)).length;
    const survived = unitClosedUp(after.primary, prevText, nextText);
    // GH #422 v3 (tocMayBeStale): a list item is never a heading, named directly rather than
    // read off r.target.kind (which is 'list_item' here, not the word tocMayBeStale's own
    // consumer checks for).
    return { ok: remaining === 0 && survived && sectionsUnchanged, evidence: { deleted, remaining, survivingContext: { before: prevText, after: nextText, adjacent: survived }, sectionsUnchanged, targetKind: 'list_item' } };
  }
  const index = blocksOf(before.primary).indexOf(r.target);
  const { prev, next } = neighbours(before.primary, index);
  const remaining = indexesOf(after.primary, r.target.text).length;
  const survived = closedUp(after.primary, prev, next);
  // GH #422 v3 (tocMayBeStale): same carry-through as text.cjs's own verifyPrimitive -- this
  // evidence object is what reaches appliedOperations, classify()'s own evidence is discarded
  // once dispatch succeeds.
  return { ok: remaining === 0 && survived && sectionsUnchanged, evidence: { deleted: r.target.text, remaining, survivingContext: { before: prev ? blockText(prev) : null, after: next ? blockText(next) : null, adjacent: survived }, sectionsUnchanged, targetKind: r.target.kind } };
}

function verifyMove(op, before, after, side) {
  const src = resolveKind(before.primary, subjectSelector(op, { positional: false }));
  const dst = resolveKind(before.primary, contextFree(op.destinationSelector));
  if (!src.ok || !dst.ok) return { ok: false, evidence: { reason: 'target or destination not resolvable in the before-state' } };
  const oldIndex = blocksOf(before.primary).indexOf(src.target);
  const { prev, next } = neighbours(before.primary, oldIndex);
  const s = uniqueIndex(after.primary, src.target.text);
  const d = uniqueIndex(after.primary, dst.target.text);
  const directional = s.ok && d.ok && adjacent(s.index, d.index, side);
  const oldPositionClosed = closedUp(after.primary, prev, next);
  // GH #413 (L1 defense in depth): same as verifyDelete -- move_paragraph is not a section
  // operation (#382), so a changed section structure never reads as PASS.
  const sectionsUnchanged = sameSectionsStructure(sectionsStructuralCensus(before.primary), sectionsStructuralCensus(after.primary));
  return {
    ok: directional && oldPositionClosed && sectionsUnchanged,
    evidence: { text: src.target.text, destination: dst.target.text, side, targetCount: s.ok ? 1 : s.count, destinationCount: d.ok ? 1 : d.count, directional, oldPositionClosed, sectionsUnchanged },
  };
}

/** L2, read-only against the final observation. */
function wholeTaskChecks(op, finalObservation) {
  const f = finalObservation.primary;
  if (INSERT[op.intent] && usesOrdinal(op.selector)) {
    const n = uniqueIndex(f, op.text);
    return [
      { name: `${op.id}: inserted text present once`, ok: n.ok },
      { name: `${op.id}: inserted ${INSERT[op.intent]} ordinal ${op.selector.paragraphOrdinal} of its section (terminal ordinal position)`, ok: n.ok && ordinalTerminal(f, op, INSERT[op.intent]).ok },
    ];
  }
  if (INSERT[op.intent]) {
    // GH #320: resolve the anchor (ANY branch -- text, fingerprint, heading) and use the RESOLVED
    // block's own text, not the selector's raw `text` field (which a fingerprint anchor never carries
    // -- the same fix wholeTaskChecks's delete_paragraph branch above needed, and verifyInsert (L1)
    // already does it this way).
    const anchor = resolveKind(f, subjectSelector(op, { positional: false }));
    const n = uniqueIndex(f, op.text);
    const a = anchor.ok ? uniqueIndex(f, anchor.target.text) : { ok: false };
    return [
      { name: `${op.id}: inserted text present once`, ok: n.ok },
      { name: `${op.id}: inserted ${INSERT[op.intent]} its anchor (directional adjacency)`, ok: n.ok && a.ok && adjacent(n.index, a.index, INSERT[op.intent]) },
    ];
  }
  if (op.intent === 'delete_paragraph') {
    const sel = subjectSelector(op);
    const text = sel && sel.text;
    // GH #479 U5c (a LIVE finding): a tracked delete leaves the paragraph PHYSICALLY PRESENT (the
    // pending-deleted text stays part of its own live GetText(), the SAME measured behaviour
    // track-delete.cjs's own substring deletion already documents for a run-level delete) -- the
    // "deleted text absent" check below would always, wrongly, FAIL for a correct tracked write.
    // classify() never reaches APPLY for a track-mode delete whose subject is a list item (see
    // classify()'s own comment), so reaching this point with isTrackModeOn(f) true means this
    // delete DID dispatch via trackedDeleteBody -- the L2 proof instead reads trackedListOf: a
    // pending 'deletion' entry carrying this exact text exists among the FINAL state's own
    // tracked changes (no before/after novelty filter available at L2 -- this is read-only
    // against ONE observation, the SAME scope every other wholeTaskChecks branch has).
    if (typeof text === 'string' && isTrackModeOn(f)) {
      const list = trackedListOf(f);
      const hasPendingDeletion = !!list && list.changes.some(c => c.type === 'deletion' && c.value === text);
      return [{ name: `${op.id}: a pending tracked deletion exists for the deleted text`, ok: hasPendingDeletion }];
    }
    // GH #320: a fingerprint selector carries no `text` -- the identity-absence check reads the
    // RELEASED identity field (fingerprint has no retry/shift concern unlike an ordinal, which is
    // refused long before this by adapter.cjs's ordinalAfterStructuralStep, so it never reaches here).
    // GH #390: `indexesOf` only ever counts paragraph/heading BLOCKS -- for a deleted list item it
    // would read as vacuously absent even if nothing happened; the list_item check widens it to the
    // actual text-unit granularity (a strict addition: it changes nothing for text that was never a
    // list item, since there is then nothing to match there either).
    const checks = typeof text === 'string'
      ? [{ name: `${op.id}: deleted text absent`, ok: indexesOf(f, text).length === 0 && !textUnits(f).some(u => u.kind === 'list_item' && norm(u.text) === norm(text)) }]
      : (sel && sel.fingerprint ? [{ name: `${op.id}: deleted fingerprint absent`, ok: !blocksOf(f).some(b => b.locator && b.locator.fingerprint === sel.fingerprint) }] : []);
    if (op.selector && typeof op.selector.before === 'string' && typeof op.selector.after === 'string') {
      checks.push({ name: `${op.id}: surviving context adjacent`, ok: classifyDelete(f, op).state === 'SATISFIED' });
    }
    return checks;
  }
  const srcSel = subjectSelector(op, { positional: false });
  const srcText = srcSel && srcSel.text;
  const dstText = op.destinationSelector && op.destinationSelector.text;
  const s = typeof srcText === 'string' ? uniqueIndex(f, srcText) : { ok: false };
  const d = typeof dstText === 'string' ? uniqueIndex(f, dstText) : { ok: false };
  return [
    { name: `${op.id}: moved paragraph present once`, ok: s.ok },
    { name: `${op.id}: destination present once`, ok: d.ok },
    { name: `${op.id}: moved ${MOVE[op.intent]} its destination (directional adjacency)`, ok: s.ok && d.ok && adjacent(s.index, d.index, MOVE[op.intent]) },
  ];
}

/** The semantic text this operation leaves behind (for a later operation's ref). */
function producedText(op) {
  if (INSERT[op.intent]) return op.text;
  if (MOVE[op.intent]) { const s = subjectSelector(op, { positional: false }); return s && typeof s.text === 'string' ? s.text : null; }
  return null;
}

module.exports = {
  plan, classify, resolve, lower, verifyPrimitive, wholeTaskChecks, producedText,
  insertBody, deleteBody, moveBody, adjacent, closedUp, unitClosedUp, resolveDeleteSubject, classifyDelete,
  closesSectionBoundary, sectionsStructuralCensus,
  // GH #479 U3: the family-interface methods adapterTrackChangesGate (adapter.cjs) reads.
  diagnosePendingRevisionGate, rewriteTargetCarriesPendingRevision,
  // GH #479 U5a/U5c: exported for offline static testing, the SAME convention insertBody/
  // deleteBody above already follow.
  trackedInsertBody, trackedDeleteBody, classifyUnderTrackMode, isTrackModeOn,
};
