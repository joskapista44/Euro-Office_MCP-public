'use strict';

const { tocEntryHeadingText } = require('../inventory.cjs');
const { isExemptPart, tocHostBlocks, pendingRevisionTargetGate, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');

/**
 * DOCX `table-of-contents` family (GH #422 S2, NEW_CAPABILITY): update_table_of_contents.
 *
 * Mechanism (GH #398's own measured fact, test/live/docx-gh398-toc-refresh.live.cjs): there is NO
 * separate "UpdateTOC" method. `ApiDocument.prototype.AddTableOfContents()` called with ZERO
 * arguments detects an EXISTING TOC (via its own internal GetTableOfContents()) and refreshes it in
 * place -- rebuilding from the CURRENT heading-styled paragraphs, from the ORIGINAL stored
 * instruction's own OutlineStart/OutlineEnd/Styles, never a new oTocPr. Calling it with `null`
 * throws (typeof null === 'object'; the function's own undefined-only reset guard does not catch
 * it, and it would throw reading oTocPr.BuildFrom) -- this family therefore NEVER passes an
 * argument, matching GH #398's own named discipline exactly.
 *
 * Identity is STRUCTURAL, not text-based: `document.toc` (docx-driver.cjs's TOC detector, GH #422
 * S1), populated ONLY when a content control's own ToJSON() exposes a docPartObj/docPartGallery
 * key -- NEVER inferred from a 'PAGEREF _Toc...' text pattern (a hand-typed PAGEREF can carry a
 * _Toc-named bookmark too; the card's own explicit U3 prohibition). If the document carries no
 * identifiable TOC, this family refuses by name (toc-not-identifiable) rather than building a NEW
 * TOC into a TOC-less document -- that would be a DIFFERENT, unimplemented intent
 * (create_table_of_contents does not exist here).
 *
 * Scope (MI NEM TARTOZIK BELE): no TOC creation, no TOC-style/options change (the SAME zero-argument
 * discipline GH #398's LIVE round measured as the safe path -- any OTHER oTocPr risks changing the
 * TOC's own style, per that card's own named risk), multi-TOC documents not independently handled
 * (the detector returns the FIRST content control whose ToJSON() exposes the marker).
 *
 * RELEASED (GH #422): on `DOCX_WRITE_ALLOWLIST` (write-tools.cjs), RELEASE-ACCEPTANCE LIVE harness
 * (test/live/docx-gh422-u4-toc-fields-write-product.live.cjs) PASS 6/6 on v9.
 */

function tocOf(primary) {
  const t = primary && primary.document && primary.document.toc;
  return t && t.present === true && Number.isInteger(t.index) ? t : null;
}

// ---- plan -------------------------------------------------------------------------------------

function plan(step, index) {
  if (step.intent !== 'update_table_of_contents') return { ok: false, detail: `step ${index}: ${step.intent} is not a table-of-contents intent` };
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (update_table_of_contents).${key}` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent,
      selector: Object.freeze({ toc: true }),
      // GH #422 v7 (the card's own U4 LIVE review on v6, point 2): PRIMITIVE_INTEGRAL's own generic
      // "every block byte-identical outside ONE index" check used `document.toc.index` as if it
      // were a position in `primary.blocks` -- it is a CONTENT-CONTROL ordinal (GH #422 S1),
      // never a block position, so a REAL refresh (whose own entries now legitimately differ)
      // failed this check even though nothing wrong happened. The SAME 'NONE' mode
      // `paragraph.cjs`'s own delete_paragraph uses -- this family proves correctness ENTIRELY
      // inside verifyPrimitive (below), the same self-contained style delete_paragraph's own
      // verifyDelete already follows, never through the executor's generic integral-preservation
      // pass.
      // GH #479 U10.11 v14 (LIVE finding 2): the refresh used to have NO L3 at all (receipt l3 null, even on a clean document). It now runs the SAME
      // outcome proof as a separate layer AFTER the primitive (POST_PRIMITIVE, verifyPreservation below), which also carries the pending-revision re-proof.
      preservationMode: 'POST_PRIMITIVE',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- classify / resolve ------------------------------------------------------------------------

function classify(primary, op) {
  const toc = tocOf(primary);
  if (!toc) return { state: 'FAIL_CLOSED', evidence: { reason: 'toc-not-identifiable' } };
  const result = { state: 'APPLY', evidence: { tocIndex: toc.index, gallery: toc.gallery } };
  // GH #479 U10.11: a refresh on a document with a pending change located inside the TOC control (or any unlocated one) is refused BEFORE dispatch, named.
  return isExemptPart(op) ? (pendingRevisionTargetGate(primary, op, tocHostBlocks(primary)) || result) : result;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'update_table_of_contents') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const toc = tocOf(primary);
  if (!toc) return { ok: false, target: null, selector, ambiguity: 'TOC_NOT_IDENTIFIABLE' };
  return { ok: true, target: { kind: 'toc', index: toc.index, gallery: toc.gallery }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'toc' && Number.isInteger(target.index)
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'table-of-contents-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  // GH #422 v6 (the card's own U4 LIVE review, point 2): `publicReceipt: true` -- the driver's own
  // dispatch (docx-driver.cjs) only runs this family's body through `receiptDispatchResult`
  // (demanding the body's own `{ok:true}`, never a bare "command completed") when THIS flag is
  // set. Without it, v5's body returning a plain refusal STRING was read as a successful
  // dispatch (`outcome: 'command-completed'`) regardless of its content -- a no-op landed as
  // APPLIED. The SAME convention `image.cjs`'s own `editCommandBody` already uses.
  const meta = Object.freeze({ family: 'table-of-contents', action: 'update', tocIndex: target.index, publicReceipt: true });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand (GH #398's own measured mechanism: zero-argument refresh). GH #422 v6 (the
 * card's own U4 LIVE review, point 1): the sandbox re-checks TOC presence with the SAME docPartObj/
 * docPartGallery content-control walk docx-driver.cjs's own `propertyQuery()` already uses for
 * `document.toc` (GH #422 S1) -- NOT `doc.GetTableOfContents()`, which v5's LIVE run measured as
 * a method this engine does not have at all (every call fell through the "no getter" branch,
 * and `AddTableOfContents()` therefore never ran, silently). This is the SAME structural
 * identity, re-measured in-session rather than trusted from the earlier read (the sandbox's own
 * re-check -- the document could have changed since classify() ran). `{ok:true}` only when the
 * walk found the marker AND the refresh call itself ran without throwing; every other path
 * returns `{ok:false, reason}` -- the `publicReceipt` rule above demands exactly this shape.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const ccs = typeof doc.GetAllContentControls === 'function' ? (doc.GetAllContentControls() || []) : [];
  let found = false;
  for (let i = 0; i < ccs.length; i += 1) {
    const cc = ccs[i];
    try {
      if (typeof cc.ToJSON !== 'function') continue;
      const raw = cc.ToJSON(false, false);
      const o = typeof raw === 'string' ? JSON.parse(raw) : raw;
      if (!o || typeof o !== 'object') continue;
      let foundGallery = false;
      let foundObj = false;
      const walk = (v, depth) => {
        if (!v || typeof v !== 'object' || depth > 12) return;
        if (Object.prototype.hasOwnProperty.call(v, 'docPartGallery')) foundGallery = true;
        if (Object.prototype.hasOwnProperty.call(v, 'docPartObj')) foundObj = true;
        for (const k of Object.keys(v)) walk(v[k], depth + 1);
      };
      walk(o, 0);
      if (foundGallery || foundObj) { found = true; break; }
    } catch (_) { /* this control's ToJSON unread -- try the next one */ }
  }
  if (!found) return { ok: false, reason: 'table-of-contents-not-identifiable-in-session' };
  doc.AddTableOfContents();
  return { ok: true };
} catch (_) { return { ok: false, reason: 'table-of-contents-update-threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/**
 * L1 (GH #422 v7, the card's own U4 LIVE review on v6, point 2 -- the PRIMITIVE_INTEGRAL redesign).
 * Two things, BOTH required, self-contained (the SAME style `paragraph.cjs`'s own `verifyDelete`
 * already follows for its own 'NONE'-mode family):
 *
 *   (a) the TOC's own rendered entry texts (docInfo.toc's `entryTexts`, the GetContent() walk,
 *       GH #422 v6) each contain the CURRENT heading text, in the SAME order the headings
 *       appear -- a no-op (the refresh never ran, or ran on stale content) is a MEASURED FAILURE
 *       here, not a pass-through: v5's own bug was exactly this -- "the TOC remains
 *       identifiable" is true for an UNCHANGED TOC too, so a dispatch that silently did nothing
 *       still satisfied the OLD check. GH #422 v9 (the card's own LIVE DIAG2 measurement on a real
 *       DS): a real entry's own text carries a trailing page number + CRLF
 *       ("<heading><tab><page number>\r\n"), never just the heading -- comparing it against the
 *       CURRENT heading is therefore done through `tocEntryHeadingText` (inventory.cjs, strips
 *       the trailing CRLF and the tab-and-after), EXACT equality, not the v8-and-earlier
 *       forgiving substring (`e.indexOf(h) >= 0`): a substring match can accidentally hit a
 *       DIFFERENT, longer heading that happens to start with this one's text.
 *   (b) every block OUTSIDE the TOC's own entries is unchanged. `document.toc.index` (GH #422
 *       S1) is a CONTENT-CONTROL ordinal among `GetAllContentControls()`, NEVER a position in
 *       `primary.blocks` (the HTML-parsed block list) -- v6's own `verifyPreservation` used it as
 *       one, and that mismatch is exactly why a REAL refresh (whose own entries correctly
 *       changed) still failed PRIMITIVE_INTEGRAL's generic check. "Outside the TOC" is identified
 *       by the inventory's own STRUCTURAL per-block `toc` marker (`block.toc === true`,
 *       inventory.cjs's `normalizeInventory`) -- NOT by a text match against `entryTexts` done
 *       here: v7's own substring match ALSO classified the source HEADING block as "inside the
 *       TOC" (an entry's own text is literally "<heading text><tab><page number>", so the
 *       heading text is always a prefix of its own entry), which meant a refresh that corrupted
 *       a heading would have passed this check. The marker excludes a heading block
 *       STRUCTURALLY (by `kind`), never by content -- a heading's own reduced text legitimately
 *       equals an entry's reduced text too, so content alone cannot tell them apart.
 *   GH #422 v13 (the review decision, this family's own L1): a heading-rewrite step dispatched in
 *       the SAME task right before an update_table_of_contents step is the NATURAL product usage
 *       this family must support (rename a heading, then refresh) -- before v13, (b)'s own
 *       before/after window spans the WHOLE task (executor.cjs passes the task's own
 *       groupObservation as `before`), so that sibling step's legitimate heading-text change
 *       landed inside the "outside the TOC, must be unchanged" set and this family refused a
 *       correct refresh as DISPATCHED_OUTCOME_UNKNOWN. HEADING blocks are now excluded from (b)'s
 *       own text comparison the same way toc:true blocks already are -- this step's own job is to
 *       prove the REFRESH did not corrupt anything outside its own target, not to re-prove a
 *       SIBLING step's own edit (entriesReflectHeadings, (a) above, already re-checks every
 *       CURRENT heading's text against the refreshed entries). What the refresh itself must never
 *       do -- silently add or remove a heading -- is checked separately, by COUNT
 *       (headingCountUnchanged below): the refresh call itself never creates or deletes a
 *       paragraph, so a changed heading count is this family's own defect, not a sibling's.
 *
 * When `entryTexts` itself could not be read (docx-driver.cjs's own GetContent() walk failed or
 * is unavailable, on EITHER side), that side's own check is a named FAILURE
 * (`toc-entry-texts-unobservable`), never a silent pass -- an unmeasurable effect must not read
 * as a successful one.
 */
function verifyPrimitiveCore(op, before, after) {
  const beforeToc = tocOf(before && before.primary);
  const afterToc = tocOf(after && after.primary);
  const beforeBlocks = (before && before.primary && before.primary.blocks) || [];
  const afterBlocks = (after && after.primary && after.primary.blocks) || [];
  const headings = afterBlocks.filter(b => b.kind === 'heading').map(b => b.text);

  if (!afterToc) return { ok: false, evidence: { beforePresent: !!beforeToc, afterPresent: false, reason: 'toc-not-identifiable-after-refresh', headings } };
  if (!Array.isArray(afterToc.entryTexts)) {
    return { ok: false, evidence: { beforePresent: !!beforeToc, afterPresent: true, reason: 'toc-entry-texts-unobservable', headings } };
  }

  let cursor = 0;
  let entriesReflectHeadings = true;
  for (const h of headings) {
    const idx = afterToc.entryTexts.findIndex((e, i) => i >= cursor && tocEntryHeadingText(e) === h);
    if (idx < 0) { entriesReflectHeadings = false; break; }
    cursor = idx + 1;
  }

  const beforeEntryTexts = beforeToc && Array.isArray(beforeToc.entryTexts) ? beforeToc.entryTexts : null;
  let outsideUnchanged = null;
  let outsideCountBefore = null;
  let outsideCountAfter = null;
  let headingCountUnchanged = null;
  if (beforeEntryTexts) {
    // GH #422 v13: heading blocks join toc:true blocks as excluded from this text comparison --
    // see the function doc comment above for why.
    const beforeOutside = beforeBlocks.filter(b => b.toc !== true && b.kind !== 'heading');
    const afterOutside = afterBlocks.filter(b => b.toc !== true && b.kind !== 'heading');
    outsideCountBefore = beforeOutside.length;
    outsideCountAfter = afterOutside.length;
    const keyOf = b => JSON.stringify({ kind: b.kind, text: b.text });
    outsideUnchanged = outsideCountBefore === outsideCountAfter && beforeOutside.every((b, i) => keyOf(b) === keyOf(afterOutside[i]));
    const beforeHeadingCount = beforeBlocks.filter(b => b.kind === 'heading').length;
    const afterHeadingCount = afterBlocks.filter(b => b.kind === 'heading').length;
    headingCountUnchanged = beforeHeadingCount === afterHeadingCount;
  }

  const ok = entriesReflectHeadings && outsideUnchanged === true && headingCountUnchanged === true;
  let reason;
  if (!ok) {
    reason = !entriesReflectHeadings ? 'toc-entries-do-not-reflect-current-headings'
      : outsideUnchanged === null ? 'toc-before-entry-texts-unobservable'
        : headingCountUnchanged !== true ? 'heading-count-changed'
          : 'non-toc-content-changed';
  }
  return {
    ok,
    evidence: {
      beforePresent: !!beforeToc, afterPresent: true, headings, entryTexts: afterToc.entryTexts,
      entriesReflectHeadings, outsideUnchanged, outsideCountBefore, outsideCountAfter, headingCountUnchanged,
      ...(reason ? { reason } : {}),
    },
  };
}

function wholeTaskChecks(op, finalObservation) {
  const toc = tocOf(finalObservation && finalObservation.primary);
  return [{ name: `${op.id}: the TOC remains identifiable after refresh`, ok: !!toc }];
}

/** The TOC's own rendered text is not addressed by a later step through this family -- no LIVE
 * round has measured a stable way to re-locate it by text after a refresh (its entry text changes
 * by design, per verifyPrimitive above). */
function producedText(op, target) {
  return null;
}

/** The primitive layer (L1): the TOC's entries reflect the current headings and nothing outside the TOC changed. */
function verifyPrimitive(op, before, after) {
  return verifyPrimitiveCore(op, before, after);
}

/**
 * GH #479 U10.11 v14: the preservation layer (L3) of the refresh. The same outcome proof run on the post-write state (entries = the heading list including a
 * late heading, every block outside the TOC unchanged, heading count unchanged), plus -- on an exempt part intent -- the pending-revision re-proof: the set must be
 * exactly the same before and after, the counts ride on the receipt (`pendingRevisionPreservation`) and the signatures feed the post-save fresh-session check.
 */
function verifyPreservation(op, before, after) {
  const core = verifyPrimitiveCore(op, before, after);
  return isExemptPart(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, ownsPostPrimitivePreservation: true, wholeTaskChecks, producedText,
  tocOf,
};
