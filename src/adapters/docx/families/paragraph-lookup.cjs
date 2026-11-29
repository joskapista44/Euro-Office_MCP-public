'use strict';

/**
 * GH #311 / #312: the in-editor lookup of a text unit (a whole paragraph, or one exact text inside a paragraph) in
 * the document body, shared by the DOCX write families.
 *
 * The families used to find the unit with doc.Search(text) and require exactly one hit. Measured LIVE
 * (test/live/docx-gh311-312-paragraph-lookup-probe.live.cjs, docs/evidence/gh311-312-paragraph-lookup-probe-20261027.json):
 * doc.Search finds a text that also occurs inside another paragraph twice (#312) and a text holding a tab never
 * (#311), so neither could be written. Iterating the body paragraphs finds each exactly once:
 *   1. the ONE paragraph whose full text equals the unit -- even when other paragraphs contain it (#312);
 *   2. otherwise the ONE paragraph that contains the unit exactly once (a unit that is part of a paragraph, the
 *      case doc.Search used to cover); a unit found twice, or in two paragraphs, is not resolved.
 * The text is read with NewLineSeparator '\n' so a position counts one character per line break -- the convention
 * the rewrite already used for paragraph.GetRange(start, end).
 *
 * `unitRangeOf(t)` is the unit's own range: GetRange(start, start + length) -- the end is exclusive, and a whole
 * paragraph's range then covers exactly its text, not the paragraph mark (measured; GetRange() alone also formats
 * the mark). The returned range's text is checked against the unit.
 *
 * A hyperlink takes two range positions, one on each side of its text, that GetText does not count (measured LIVE,
 * test/live/docx-paragraph-lookup-hyperlink-shift-probe.live.cjs, docs/evidence/paragraph-lookup-hyperlink-shift-probe-20261030.json):
 * a unit after one link reads at text index + 2, after two at + 4, inside a link at + 1. `rangeAt(p, start, text)` maps a
 * text index to its range position over the paragraph's runs and hyperlinks (a hyperlink's text is GetDisplayedText -- it
 * has no GetText). A paragraph without a hyperlink keeps the plain index; one holding any other element kind gets no range.
 *
 * A unit that spans a run AND a hyperlink (text around a link -- every product intent passes a whole paragraph) gets a range
 * only when the caller asks for it, `unitRangeOf(t, true)`, and only when it covers each link it touches whole: measured LIVE
 * (W1 of the probe above), bold over such a range writes every run and keeps the link; a rewrite over it deletes the link (W2),
 * so the rewrite never asks. A unit ending or starting inside a link's text (a partial cover) is not measured: no range.
 *
 * GH #420 (LIVE finding, round 5, prod /7): a paragraph whose element at the target position is an inline
 * content control (`inlineLvlSdt`) carries no run for the plain-paragraph `GetRange` arithmetic above to anchor on --
 * measured LIVE: a pristine control-only paragraph's elements are `[inlineLvlSdt]` (zero runs), and the plain search
 * above never matches it; the SAME paragraph, after an unrelated edit elsewhere normalizes it, gains two bracketing
 * EMPTY runs (`[run '', inlineLvlSdt, run '']`) and only then does the plain search succeed. `inlineSdtContentRangeOf`
 * removes the dependency on that incidental, elsewhere-triggered normalization: round 7 LIVE measurement (prod /7)
 * found the control has NEITHER `GetContent` NOR `GetText` (round 6's `GetContent()` guess was wrong -- that accessor
 * belongs to a block-level control / table cell / shape, never an inline one); the control's own `GetRange()`, called
 * with NO ARGUMENTS, returns its full-text range, and `GetRange(0, n)` was separately measured to be off by one at the
 * far end -- never used here. Because only the zero-argument, whole-control range is measured, this only resolves a
 * target equal to the control's ENTIRE text; a target that is merely part of a control's text keeps the existing
 * named refusal, never a guessed partial range.
 *
 * Inlined into a command body: it expects `doc` in scope.
 */
const EXACT_PARAGRAPH_LOOKUP = `
  const lookupOpts = { Numbering: false, NewLineSeparator: '\\n' };
  const lookupTextOf = p => String(p.GetText(lookupOpts) || '').replace(/[\\r\\n]+$/, '');
  const unitOf = t => {
    if (!t) return null;
    const paragraphs = [];
    const n = doc.GetElementsCount();
    for (let i = 0; i < n; i += 1) {
      const e = doc.GetElement(i);
      if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph') paragraphs.push(e);
    }
    const exact = paragraphs.filter(p => lookupTextOf(p) === t);
    if (exact.length === 1) return { paragraph: exact[0], start: 0 };
    if (exact.length > 1) return null;
    let found = null;
    for (const p of paragraphs) {
      const s = lookupTextOf(p);
      const at = s.indexOf(t);
      if (at < 0) continue;
      if (found || s.indexOf(t, at + t.length) !== -1) return null;
      found = { paragraph: p, start: at };
    }
    return found;
  };
  const exactParagraphOf = t => { const u = unitOf(t); return u ? u.paragraph : null; };
  // [from, to] range positions of text[start, start + length), undefined when the paragraph holds no hyperlink, null when not mapped
  const linkedSpanOf = (p, start, length, crossLinks) => { try { return linkedSpanUnsafe(p, start, length, crossLinks); } catch (_) { return null; } };
  const elementsOf = p => {
    const els = [];
    if (typeof p.GetElementsCount === 'function') for (let j = 0; j < p.GetElementsCount(); j += 1) { const e = p.GetElement(j); els.push({ e, kind: e && typeof e.GetClassType === 'function' ? e.GetClassType() : null }); }
    return els;
  };
  const holdsHyperlink = p => elementsOf(p).some(x => x.kind === 'hyperlink');
  const linkedSpanUnsafe = (p, start, length, crossLinks) => {
    const els = elementsOf(p);
    if (!els.some(x => x.kind === 'hyperlink')) return undefined;
    const last = start + length - 1;
    let text = 0; let range = 0; let from = null; let first = -1; let partialStart = false;
    for (let j = 0; j < els.length; j += 1) {
      const { e, kind } = els[j];
      const read = kind === 'run' ? e.GetText : kind === 'hyperlink' ? e.GetDisplayedText : null;
      if (typeof read !== 'function') return null;
      const len = String(read.call(e, lookupOpts) || '').length;
      const pad = kind === 'hyperlink' ? 1 : 0;
      if (from === null && start < text + len) { from = range + pad + (start - text); first = j; partialStart = pad === 1 && start !== text; }
      if (from !== null && last < text + len) {
        const span = [from, range + pad + (last - text) + 1];
        if (first === j || !els.slice(first, j + 1).some(x => x.kind === 'hyperlink')) return span;
        return crossLinks && !partialStart && !(pad === 1 && last !== text + len - 1) ? span : null;
      }
      text += len; range += len + 2 * pad;
    }
    return null;
  };
  // GH #359 (2/2): measured LIVE (two plain runs, test/live/docx-5f96caad-rewrite8x-uncertain-lock-probe.live.cjs
  // MULTIRUN trap) that a run boundary the unit spans ALSO claims one GetRange position that GetText
  // does not count -- two runs needed +1 to the end. linkedSpanOf already prices a hyperlink's own
  // two-position padding; a paragraph with no hyperlink (span === undefined) can still cross plain-run
  // boundaries, so the end is widened by up to (run count - 1) until the slice matches exactly. Bounded
  // by the paragraph's own run count, and still fail-closed: a genuine text divergence matches at no
  // end and returns null, same as before this widening existed.
  const plainRunPadBudget = p => {
    const els = elementsOf(p);
    if (els.some(x => x.kind === 'hyperlink')) return 0;
    const runs = els.filter(x => x.kind === 'run').length;
    return runs > 1 ? runs - 1 : 0;
  };
  // GH #420 (LIVE finding, round 5, prod /7): a paragraph whose element at the target
  // position is an inline content control (inlineLvlSdt) carries NO run for the plain-paragraph
  // GetRange arithmetic above to anchor on -- measured LIVE: a pristine control-only paragraph's
  // elements are [inlineLvlSdt] (zero runs) and the plain search above never matches; the SAME
  // paragraph, AFTER an unrelated edit elsewhere normalizes it, gains two bracketing EMPTY runs
  // ([run '', inlineLvlSdt, run '']) and only then does the plain search succeed. Rather than
  // depend on that incidental, elsewhere-triggered normalization, the range is built from the
  // control's OWN GetRange(), called with NO ARGUMENTS -- round 7 LIVE measurement, prod /7:
  // an inline content control has NEITHER GetContent NOR GetText (round-6's GetContent() guess
  // was wrong -- that accessor belongs to a block-level control / table cell / shape, never an
  // inline one); GetRange() with no arguments returns the control's own FULL-TEXT range, and its
  // GetText() matched the control's whole text exactly; GetRange(0, n) was measured to be off by
  // one at the far end (its endpoint semantics are not what a character count would suggest), so
  // it is NEVER used here -- only the zero-argument call. Because only the WHOLE-CONTROL range is
  // measured, this only ever resolves a target that equals the control's ENTIRE text; a target
  // that is merely PART of a control's text keeps today's named refusal (never a guessed partial
  // range). A hyperlink paragraph never reaches this (the span !== undefined branch above always
  // returns first).
  const inlineSdtContentRangeOf = (p, t) => {
    for (const { e, kind } of elementsOf(p)) {
      if (kind !== 'inlineLvlSdt' || !e || typeof e.GetRange !== 'function') continue;
      try {
        const r = e.GetRange();
        if (r && String(r.GetText(lookupOpts) || '') === t) return r;
      } catch (_) {}
    }
    return null;
  };
  const rangeAt = (p, start, t, crossLinks) => {
    try {
      const span = linkedSpanOf(p, start, t.length, crossLinks);
      if (span === null) return null;
      if (span !== undefined) {
        const r = p.GetRange(span[0], span[1]);
        if (r && String(r.GetText(lookupOpts) || '') === t) return r;
        return null;
      }
      const baseEnd = start + t.length;
      const maxPad = plainRunPadBudget(p);
      for (let pad = 0; pad <= maxPad; pad += 1) {
        try { const r = p.GetRange(start, baseEnd + pad); if (r && String(r.GetText(lookupOpts) || '') === t) return r; } catch (_) {}
      }
    } catch (_) {}
    return inlineSdtContentRangeOf(p, t);
  };
  const unitRangeOf = (t, crossLinks = false) => {
    const u = unitOf(t);
    if (!u || typeof u.paragraph.GetRange !== 'function') return null;
    return rangeAt(u.paragraph, u.start, t, crossLinks);
  };`;

/**
 * GH #418 v1/v2: the document-wide pre-dispatch refusal every EXACT_PARAGRAPH_LOOKUP-based write
 * family calls from its own `classify(primary, op)`. A document carrying ANY tracked change --
 * global track mode on, or an existing review-report entry of any Type/author (TextAdd/TextRem/
 * TextPr/ParaPr/... -- format-tracking counts too) -- refuses the WHOLE write, named, before any
 * dispatch: `rewrite-live-*`'s own command body is never reached, so no mutating call is
 * attempted and the document's key never rotates.
 *
 * CALL-SITE PRECEDENCE (v2, the card's own review, point 1): each family's `classify()` is a
 * thin wrapper -- `const result = classifyInner(primary, op); if (result.state !== 'FAIL_CLOSED')
 * { ...call this... }` -- so a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from the family's
 * own logic (e.g. a feature-specific "the bookmark list is unreadable") always wins; this check
 * only OVERRIDES a result that classifyInner was about to let APPLY/SATISFIED. The safety
 * property is unchanged (no write ever dispatches while this check would refuse), only the named
 * REASON a caller sees can differ from "revision-state-unobservable" when another, already-safe
 * refusal was already in play for the same document.
 *
 * Scoped to the DOCUMENT, not the target paragraph (U1's own decision: the smallest safe v1 --
 * a paragraph-scoped refinement, which would need an unconfirmed per-element id/review-report
 * cross-reference, is a named follow-up, not this card).
 *
 * `primary.document.trackChanges` comes from docx-driver.cjs's own read (propertyQuery's
 * IsTrackRevisions/GetReviewReport block), normalized by inventory.cjs's `trackChangesOf`. Its
 * absence, or any shape that is not exactly `{ trackModeOn: boolean, pendingRevisionCount:
 * number, ... }`, is ITSELF a refusal (`revision-state-unobservable`) -- fail-closed, never a
 * silent pass just because the read could not confirm the document was clean.
 *
 * GH #418 v2 (the card's own review, point 1 -- a real fail-open the v1 shape let through): a
 * `primary.document` that is `null` is NOT the same as `primary.document` being absent entirely.
 * `null` is docx-driver.cjs's own `richOutcome()` fallback for a GENUINELY FAILED property read
 * (the whole call errored, or returned no result) -- inventory.cjs's `normalizeInventory`
 * propagates that `null` straight through as `inv.document`. Treating a failed read the same as
 * "never asked" would let a write through on a document whose track-changes state could not be
 * measured AT ALL (not even a fresh scan happened), which is the opposite of fail-closed. Only a
 * document key that is `undefined` (the key never existed on `primary` at all, or `primary.
 * document` is a present, real OBJECT that simply never carried a `trackChanges` field -- the
 * shape every pre-existing hand-built classify() test fixture has, and the shape a SLICED read's
 * own document object can legitimately have, see docx-driver.cjs's `slicedPropertyRead`) is "not
 * even attempted". A `null`/non-object document is "attempted, confirmed failed".
 */
function trackChangesRefusal(primary) {
  if (!primary || !('document' in primary) || primary.document === undefined) return null;
  const doc = primary.document;
  if (doc === null || typeof doc !== 'object' || Array.isArray(doc)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'revision-state-unobservable' } };
  }
  const tc = doc.trackChanges;
  // the document object is real, it simply never carried this field (a sliced read's own
  // document object, or an older fixture's) -- nothing to gate on.
  if (tc === undefined) return null;
  if (!tc || typeof tc !== 'object' || typeof tc.trackModeOn !== 'boolean' || !Number.isInteger(tc.pendingRevisionCount) || tc.pendingRevisionCount < 0) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'revision-state-unobservable' } };
  }
  if (tc.trackModeOn === true) return { state: 'FAIL_CLOSED', evidence: { reason: 'document-track-changes-on-unsupported' } };
  if (tc.pendingRevisionCount > 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'document-has-pending-revisions', pendingRevisionCount: tc.pendingRevisionCount } };
  return null;
}

/**
 * GH #428 B3 (review decision on this card, point 1 -- fixed in v2): scoped to the document's own
 * write-protection state (`primary.document.protection`, inventory.cjs's `protectionOf`). TWO
 * DIFFERENT "unreadable" shapes are deliberately kept apart here, because they have different
 * adapter-level consequences:
 *   `primary.document` ITSELF null/non-object/malformed (a genuinely FAILED document-level read,
 *     the SAME shape `trackChangesRefusal` already distinguishes from "never asked") -- this is NOT
 *     this gate's concern at all; it returns `null` (not a refusal), the SAME way `undefined`
 *     ("never attempted") does. `trackChangesRefusal` and each family's own wrapper already
 *     fail-close on it with their own, often MORE SPECIFIC reason (e.g. `bookmarks-unreadable`);
 *     this gate escalating `protection-state-unobservable` here too would mask them at the adapter
 *     level -- the exact GH #418 v1 masking bug, on this gate's own sibling reason.
 *   `primary.document` IS a real object, but its OWN `protection` field is the whole-value
 *     `'UNOBSERVABLE:<reason>'` string (or any other malformed shape) -- a CONFIRMED failure of
 *     specifically the protection read, with the rest of the document read having succeeded. THIS
 *     is a fact about the document's own protection state (the owner's 4th requirement: "unknown or
 *     unprovable protection state stays fail-closed"), and IS this gate's concern -- fail-closed,
 *     escalated to the adapter level, decisive for every DOCX write, regardless of family.
 * `present: true` refuses by name (the edit mode carried in the evidence, `rawEdit` included only
 * when the mode is the unmeasured 'unknown'); `present: false` is NOT a refusal here -- it falls
 * through to the adapter's NEXT gate (`trackChangesRefusal`/`document-has-pending-revisions`), the
 * SAME precedence the card's own review decision fixed point 3 on.
 */
function protectionRefusal(primary) {
  if (!primary || !('document' in primary) || primary.document === undefined) return null;
  const doc = primary.document;
  // a genuinely failed document-level read is NOT this gate's concern -- see the header comment.
  if (doc === null || typeof doc !== 'object' || Array.isArray(doc)) return null;
  const p = doc.protection;
  // the document object is real, it simply never carried this field (an older driver response, or
  // a sliced read's own document object) -- nothing to gate on.
  if (p === undefined) return null;
  if (typeof p === 'string') return { state: 'FAIL_CLOSED', evidence: { reason: 'protection-state-unobservable' } };
  if (!p || typeof p !== 'object' || typeof p.present !== 'boolean') {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'protection-state-unobservable' } };
  }
  if (p.present === true) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'document-protected', editType: p.edit, ...(p.edit === 'unknown' ? { rawEdit: p.rawEdit } : {}) } };
  }
  return null;
}

module.exports = { EXACT_PARAGRAPH_LOOKUP, trackChangesRefusal, protectionRefusal };
