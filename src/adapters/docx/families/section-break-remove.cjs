'use strict';

const { textUnits } = require('../inventory.cjs');
const { isExemptRemoval, withPendingRevisionPreservation, pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { canonicalBlock } = require('./table-insert.cjs');

/**
 * DOCX `section-break-remove` family (GH #382, NEW_CAPABILITY): remove_section_break.
 *
 * No source intent -- there is no measured public API for removing/merging a section boundary
 * directly (an earlier measured finding: `grep`-confirmed 0 hits for Remove/Delete/Merge on the
 * paragraph or its own section object). The mechanism below is COMPOSED from three separately
 * LIVE-measured public calls, never a reimplementation of the engine's own merge:
 *   1. Deleting the paragraph that carries a section's own closing <w:sectPr> (in its w:pPr, GH
 *      #313's own measured fact, section-break-insert.cjs:18-19) silently merges that section into
 *      the one after it, and the LATER section's own page-setup/columns/footer survive (GH #382 U2
 *      LIVE: test/live/docx-gh382-section-break-removal-probe.live.cjs ROUND1, MERGE_CONFIRMED;
 *      this is the SAME engine behaviour GH #413 found as an UNGUARDED bug in delete_paragraph --
 *      this family is the NAMED, INTENDED way to invoke it).
 *   2. Api.CreateParagraph() + AddText() + doc.AddElement(index, p) inserts a brand-new, PLAIN
 *      paragraph at a specific body index (GH #322's own insert_paragraphs family, paragraphs-
 *      insert.cjs:217-219, LIVE-measured).
 *   3. Composing the two (clone the boundary's own text into a new paragraph immediately BEFORE
 *      it, then delete the original) merges the sections AND keeps the text, now living in the
 *      clone (GH #382 U3 LIVE: the SAME probe's ROUND3, MECHANISM_CONFIRMED; ROUND4 NEG confirms
 *      this is specific to a sectPr-carrying target, not a side effect of cloning+deleting any
 *      paragraph).
 *
 * Selector is STRUCTURAL, not text-based: `{ section: { index, of } }` (the SAME explicit,
 * re-validated-against-the-live-count shape set_page_setup/header-footer.cjs already use) --
 * `index` is the EARLIER of the two sections the boundary separates; the boundary between section
 * `index` and `index + 1` is removed. Section identity is the GH #313 chain-walk VALUE
 * (docx-driver.cjs's sectionIndexOf via inventory.cjs's per-unit `sectionIndex`), never object
 * identity (a section wrapper is a NEW object per `GetSection()` call, measured unstable GH #313).
 *
 * SCOPE, NAMED: a PLAIN PARAGRAPH (v1), since GH #488 U2 a HEADING, and since GH #488 U5 a LIST ITEM (any numbered paragraph) may close the boundary
 * (BOUNDARY_KINDS below). A heading's clone is FORMATTED (LIVE M2, prod DS: text + the original's paragraph style survive, MERGED_NOTHING_LOST). A NUMBERED boundary's clone inherits the numbering
 * (GH #488 U4 LIVE technique probe, prod /10, 2026-11-22): a heading numbered THROUGH ITS STYLE keeps its number with the M2 clone alone (the style link carries it; a DIRECT numPr on that clone would be
 * a structural change, so none is applied); a DIRECTLY numbered item needs M2 + SetNumbering(original.GetNumbering()) (M3 -- the probe also called SetNumPr; here it is only the fallback when SetNumbering did not
 * take, decided by reading the clone's numPr back). A number that does not take removes the clone again: the document stays as it was. L1 compares the numbering the inventory reads in the live session
 * (present, level, numId, level format) before and after. NOT covered, named: a multi-level / mixed numbering case the probe did not measure (ilvl > 0 is carried by the level object but was not measured).
 * Within that scope, GH #498 U2 closes the previously NAMED, ACCEPTED limit: the clone now carries EVERY
 * run of the original boundary paragraph, individually, via ApiRun.Copy() (LIVE-measured technique, GH
 * #498 U1: test/live/docx-gh498-u1-section-boundary-run-formatting-technique-probe.live.cjs ROUND B1,
 * WORKS on a 4-run, mixed-formatting paragraph) -- each run's OWN direct formatting (bold/italic/
 * underline/colour/font family+size) survives individually, never just the first run's bold (the pre-U2
 * M2 shape, which cloned the whole paragraph as ONE plain-text run via AddText()). Paragraph style and
 * numbering are UNCHANGED by U2 (still SetStyle(origStyle) / SetNumbering(original.GetNumbering()),
 * below -- separate from run-level formatting). A boundary paragraph carrying a NON-RUN child (a
 * hyperlink, a content control, or any element this engine's public API does not wrap as a run --
 * docx-driver.cjs's own `nonRunChildren` count, inventory.cjs's `node.nonRunChildren`) is a NAMED
 * refusal, both pre-dispatch (classify/resolve, when the count is KNOWN) and re-checked LIVE inside
 * commandBody (the document may have changed since classify ran): nothing is cloned, nothing is
 * deleted -- never a clone that silently drops the child.
 *
 * Retry identity, NAMED LIMIT: v1 has NO retry support on the count-matching path (GH #382 U5 LIVE
 * correction, R3 NEG: a live count read as `op.sectionCount - 1` cannot distinguish "this operation
 * already ran" from "a stale/wrong descriptor" -- a wrong `of` one too high reads identically to an
 * already-removed boundary). Any live section count that disagrees with `op.sectionCount`, by any
 * amount, is therefore a NAMED FAIL_CLOSED ('section-descriptor-mismatch'), never guessed into
 * SATISFIED. This does NOT extend remove_bookmark/remove_link's own already-gone-vs-never-existed
 * acceptance here: those compare the presence of one SPECIFIC named item, while a section count
 * collapses many distinct prior document states into a single number -- there is no safe count-only
 * reading of "already satisfied".
 *
 * Preservation placement: PRIMITIVE_INTEGRAL. The body's own block COUNT is unchanged (the clone
 * replaces the original 1-for-1); every block other than the boundary's own position is unchanged,
 * in sequence; every section strictly BEFORE `index` is untouched, at its own index; every section
 * strictly AFTER `index + 1` shifts down by exactly one position and is otherwise unchanged (field
 * values compared, not index -- a shift is not a change).
 *
 * Scope (MI NEM TARTOZIK BELE, per the card): no `remove_section_break`-triggered page-setup write
 * (set_page_setup already addresses a section by {index, of} after this), no multi-boundary batch,
 * no DOCX_WRITE_ALLOWLIST entry yet (routed + coded, UNRELEASED -- the RELEASE-ACCEPTANCE LIVE
 * harness has not yet been run by its author, same convention remove_link/insert_section_break use).
 */

function plan(step, index) {
  if (step.intent !== 'remove_section_break') return { ok: false, detail: `step ${index}: ${step.intent} is not a section-break-remove intent` };
  for (const key of Object.keys(step)) {
    if (!['intent', 'id', 'dependsOn', 'section'].includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (remove_section_break).${key}` };
  }
  const s = step.section;
  if (!s || typeof s !== 'object' || Object.keys(s).sort().join(',') !== 'index,of'
    || !Number.isInteger(s.index) || !Number.isInteger(s.of) || s.of < 2 || s.index < 0 || s.index > s.of - 2) {
    return { ok: false, detail: `step ${index}: remove_section_break requires section: { index, of } (integers, of >= 2, 0 <= index <= of - 2 -- the boundary between section index and index + 1, of = the live section count the caller read)` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent,
      selector: Object.freeze({ section: Object.freeze({ index: s.index, of: s.of }) }),
      sectionIndex: s.index, sectionCount: s.of, preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- identity -------------------------------------------------------------------------------------

/**
 * GH #488 U2: a plain paragraph (v1) or a HEADING (formatted clone) may close the boundary. GH #488 U5: a LIST ITEM may too -- the unit kind 'list_item' is what the inventory calls ANY numbered
 * paragraph (DIRECT numPr, or a heading numbered THROUGH ITS STYLE); the clone has to INHERIT the numbering (LIVE technique probe U4, prod /10, 2026-11-22: a style-numbered heading survives with the
 * M2 clone -- style + bold -- because the style link carries the numbering; a directly numbered item needs M2 + SetNumbering(original.GetNumbering()), M3). commandBody decides which, from the paragraph itself.
 */
const BOUNDARY_KINDS = Object.freeze(['paragraph', 'heading', 'list_item']);

/**
 * The unit that CLOSES section `idx` -- the LAST unit (body order) whose own `sectionIndex === idx`,
 * confirmed by a LATER unit carrying `idx + 1` (GH #313's own `nextIndexedBlockAfter` discipline,
 * applied in reverse: a unit merely being the last READABLE one does not prove it closes a
 * boundary). Returns null if no such confirmed closer exists (no boundary at `idx`, or `idx` is the
 * document's own final section).
 */
function closingUnit(primary, idx) {
  const units = textUnits(primary);
  let last = null;
  for (const u of units) {
    const si = u.node && u.node.sectionIndex;
    if (!Number.isInteger(si)) continue;
    if (si === idx) last = u;
    else if (si === idx + 1) break;
  }
  return last;
}

function sectionsOf(primary) {
  const s = primary && primary.document && primary.document.sections;
  return Array.isArray(s) ? s : null;
}

// ---- classify / resolve -----------------------------------------------------------------------

/**
 * GH #479 U10 v5: a boundary whose closing paragraph, or the paragraph that opens the next section, carries a pending change is refused
 * BEFORE dispatch, named (pendingRevisionTargetGate) -- a live run showed the merge passing L3 while the pending set shrank.
 */
function classify(primary, op) {
  const result = classifyCore(primary, op);
  if (result.state !== 'APPLY') return result;
  const blocks = (primary && primary.blocks) || [];
  const closer = closingUnit(primary, op.sectionIndex);
  const opener = textUnits(primary).find(u => u.node && u.node.sectionIndex === op.sectionIndex + 1);
  const hosts = [closer, opener].filter(Boolean).map(u => blocks.indexOf(u.block)).filter(i => i >= 0);
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function classifyCore(primary, op) {
  const sections = sectionsOf(primary);
  if (!sections) return { state: 'FAIL_CLOSED', evidence: { reason: 'sections-unreadable' } };
  if (sections.length !== op.sectionCount) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'section-descriptor-mismatch', sectionCount: sections.length } };
  }
  const unit = closingUnit(primary, op.sectionIndex);
  if (!unit) return { state: 'FAIL_CLOSED', evidence: { reason: 'section-break-remove-boundary-unreadable', sectionIndex: op.sectionIndex } };
  if (!BOUNDARY_KINDS.includes(unit.kind)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `section-break-remove-boundary-kind-unsupported:${unit.kind}`, sectionIndex: op.sectionIndex } };
  }
  // GH #498 U2: a KNOWN non-zero nonRunChildren refuses -- the per-run clone (commandBody, below)
  // cannot safely carry a hyperlink/content-control/field. Unmeasured (null, the common case for a
  // read that never attached this field) never refuses here on its own -- commandBody re-checks live.
  const nonRunChildren = unit.node && unit.node.nonRunChildren;
  if (typeof nonRunChildren === 'number' && nonRunChildren !== 0) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'section-break-remove-boundary-non-run-children', sectionIndex: op.sectionIndex, nonRunChildren } };
  }
  return { state: 'APPLY', evidence: { sectionIndex: op.sectionIndex, boundaryText: unit.text, boundaryKind: unit.kind } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'remove_section_break') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const sections = sectionsOf(primary);
  if (!sections || sections.length !== op.sectionCount) return { ok: false, target: null, selector, ambiguity: 'SECTION_DESCRIPTOR_MISMATCH' };
  const unit = closingUnit(primary, op.sectionIndex);
  if (!unit) return { ok: false, target: null, selector, ambiguity: 'SECTION_BREAK_REMOVE_BOUNDARY_UNREADABLE' };
  if (!BOUNDARY_KINDS.includes(unit.kind)) return { ok: false, target: null, selector, ambiguity: `SECTION_BREAK_REMOVE_BOUNDARY_KIND_UNSUPPORTED_${unit.kind.toUpperCase()}` };
  // GH #498 U2: the same KNOWN-non-zero refusal classify() above already applies.
  const nonRunChildren = unit.node && unit.node.nonRunChildren;
  if (typeof nonRunChildren === 'number' && nonRunChildren !== 0) return { ok: false, target: null, selector, ambiguity: 'SECTION_BREAK_REMOVE_BOUNDARY_NON_RUN_CHILDREN' };
  return {
    ok: true,
    target: { kind: 'section_break_boundary', sectionIndex: op.sectionIndex, sectionCount: op.sectionCount, boundaryText: unit.text, boundaryKind: unit.kind },
    selector, ambiguity: null,
  };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'section_break_boundary' && target.sectionIndex === op.sectionIndex && target.sectionCount === op.sectionCount;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'section-break-remove-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'section-break-remove', action: 'remove', sectionIndex: op.sectionIndex, boundaryText: target.boundaryText, boundaryKind: target.boundaryKind || 'paragraph' });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand (GH #382 U2/U3 LIVE-measured mechanism; GH #498 U2 per-run copy). Re-locates the
 * closing paragraph by the SAME GH #313 chain-walk VALUE (sectionIndexOf), never identity, re-checked
 * inside the sandbox immediately before the call (the sectionIndex at dispatch time might disagree
 * with the pre-dispatch read -- if the re-matched text disagrees with what classify()/resolve() saw,
 * this refuses rather than guesses). GH #498 U2: EVERY child of the boundary paragraph must be a
 * 'run' with its own Copy() (re-checked here LIVE, regardless of what classify()/resolve() saw) --
 * one non-run child (a hyperlink, a content control, ...) refuses the WHOLE operation, named, before
 * any mutation. Clones each run individually (ApiRun.Copy(), a real engine copy, never re-described)
 * into a NEW, plain paragraph inserted immediately BEFORE the original, then deletes the ORIGINAL
 * (sectPr-carrying) paragraph -- the clone carries no sectPr, so the merge (U2's own measured
 * mechanism) proceeds and every run's own direct formatting survives with it. Any guard miss (no
 * match, a disagreeing re-read, an uncopyable run, a missing Delete) returns unchanged -- L1/L3
 * report no merge from a fresh read, never a silently partial mutation.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const sectionIndexOf = (sec) => {
    let k = 0; let s = sec; let guard = 0;
    while (s && typeof s.GetPrevious === 'function') {
      const p = s.GetPrevious();
      if (!p) break;
      k += 1; s = p;
      if (++guard > 1000) return -1;
    }
    return k;
  };
  const n = doc.GetElementsCount();
  let targetIndex = -1;
  for (let i = 0; i < n; i += 1) {
    const e = doc.GetElement(i);
    if (!e || typeof e.GetClassType !== 'function' || e.GetClassType() !== 'paragraph' || typeof e.GetSection !== 'function') continue;
    const idx = sectionIndexOf(e.GetSection());
    if (idx === m.sectionIndex) targetIndex = i; // keep the LAST match in body order -- the closer
    else if (idx === m.sectionIndex + 1) break; // past the boundary, stop
  }
  if (targetIndex < 0) return;
  const target = doc.GetElement(targetIndex);
  const text = String(target.GetText({ Numbering: false }) || '').replace(/[\\r\\n]+$/, '');
  if (text !== m.boundaryText) return; // disagrees with the pre-dispatch read -- refuse, never guess
  // GH #498 U2: every child of the boundary paragraph must be a 'run' with its own Copy() -- re-checked
  // LIVE regardless of what classify()/resolve() saw (the document may have changed). ONE non-run child
  // (a hyperlink, a content control, ...) refuses the WHOLE operation, before any mutation -- the source
  // runs are collected here, COPIED later (below), never both in the same pass (a run whose own Copy()
  // throws or returns falsy must still refuse the whole clone, not a partial one).
  const srcCount = typeof target.GetElementsCount === 'function' ? target.GetElementsCount() : -1;
  if (srcCount < 0) return;
  const srcRuns = [];
  for (let i = 0; i < srcCount; i += 1) {
    const el = typeof target.GetElement === 'function' ? target.GetElement(i) : null;
    if (!el || typeof el.GetClassType !== 'function' || el.GetClassType() !== 'run' || typeof el.Copy !== 'function') return;
    srcRuns.push(el);
  }
  // GH #488 U2 (LIVE, M2): a HEADING boundary's clone carries the original's paragraph style; a plain
  // paragraph keeps no style. An unreadable heading style refuses BEFORE any mutation. GH #488 U5: a
  // LIST ITEM boundary is styled the same way, and its NUMBERING is inherited (see below). GH #498 U2:
  // the first run's bold is no longer re-applied at the paragraph level -- every run (first included)
  // now carries its OWN direct formatting through the per-run copy below.
  const styled = m.boundaryKind === 'heading' || m.boundaryKind === 'list_item';
  const numbered = m.boundaryKind === 'list_item';
  let origStyle = null;
  if (styled) {
    origStyle = typeof target.GetStyle === 'function' ? target.GetStyle() : null;
    if (!origStyle) return;
  }
  // NUMBERING (GH #488 U5, LIVE technique probe U4, prod /10): the ParaPr.ToJSON() numPr is DIRECT numbering only -- a heading numbered through its STYLE reads numPr null there (paraPrKeys without numPr), a
  // directly numbered item reads { ilvl, numId } (GetNumbering() is an object for BOTH, so it does not tell them apart). A DIRECT numPr must be given to the clone (SetNumbering(original.GetNumbering()),
  // SetNumPr only if that did not take); a numbering the STYLE supplies comes with SetStyle and gets NO direct numPr (it would be a structural change). A numPr equal to the style's own is the style's. When the
  // ParaPr cannot be read at all, the numbering is carried DIRECTLY -- the safe direction: the number survives either way (the probe's M3 on both shapes).
  const readNumPr = (para) => {
    try {
      const pp = para && typeof para.GetParaPr === 'function' ? para.GetParaPr() : null;
      if (!pp || typeof pp.ToJSON !== 'function') return { readable: false, numPr: null };
      const raw = pp.ToJSON(); const j = typeof raw === 'string' ? JSON.parse(raw) : raw;
      if (!j || typeof j !== 'object') return { readable: false, numPr: null };
      return { readable: true, numPr: j.numPr && typeof j.numPr === 'object' ? { numId: String(j.numPr.numId), ilvl: String(j.numPr.ilvl === undefined ? 0 : j.numPr.ilvl) } : null };
    } catch (_) { return { readable: false, numPr: null }; }
  };
  const numPrOf = (para) => readNumPr(para).numPr;
  const p = Api.CreateParagraph(); // a NEW, unattached paragraph: nothing in the document changes until AddElement below
  let level = null; let carryNumbering = false;
  if (numbered) {
    try { level = typeof target.GetNumbering === 'function' ? target.GetNumbering() : null; } catch (_) { level = null; }
    if (!level) return; // numbered by the inventory's reading but the live paragraph gives no numbering level: nothing is cloned, nothing is deleted
    const own = readNumPr(target); const fromStyle = numPrOf(origStyle);
    const styleSupplies = own.readable && (!own.numPr || (!!fromStyle && own.numPr.numId === fromStyle.numId && own.numPr.ilvl === fromStyle.ilvl));
    carryNumbering = !styleSupplies;
    if (carryNumbering && typeof p.SetNumbering !== 'function' && typeof p.SetNumPr !== 'function') return;
  }
  // GH #498 U2: per-run copy REPLACES the single AddText(text) call -- each source run's own Copy()
  // (a REAL engine copy of the run object, never re-described) becomes a child of the clone, in the
  // SAME order, carrying its own direct formatting with it. A run that fails to copy refuses the
  // WHOLE clone (never a partial one) -- the clone paragraph is still unattached here, so nothing
  // has changed yet.
  for (let i = 0; i < srcRuns.length; i += 1) {
    let copied = null;
    try { copied = srcRuns[i].Copy(); } catch (_) { copied = null; }
    if (!copied || typeof p.AddElement !== 'function') return;
    p.AddElement(copied);
  }
  if (styled) {
    if (typeof p.SetStyle !== 'function') return;
    p.SetStyle(origStyle);
  }
  doc.AddElement(targetIndex, p);
  const original = doc.GetElement(targetIndex + 1);
  if (!original || typeof original.Delete !== 'function') return;
  if (carryNumbering) {
    // the numbering is applied to the clone IN the document and READ BACK before the original goes: if it did not take, the clone is removed again and the document is as it was
    const clone = doc.GetElement(targetIndex);
    const took = () => !!numPrOf(clone);
    try { if (typeof clone.SetNumbering === 'function') clone.SetNumbering(level); } catch (_) { /* read back below */ }
    if (!took()) {
      try { if (typeof clone.SetNumPr === 'function') { const num = typeof level.GetNumbering === 'function' ? level.GetNumbering() : level; clone.SetNumPr(num, typeof level.GetLevelIndex === 'function' ? level.GetLevelIndex() : 0); } } catch (_) { /* read back below */ }
    }
    if (!took()) { if (clone && typeof clone.Delete === 'function') clone.Delete(); return; }
  }
  original.Delete();
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** Every page-setup field this family's own L1/L3 compares, by VALUE -- never index (a section that
 * only shifted position, unchanged otherwise, must read as unchanged). */
const sectionFields = s => JSON.stringify({
  pageWidth: s.pageWidth, pageHeight: s.pageHeight, margins: s.margins,
  columnsCount: s.columnsCount, columnsSpaces: s.columnsSpaces, startPageNumber: s.startPageNumber,
});

/**
 * GH #488 U5: when the boundary was a LIST ITEM (a numbered paragraph), the surviving clone must keep the numbering -- compared on the numbering the inventory READS in the live session
 * (present, level, numId and the level format), never on a guess: an unreadable numbering on either side is NOT proof (ok: false, named). A boundary that was not a list item is not checked
 * (`checked: false`, ok). The clone is found by its text (unique in the document) and must itself read as a list item.
 */
function boundaryNumberingKept(op, beforePrimary, afterPrimary) {
  const closer = closingUnit(beforePrimary, op.sectionIndex);
  if (!closer || closer.kind !== 'list_item') return { checked: false, ok: true };
  const nb = closer.node && closer.node.numbering;
  if (!nb || nb.present !== true) return { checked: true, ok: false, reason: 'boundary-numbering-unreadable-before' };
  const wanted = String(closer.text || '').trim();
  const hits = textUnits(afterPrimary).filter(u => String(u.text || '').trim() === wanted);
  if (hits.length !== 1) return { checked: true, ok: false, reason: 'boundary-clone-not-unique-after', count: hits.length };
  const survivor = hits[0];
  if (survivor.kind !== 'list_item') return { checked: true, ok: false, reason: 'boundary-clone-not-a-list-item-after', kind: survivor.kind };
  const na = survivor.node && survivor.node.numbering;
  if (!na || na.present !== true) return { checked: true, ok: false, reason: 'boundary-numbering-unreadable-after' };
  const sameId = nb.numId === na.numId; const sameLevel = nb.level === na.level; const sameFormat = JSON.stringify(nb.format || null) === JSON.stringify(na.format || null);
  return { checked: true, ok: sameId && sameLevel && sameFormat, sameId, sameLevel, sameFormat };
}

/**
 * L1: the section count dropped by EXACTLY one, and the section now AT `op.sectionIndex` carries
 * what USED TO BE section `op.sectionIndex + 1`'s own fields -- the LATER section's settings
 * survive (GH #382 U2's own measured fact, never a guess that the engine merges "into the first").
 */
function verifyPrimitive(op, before, after) {
  const beforeSections = sectionsOf(before && before.primary);
  const afterSections = sectionsOf(after && after.primary);
  if (!beforeSections || !afterSections) return { ok: false, evidence: { reason: 'sections-unreadable' } };
  const countDroppedByOne = afterSections.length === beforeSections.length - 1;
  const beforeLater = beforeSections[op.sectionIndex + 1];
  const afterMerged = afterSections[op.sectionIndex];
  const laterSurvives = countDroppedByOne && !!beforeLater && !!afterMerged && sectionFields(beforeLater) === sectionFields(afterMerged);
  const numbering = boundaryNumberingKept(op, before && before.primary, after && after.primary);
  return {
    ok: countDroppedByOne && laterSurvives && numbering.ok,
    evidence: { countDroppedByOne, laterSurvives, sectionCountBefore: beforeSections.length, sectionCountAfter: afterSections.length, ...(numbering.checked ? { boundaryNumbering: numbering } : {}) },
  };
}

/**
 * L3, PRIMITIVE_INTEGRAL: every body block other than the boundary's own position is unchanged, in
 * sequence (the clone replaces the original 1-for-1 -- the block COUNT does not change, unlike
 * insert_section_break which adds one); every section strictly before `op.sectionIndex` is
 * untouched at its own index; every section strictly after `op.sectionIndex + 1` shifts down by
 * exactly one position and is otherwise unchanged (compared by VALUE, a shift is not a change).
 */
function verifyPreservationCore(op, before, after) {
  const beforeBlocks = (before && before.primary && before.primary.blocks) || [];
  const afterBlocks = (after && after.primary && after.primary.blocks) || [];
  const bodyCountUnchanged = beforeBlocks.length === afterBlocks.length;
  const beforeKeys = beforeBlocks.map(canonicalBlock);
  const afterKeys = afterBlocks.map(canonicalBlock);
  // every block identical EXCEPT the boundary's own index (the clone carries the SAME text, so in
  // practice this ALSO matches there -- a true discrepancy only shows up if the clone text differs).
  let bodyOtherwiseSame = bodyCountUnchanged;
  if (bodyOtherwiseSame) {
    for (let i = 0; i < beforeKeys.length; i += 1) {
      if (JSON.stringify(beforeKeys[i]) !== JSON.stringify(afterKeys[i])) { bodyOtherwiseSame = false; break; }
    }
  }

  const beforeSections = sectionsOf(before && before.primary);
  const afterSections = sectionsOf(after && after.primary);
  if (!beforeSections || !afterSections) return { ok: false, evidence: { reason: 'sections-unreadable' } };
  const beforeOtherKeys = beforeSections.filter((_, i) => i !== op.sectionIndex && i !== op.sectionIndex + 1).map(sectionFields);
  const afterOtherKeys = afterSections.filter((_, i) => i !== op.sectionIndex).map(sectionFields);
  const othersUnchanged = JSON.stringify(beforeOtherKeys) === JSON.stringify(afterOtherKeys);

  return {
    ok: bodyOtherwiseSame && othersUnchanged,
    evidence: { bodyCountUnchanged, bodyOtherwiseSame, othersUnchanged, sectionCountBefore: beforeSections.length, sectionCountAfter: afterSections.length },
  };
}

function wholeTaskChecks(op, finalObservation) {
  const sections = sectionsOf(finalObservation && finalObservation.primary);
  const ok = Array.isArray(sections) && sections.length > op.sectionIndex && typeof sections[op.sectionIndex] === 'object' && sections[op.sectionIndex] !== null;
  return [{ name: `${op.id}: the merged section remains readable at index ${op.sectionIndex}`, ok }];
}

/** The clone's own text -- a later step CAN name it (the SAME discipline add_link's own target
 * text stays addressable after a preceding remove, per every other family's producedText). */
function producedText(op, target) {
  return target && typeof target.boundaryText === 'string' ? target.boundaryText : null;
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptRemoval(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  boundaryNumberingKept, plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  closingUnit, sectionFields,
};
