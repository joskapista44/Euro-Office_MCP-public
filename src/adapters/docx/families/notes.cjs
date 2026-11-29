'use strict';

const { EXACT_PARAGRAPH_LOOKUP, trackChangesRefusal } = require('./paragraph-lookup.cjs');
const { norm } = require('../inventory.cjs');
const { inlineTarget, keyText, selectorCheck } = require('./rich.cjs');
const { isExemptNote, pendingRevisionTargetGate, withPendingRevisionPreservation, textHostBlocks, noteKeyOf } = require('./doc-level-revision-exemption.cjs');
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets } = require('./track-on-bracket.cjs');

/** GH #479 U11.3f: the ONE note intent opened under track mode ON (U11.1b measured add_footnote REVERSIBLE; edit_* writes the note UNTRACKED, delete_* UNTRACKED, add_endnote is unmeasured --
 * all of those keep the blanket document-track-changes-on-unsupported refusal). */
const TRACKED_NOTE_INTENTS = Object.freeze(['add_footnote']);
const isTrackedNoteWrite = (primary, op) => !!op && TRACKED_NOTE_INTENTS.includes(op.intent) && isTrackModeOn(primary);

/**
 * DOCX `notes` family (M4 Wave 3): add_footnote, add_endnote (both P0). edit_footnote / edit_endnote /
 * delete_footnote / delete_endnote are NEW_INTENTS (capabilities.cjs), not among the 28 migrated
 * intents -- like comments.cjs's edit_comment / delete_comment, they are deliberately NOT routed
 * through field-contract.cjs's STEP_KEYS (no `selector`, direct content identification instead), so
 * the unknown-field refusal is re-implemented HERE, locally (EDIT_DELETE_STEP_KEYS below).
 *
 * Source oracle (joskapista44/euro-mcp f8c6d6cf, read-only) for add_footnote / add_endnote:
 *   target      docx-rich-structures.cjs:52-63 (paragraph / heading / list item, exactly one occurrence)
 *   lower       coedit-docx-rich-structures.cjs:46-47 (range.Select -> doc.AddFootnote/AddEndnote ->
 *               first paragraph AddText)
 *   L1          docx-rich-structures.cjs:89-93 (exactly one note with the text)
 *   retry       docx-agent-idempotency.cjs:189-200 (footnote: marker on the target + text once),
 *               :181-187 (endnote: text once)
 *   L2          docx-agent-whole-verify.cjs:77-78
 *
 * Measured live before migrating (test/live/docx-rich-probe*.live.cjs, 2026-09-24):
 *   - after AddFootnote the editor cursor stays INSIDE the note (GetCurrentFootEndnote() is an
 *     object), and in that state the next AddFootnote/AddEndnote returns null and a bookmark lands
 *     in the wrong place, while Search still sees the main body. The source restores the main body
 *     with SetDocPosType(0) through frame.evaluate -- the backdoor the owner brief forbids. Here the
 *     SAME callCommand ends with the public ApiDocument.MoveCursorToStart(), which returns the cursor
 *     to the main body (RemoveSelection() does not); both measured in probe 2, the final shape in
 *     probe 3 (backInMain after every note, the package carries every reference);
 *   - the reads (note texts, the reference markers on the target, the cursor context) are public
 *     getters in the driver's read-only query; a reference is an empty run styled
 *     'footnote reference' / 'endnote reference'.
 *
 * Where the target differs from the source, stated:
 *   L1          the note text exactly once AND the target carries one more reference of the kind AND
 *               the cursor is back in the main body (the source checked the text only).
 *   retry       SATISFIED only when the text is there exactly once and the target carries a
 *               reference of the kind (the source did this for footnotes; endnotes counted the text
 *               only). The text elsewhere without a reference on the target -> FAIL_CLOSED.
 *   selector    text or ref only.
 *
 * edit_footnote / edit_endnote / delete_footnote / delete_endnote: no source intent -- a genuinely
 * new capability, LIVE-probed (a dedicated research probe, two rounds; NOT run by this family's
 * author). Identification: `text` = the note's FIRST paragraph's full text, exact match, against
 * ApiDocument.GetFootnotesFirstParagraphs() / GetEndNotesFirstParagraphs() -- the SAME public call
 * read_notes already uses (docx-driver.cjs), never a new read surface. Zero or more than one match
 * is refused BEFORE dispatch, named, never resolved by position (same discipline as comments.cjs).
 *
 * EDIT is PUBLIC and measured working, v2 (GH #482 U3, LIVE-confirmed):
 * SELECTION-FREE for every paragraph the new text REPLACES IN PLACE (operate directly on the
 * ApiParagraph the identification step/the chain walk already found, never Select()/
 * GetCurrentFootEndnote() for those) -- the measured-broken path is a SELECTION-moving variant
 * (Select()+GetCurrentFootEndnote()+RemoveAllElements() on the WHOLE-NOTE wrapper, then Push() a
 * new paragraph): RemoveAllElements() there does not reduce the note to 0 elements (the engine
 * keeps one empty paragraph), so the new text lands as a SECOND paragraph, not a replacement.
 * Select()+GetCurrentFootEndnote() IS used, but ONLY when the new text needs MORE or FEWER
 * paragraphs than the note currently has (wrapper.Push()/wrapper.RemoveElement(), table.cjs:439's
 * own countdown convention for the latter) -- never for a paragraph that is merely being
 * rewritten in place. v1 wrote the in-place replacement with RemoveAllElements()+AddText(), which
 * LIVE-measured to destroy TWO things on the note's own ANCHOR (chain-index-0) paragraph: its
 * implicit, engine-created reference-mark run at element index 0 (the SAME run the read side's own
 * `noteText()` normalisation strips as a leading space) -- vanishing from the saved footnotes.xml/
 * endnotes.xml too, a genuinely new finding, not introduced by this fix (R_TODAY_CONTROL, GH #482
 * U2 v2 LIVE) -- and the OLD run's own formatting, because its TextPr read back empty once
 * RemoveAllElements() had already disposed the run object it came from. v2 therefore never calls
 * RemoveAllElements() on an existing paragraph at all -- but v2's own replacement (remove the OLD
 * run(s) by index, THEN append a NEW run cloned from the captured TextPr) LIVE-measured a THIRD
 * defect on the ANCHOR paragraph specifically (a genuinely new finding, GH #482): the
 * new run came back unformatted, and a stray empty run was left behind -- the non-anchor rewrite
 * (no reference mark, nothing surviving the removal) was already confirmed correct, so the defect
 * is tied to appending AFTER an untouched, pre-existing element (the reference mark), not to the
 * remove-then-create mechanism in general. v3 therefore does not remove-then-create at all when an
 * existing run is there to reuse: it REUSES that run IN PLACE (ClearContent()+AddText(), the SAME
 * primitive rewrite_paragraph's own rollback already uses on a run it does not want to replace,
 * text.cjs) -- its own TextPr is never touched, so the formatting survives the text change BY
 * CONSTRUCTION, and no AddElement call happens in this branch at all. A pushed (non-anchor)
 * paragraph has no reference mark, so the SAME routine simply starts at element index 0 there.
 * Multi-paragraph notes ARE now in scope for edit (v2): the write primitive computes delta =
 * newLines.length - liveChainLength on EVERY call, live-re-walked via GetNext() (never trusting
 * the stale read), and rewrites/grows/shrinks accordingly.
 *
 * DELETE has no public single-note removal call (CFootnotesController.RemoveFootnote /
 * CEndnotesController.RemoveEndnote are internal, unreachable from the Api. sandbox). The measured,
 * working candidate: the reference run -- a run styled 'footnote reference' / 'endnote reference',
 * the SAME style name read_notes' own noteRefs count already keys on (docx-driver.cjs) -- located by
 * a document-order walk of the body's own paragraphs (never Select()/SelectNoteReference(), which the
 * probe measured broken: selRet always false, and on footnotes the attempted "delete" corrupted the
 * note's own text instead of removing it), then ApiRun.Delete() on it directly. MEASURED: this removes
 * the note's content AND the reference from the SAVED document (footnotes.xml/endnotes.xml + the body
 * marker, zero orphans, footnote and endnote) -- but NOT from the in-session read: a fresh in-session
 * GetFootnotesFirstParagraphs() still lists the deleted note until a save+reopen. L1/L2 below therefore
 * verify a signal the probe measured DOES move in-session: the body-wide count of styled references of
 * this kind (summed per paragraph, the SAME field read_notes' noteRefs already carries) drops by
 * exactly one -- never the note list's own length.
 *
 * The note(list index) <-> reference(body-order index) MAPPING this identifies by is NOT itself a
 * per-note id (none exists, measured): it is POSITIONAL, and only trustworthy while the body's total
 * styled-reference count (this kind) equals the note list's own length -- the SAME invariant that
 * must hold for the identification to mean anything. This mapping is DELETE's OWN concern ONLY:
 * deleteNoteCommandBody is the only writer that locates anything by body-order POSITION (the
 * reference run at `refs[targetIndex]`, module doc below); edit_footnote/edit_endnote operate
 * directly on the ApiParagraph the list identification already found, by VALUE, never by position,
 * and so this precondition does not apply to edit at all (CORRECTED below -- it originally did,
 * and that was a real defect, LIVE-confirmed). Before any delete write, the precondition is
 * re-verified from the fresh read (never assumed): a mismatch (a styled reference outside a note
 * context -- a table, a header, a hand-styled run -- an unreadable paragraph, or an unreadable
 * count) refuses, named, 0 writes, NEVER silently guessed into working.
 *
 * CORRECTED (GH #377 U2c LIVE r2): the precondition above used to gate EDIT
 * too, unconditionally. On a LIVE document this made edit_footnote/edit_endnote FAIL on nearly
 * every real document, for two CONFIRMED-BY-CODE-READING reasons, neither of which has anything to
 * do with the note being edited:
 *   (a) ANY paragraph anywhere in the document whose rich-properties are unreadable (docx-driver.cjs's
 *       own `childFailure` -- e.g. a hyperlink wrapping a bookmark, a documented LIVE throw class,
 *       GH #311/#312) carries `noteRefs` as an `UNOBSERVABLE:...` STRING instead of an object, for
 *       BOTH kinds at once (the driver reads hyperlinks and noteRefs together, one failure poisons
 *       both) -- sumNoteRefs then returns null for the WHOLE document, for either kind, regardless
 *       of which note is being touched.
 *   (b) a note anchored on a paragraph INSIDE A TABLE CELL is listed by
 *       GetFootnotesFirstParagraphs()/GetEndNotesFirstParagraphs() (it has no scope restriction) but
 *       is INVISIBLE to sumNoteRefs: inventory.cjs's own `attachTo()` -- the function that reads
 *       `noteRefs` onto a block -- is called ONLY for top-level `paragraph`/`heading` blocks and
 *       `list` items, NEVER for a table cell's paragraphs (inventory.cjs, confirmed by reading the
 *       call sites). A document with even one table-anchored note of a kind therefore NEVER passes
 *       the map precondition for that kind again, for ANY note of it -- a permanent, document-wide
 *       refusal, not a transient one.
 * Both are REAL, CONFIRMED-BY-CODE gaps -- NOT fixed here, named instead: extending sumNoteRefs (and
 * the live body-walk in deleteNoteCommandBody) to also count/walk table-cell paragraphs is a SEPARATE,
 * larger capability (it needs inventory.cjs itself to attach `noteRefs` to cell paragraphs, which no
 * family currently does) -- out of scope for this fix, and NOT attempted here half-done (teaching the
 * COUNT about table cells without ALSO teaching the live DELETE walk the same body-order, including
 * cells, would let the two disagree on ordering and delete the WRONG note -- see the module doc below,
 * and the dedicated RED test, for why this is refused rather than risked). (a) has no comparable
 * workaround named here either: a single unreadable paragraph anywhere still blocks every delete of
 * either kind -- the enriched evidence below at least NAMES which paragraph and why, so this is no
 * longer a silent, undiagnosable "unverified".
 *
 * CORRECTED by the product-path LIVE run (GH #377 U2c r8): the staleness above was measured with RAW
 * callCommand reads. Through the product's own write-time observation the note LIST already shrinks
 * in-session after a delete (outcome B below), so the map invariant stays consistent and a later
 * delete of the SAME kind -- in the same task or session -- is NOT blocked (LIVE: two delete_footnote
 * steps in one task, both APPLIED and verified, both notes gone after save + reopen). The stale
 * shape (outcome A) stays accepted, because the raw read did measure it. edit_footnote/edit_endnote
 * never consult the map at all.
 *
 * Run formatting inside a note: v3 (GH #482) REUSES the OLD first run of a rewritten paragraph in
 * place (ClearContent()+AddText()), so its own TextPr survives the text change untouched; a grown
 * paragraph beyond the old chain's length clones the LAST old paragraph's own TextPr onto a NEW
 * run instead (there is no "old paragraph i" to reuse). A paragraph with more than one run before
 * the edit (e.g. half bold, half plain) is NAMED, not guessed: only the FIRST run is kept (and
 * reused), every OTHER pre-existing run on that line is removed -- the SAME "the first source
 * run's own value wins" convention text.cjs's own control-rewrite already uses elsewhere in this
 * codebase -- so the rest of the paragraph's own formatting is NOT preserved piecewise: the whole
 * paragraph becomes one run. v1's own defect (RemoveAllElements()+AddText(), no run properties at
 * all, AND -- a LIVE finding v1 never measured -- the note's own implicit reference-mark run at
 * the anchor paragraph's element index 0 vanishing too) and v2's own defect (a LIVE finding on the
 * anchor path specifically: the newly created, cloned-TextPr run came back unformatted, with a
 * stray empty run left behind) are both avoided by the SAME change: v3 never calls
 * RemoveAllElements(), and never removes-then-recreates a run it could instead reuse in place.
 */

const KIND = Object.freeze({ add_footnote: 'footnote', add_endnote: 'endnote' });
const EDIT_DELETE_KIND = Object.freeze({ edit_footnote: 'footnote', delete_footnote: 'footnote', edit_endnote: 'endnote', delete_endnote: 'endnote' });
const EDIT_DELETE_STEP_KEYS = Object.freeze({
  edit_footnote: Object.freeze(['intent', 'id', 'dependsOn', 'text', 'newText', 'newLines']),
  edit_endnote: Object.freeze(['intent', 'id', 'dependsOn', 'text', 'newText', 'newLines']),
  delete_footnote: Object.freeze(['intent', 'id', 'dependsOn', 'text']),
  delete_endnote: Object.freeze(['intent', 'id', 'dependsOn', 'text']),
});

// GH #482 (U3, LANDED, LIVE-confirmed): `newLines` (string[]) is the `newText` (string)
// ALTERNATIVE, mutually exclusive -- the header-footer.cjs own "lines" mode's EXISTING convention
// (`hasText === hasLines`, header-footer.cjs:230), not a new invention. `newLines.length === 1` ⟺
// `newText` -- byte-identical internal shape (`operation.newText`), so every single-paragraph
// caller (the vast majority) is untouched. `newLines.length > 1` carries as `operation.newLines`
// (array) instead -- the ONLY place that reads it is `targetLines()` below, which every
// downstream function (classify, lower, verify, producedText) calls instead of touching
// `op.newText`/`op.newLines` directly, so there is exactly one place that knows the two shapes
// collapse to "the target paragraph texts, in order".
const MAX_NOTE_LINES = 200; // docx-write-tools.cjs HF_LINES uses the SAME upper bound

/** The edit's target paragraph texts, in order, from either input shape -- the ONLY place that
 * reads `op.newText`/`op.newLines` for an edit_footnote/edit_endnote operation. */
function targetLines(op) {
  return Array.isArray(op.newLines) ? op.newLines : [op.newText];
}

function plan(step, index) {
  if (EDIT_DELETE_KIND[step.intent]) {
    const keys = EDIT_DELETE_STEP_KEYS[step.intent];
    for (const key of Object.keys(step)) {
      if (!keys.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
    }
    if (typeof step.text !== 'string' || !norm(step.text)) return { ok: false, detail: `step ${index}: ${step.intent} requires a non-empty text (the note's existing first-paragraph text)` };
    const common = { id: step.id || `s${index}`, intent: step.intent, text: step.text, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
    if (step.intent.startsWith('edit_')) {
      const hasNewText = typeof step.newText === 'string';
      const hasNewLines = Array.isArray(step.newLines);
      // GH #482 U3: the exactly-one-of DECISION moves to classify() -- a plan()-
      // level refusal here never reaches the receipt with a NAMED reason (mapExecutionResult's own
      // plan-failed outcome has no path for plan()'s `detail` string; a shared-file gap, out of
      // scope here). classifyInner's own `docx-note-edit-text-and-lines-exclusive` check DOES
      // surface (the SAME mechanism docx-note-multi-paragraph-not-supported/docx-note-ambiguous
      // already use: a FAIL_CLOSED operation, with evidence, reaches the receipt). The per-field
      // SHAPE checks below (non-empty, length bounds) stay here -- cheap, and orthogonal to which
      // field was chosen.
      if (hasNewText && !norm(step.newText)) return { ok: false, detail: `step ${index}: ${step.intent} requires a non-empty newText` };
      if (hasNewLines) {
        if (step.newLines.length < 1 || step.newLines.length > MAX_NOTE_LINES) return { ok: false, detail: `step ${index}: ${step.intent} newLines must have 1-${MAX_NOTE_LINES} entries` };
        for (const line of step.newLines) if (typeof line !== 'string' || !norm(line)) return { ok: false, detail: `step ${index}: ${step.intent} every newLines entry must be a non-empty string` };
      }
      if (hasNewText === hasNewLines) return { ok: true, operation: { ...common, ...(hasNewText ? { newText: step.newText } : {}), ...(hasNewLines ? { newLines: step.newLines } : {}) } };
      if (hasNewText) return { ok: true, operation: { ...common, newText: step.newText } };
      if (step.newLines.length === 1) return { ok: true, operation: { ...common, newText: step.newLines[0] } };
      return { ok: true, operation: { ...common, newLines: step.newLines } };
    }
    return { ok: true, operation: common }; // delete_footnote / delete_endnote
  }
  const s = selectorCheck(step, index);
  if (!s.ok) return s;
  if (!KIND[step.intent]) return { ok: false, detail: `step ${index}: ${step.intent} is not a notes intent` };
  if (typeof step.text !== 'string' || !norm(step.text)) return { ok: false, detail: `step ${index}: ${step.intent} requires a non-empty text` };
  return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, selector: step.selector, text: step.text, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
}

/** The note texts of this kind, from the fresh read; null = unread. */
function noteTexts(primary, kind) {
  const d = primary && primary.document;
  const list = d ? d[`${kind}s`] : null;
  return Array.isArray(list) ? list : null;
}

/** The state that decides both classification and verification, from ONE observation. */
function noteState(primary, op) {
  const kind = KIND[op.intent];
  const t = inlineTarget(primary, keyText(op));
  if (!t.ok) return { ok: false, reason: `${op.intent}-${t.reason}`, count: t.count };
  const texts = noteTexts(primary, kind);
  if (!texts) return { ok: false, reason: `${kind}s-unreadable`, text: t.text };
  const refs = t.node.noteRefs;
  if (!refs || !Number.isInteger(refs[kind])) return { ok: false, reason: 'note-references-unreadable', text: t.text };
  const d = primary.document;
  return { ok: true, kind, text: t.text, count: texts.filter(x => norm(x) === norm(op.text)).length, refs: refs[kind], inMainBody: d.inMainBody };
}

// ---- edit_footnote / edit_endnote / delete_footnote / delete_endnote: shared state -------------

/** The body-wide count of styled references of `kind`, summed across every paragraph/heading block's
 * own noteRefs (the SAME field read_notes' own per-paragraph count already carries) -- null if ANY
 * contributing block's count is unreadable (never a partial sum guessed from the readable ones). */
function sumNoteRefs(primary, kind) {
  let total = 0;
  for (const b of (primary && primary.blocks) || []) {
    if (b.kind !== 'paragraph' && b.kind !== 'heading') continue;
    const r = b.noteRefs;
    if (!r || typeof r !== 'object' || !Number.isInteger(r[kind])) return null;
    total += r[kind];
  }
  return total;
}

/** GH #377 (fix5): the SAME body-wide count as sumNoteRefs above, but summed from the driver's own
 * per-live-paragraph noteRefs (document.rawNoteRefs, inventory.cjs) instead of from inventory BLOCKS --
 * positional, never re-matched by text, so it is immune to attachTo()'s own ambiguous-text-match
 * null-out (two or more live top-level paragraphs sharing the SAME text, most commonly two empty
 * paragraphs after an image/shape/chart/table anchor -- module doc above, gap (c)). null if the raw
 * list itself is unavailable, or if ANY entry's own driver read failed (gap (a), unchanged).
 *
 * POPULATION CAVEAT, named rather than fixed (the only consumer, deleteNoteCommandBody's live
 * pre-write walk, re-verifies this exact count independently before any write, so a mismatch here
 * can only cause a FALSE REFUSAL, never a wrong delete): the driver's raw per-paragraph list EXCLUDES
 * every top-level paragraph whose own text is empty (docx-driver.cjs's per-paragraph read; an
 * image/shape/chart/table anchor paragraph has none). deleteNoteCommandBody's live walk does NOT
 * exclude them -- it scans every top-level element's direct children for a styled reference run
 * unconditionally. A reference run living ALONE inside an otherwise-empty paragraph (the run itself
 * carries no text, so the paragraph's own GetText() would be '') would therefore be undercounted
 * here but still found live. The two walks' populations are measured EQUAL on every case this unit
 * has seen (no family ever anchors a note on a paragraph with no other content) -- not proven equal
 * for every possible document. */
function sumNoteRefsRaw(primary, kind) {
  const list = primary && primary.document && Array.isArray(primary.document.rawNoteRefs) ? primary.document.rawNoteRefs : null;
  if (!list) return null;
  let total = 0;
  for (const r of list) {
    if (!r || typeof r !== 'object' || !Number.isInteger(r[kind])) return null;
    total += r[kind];
  }
  return total;
}

/** Diagnostic detail for a null sumNoteRefs: the first paragraph/heading block whose own `noteRefs`
 * for `kind` is not a valid integer -- its index, its block kind, and the raw value (an
 * `UNOBSERVABLE:...` string from a childFailure, docx-driver.cjs; or an absent/wrong-shaped field).
 * Only meaningful when sumNoteRefs itself returned null (a mismatched but non-null total has no
 * single offending block -- it is a COUNT gap, e.g. a table-anchored note, module doc above). */
function firstUnreadableNoteRefsBlock(primary, kind) {
  const blocks = (primary && primary.blocks) || [];
  for (let i = 0; i < blocks.length; i += 1) {
    const b = blocks[i];
    if (b.kind !== 'paragraph' && b.kind !== 'heading') continue;
    const r = b.noteRefs;
    if (!r || typeof r !== 'object' || !Number.isInteger(r[kind])) return { blockIndex: i, blockKind: b.kind, noteRefsValue: r === undefined ? null : r };
  }
  return null;
}

/** The state that decides classification and verification for edit_footnote / edit_endnote /
 * delete_footnote / delete_endnote, from ONE observation: the target note, EXACTLY identified by its
 * first-paragraph text (read_notes' own identity space, shared by both). EDIT then checks ONLY its
 * chain (single-paragraph, complete) -- never the reference-map precondition, which is DELETE's own
 * concern (module doc above, CORRECTED). DELETE checks the note(list index) <-> reference(body-order
 * index) mapping's own consistency precondition (the body's total styled-reference count of this
 * kind must equal the note list's own length -- otherwise the positional mapping it would dispatch
 * on means nothing, and NOTHING is written), its evidence enriched with WHICH block is unreadable
 * when that is the cause (firstUnreadableNoteRefsBlock above), never a bare, undiagnosable refusal. */
function noteEditDeleteState(primary, op) {
  const kind = EDIT_DELETE_KIND[op.intent];
  const d = primary && primary.document;
  const texts = noteTexts(primary, kind);
  if (!texts) return { ok: false, reason: `${kind}s-unreadable` };
  const idx = [];
  for (let i = 0; i < texts.length; i += 1) if (norm(texts[i]) === norm(op.text)) idx.push(i);
  if (idx.length === 0) return { ok: false, reason: 'docx-note-target-not-found' };
  if (idx.length > 1) return { ok: false, reason: 'docx-note-ambiguous', count: idx.length };

  if (op.intent.startsWith('edit_')) {
    const chains = d && d[`${kind}Chains`];
    const chain = Array.isArray(chains) ? chains[idx[0]] : null;
    if (!chain || chain.complete !== true) return { ok: false, reason: 'docx-note-chain-unobservable' };
    // GH #482 U3: a multi-paragraph EXISTING chain is no longer refused here -- the write
    // primitive (editNoteCommandBody below) now handles an arbitrary old-length/new-length delta
    // (grow via Push(), shrink via RemoveElement(), same-length rewrite in place), so the only
    // thing this function still needs from the chain is its own paragraph TEXTS, for the
    // SATISFIED-retry comparison in classifyInner (which must compare the WHOLE chain, not just
    // the first paragraph -- a first-paragraph-only match could be SATISFIED while paragraph 2+
    // still differs).
    return { ok: true, kind, index: idx[0], text: texts[idx[0]], listLength: texts.length, chainParagraphs: chain.paragraphs };
  }

  const refTotal = sumNoteRefs(primary, kind);
  if (refTotal !== null && refTotal === texts.length) return { ok: true, kind, index: idx[0], text: texts[idx[0]], refTotal, listLength: texts.length };
  // GH #377 (fix5): the block-based sum failed or mismatched -- try the raw, positional sum before
  // refusing (sumNoteRefsRaw's own doc comment above names when this is safe and what it does not fix).
  const refTotalRaw = sumNoteRefsRaw(primary, kind);
  if (refTotalRaw !== null && refTotalRaw === texts.length) return { ok: true, kind, index: idx[0], text: texts[idx[0]], refTotal: refTotalRaw, refTotalSource: 'raw-fallback', listLength: texts.length };
  const unreadable = refTotal === null ? firstUnreadableNoteRefsBlock(primary, kind) : null;
  return { ok: false, reason: 'docx-note-reference-map-unverified', refTotal, refTotalRaw, listLength: texts.length, ...(unreadable ? { unreadable } : {}) };
}

// ---- classify / resolve -------------------------------------------------------------------------

/**
 * GH #418 v2: a pre-existing, MORE SPECIFIC FAIL_CLOSED reason from this family's own
 * classifyInner() (e.g. a feature-specific unreadable-list refusal) always wins -- the
 * document-wide tracked-changes check only overrides a result that was about to let a
 * write through (APPLY/SATISFIED). This still refuses EVERY dispatch on a document whose
 * track-changes state is unobservable or carries a pending revision (paragraph-lookup.cjs's
 * own header comment has the full reasoning), it just never masks a MORE specific existing
 * refusal with the generic one.
 */
function classify(primary, op) {
  const result = classifyInner(primary, op);
  if (result.state !== 'FAIL_CLOSED') {
    const trackGate = trackChangesRefusal(primary);
    const pendingOnly = !!trackGate && !!trackGate.evidence && trackGate.evidence.reason === 'document-has-pending-revisions';
    // GH #479 U10.10: this family's own copy of the document-wide gate honors the same exemption as the adapter-level one -- `document-has-pending-revisions` ONLY -- and only
    // past the dispatch-BEFORE target gate (see noteGateHosts for what the host is). A SATISFIED retry writes nothing, so it needs no gate.
    if (pendingOnly && isExemptNote(op)) {
      if (result.state !== 'APPLY') return result;
      const h = noteGateHosts(primary, op);
      return pendingRevisionTargetGate(primary, op, h.blocks, [], h.notes) || result;
    }
    // GH #479 U11.3f: under track mode ON the measured intent (add_footnote) steps past the document-wide `document-track-changes-on-unsupported` -- ONLY that reason; a pending revision or an
    // unobservable revision state still refuses, and the write is re-proven in verify.
    const trackOnOnly = !!trackGate && !!trackGate.evidence && trackGate.evidence.reason === 'document-track-changes-on-unsupported';
    if (trackGate && !(trackOnOnly && isTrackedNoteWrite(primary, op))) return trackGate;
  }
  return result;
}
/**
 * GH #479 U10.10: the host of a note write for pendingRevisionTargetGate.
 *   add_footnote / add_endnote   the body block(s) holding the anchor text (the reference mark is added there); no note host (a new note cannot be a pending change)
 *   edit_*                       the NOTE itself (kind + index in the note list); the body is not touched, so no host block
 *   delete_*                     the NOTE and the body block holding its reference mark -- the k-th styled reference of the kind in body order, found by summing the blocks' own
 *                                reference counts; `null` blocks (named unknown, the gate fails closed) when the counts are unreadable or do not add up to the note list's length
 */
function noteGateHosts(primary, op) {
  if (!EDIT_DELETE_KIND[op.intent]) {
    const t = inlineTarget(primary, keyText(op));
    return { blocks: t.ok ? textHostBlocks(primary, t.text) : null, notes: [] };
  }
  const kind = EDIT_DELETE_KIND[op.intent];
  const s = noteEditDeleteState(primary, op);
  if (!s.ok) return { blocks: null, notes: [] };
  const notes = [noteKeyOf({ kind, index: s.index })];
  if (op.intent.startsWith('edit_')) return { blocks: [], notes };
  const texts = noteTexts(primary, kind);
  const blocks = (primary && primary.blocks) || [];
  let cum = 0;
  let host = null;
  for (let i = 0; i < blocks.length; i += 1) {
    const b = blocks[i];
    if (b.kind !== 'paragraph' && b.kind !== 'heading') continue;
    const r = b.noteRefs;
    if (!r || typeof r !== 'object' || !Number.isInteger(r[kind])) return { blocks: null, notes };
    if (host === null && cum + r[kind] > s.index) host = i;
    cum += r[kind];
  }
  return { blocks: host !== null && Array.isArray(texts) && cum === texts.length ? [host] : null, notes };
}
function classifyInner(primary, op) {

  if (EDIT_DELETE_KIND[op.intent]) {
    if (op.intent.startsWith('edit_')) {
      // GH #482 U3: exactly one of newText/newLines, NAMED and surfaced in the
      // receipt (plan() no longer refuses this -- see plan()'s own comment above). A pure
      // operation-shape check, so it runs before any document read.
      const hasNewText = typeof op.newText === 'string';
      const hasNewLines = Array.isArray(op.newLines);
      if (hasNewText === hasNewLines) return { state: 'FAIL_CLOSED', evidence: { reason: 'docx-note-edit-text-and-lines-exclusive' } };
    }
    const s = noteEditDeleteState(primary, op);
    if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, count: s.count, ...(s.reason === 'docx-note-reference-map-unverified' ? { refTotal: s.refTotal, refTotalRaw: s.refTotalRaw, listLength: s.listLength, ...(s.unreadable ? { unreadable: s.unreadable } : {}) } : {}) } };
    if (op.intent.startsWith('edit_')) {
      // GH #482 U3: SATISFIED must compare the WHOLE chain, not just the first paragraph -- a
      // first-paragraph-only match (the old `s.text === op.newText` check) would claim "already
      // done" while a later paragraph in a grown/shrunk/multi-line note still differs.
      const lines = targetLines(op);
      const same = Array.isArray(s.chainParagraphs) && s.chainParagraphs.length === lines.length && s.chainParagraphs.every((t, i) => t === lines[i]);
      if (same) return { state: 'SATISFIED', evidence: { text: s.text, proof: `fresh-live-${s.kind}-text-already-present` } };
    }
    return { state: 'APPLY', evidence: { text: s.text, refTotalBefore: s.refTotal, ...(s.refTotalSource ? { refTotalSource: s.refTotalSource } : {}) } }; // a real edit, or delete (the target exists and the map verifies)
  }
  const s = noteState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, count: s.count, text: s.text } };
  if (s.count === 1 && s.refs >= 1) return { state: 'SATISFIED', evidence: { text: s.text, note: op.text, proof: `fresh-live-${s.kind}-text-once-and-reference-on-target` } };
  if (s.count > 1) return { state: 'FAIL_CLOSED', evidence: { reason: `${s.kind}-duplicated`, text: s.text, count: s.count } };
  if (s.count === 1) return { state: 'FAIL_CLOSED', evidence: { reason: `${s.kind}-text-without-reference-on-target`, text: s.text } };
  if (s.inMainBody !== true) return { state: 'FAIL_CLOSED', evidence: { reason: 'editor-not-in-main-body', text: s.text, inMainBody: s.inMainBody } };
  return { state: 'APPLY', evidence: { text: s.text, refsBefore: s.refs } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (op && EDIT_DELETE_KIND[op.intent]) {
    const s = noteEditDeleteState(primary, op);
    if (!s.ok) return { ok: false, target: null, selector, ambiguity: s.reason.replace(/[-:/]/g, '_').toUpperCase() };
    return { ok: true, target: { kind: 'note_edit_delete', intent: op.intent, text: op.text, ...(op.intent.startsWith('edit_') ? { newText: op.newText, ...(Array.isArray(op.newLines) ? { newLines: op.newLines } : {}) } : {}) }, selector, ambiguity: null };
  }
  let text = selector && selector.text;
  if (selector && selector.ref !== undefined) {
    const ref = ctx.refs && ctx.refs[selector.ref];
    text = ref && ref.evidence && ref.evidence.text;
    if (typeof text !== 'string') return { ok: false, target: null, selector, ambiguity: 'REF_WITHOUT_TEXT' };
    if (op && typeof op.refText === 'string' && norm(op.refText) !== norm(text)) return { ok: false, target: null, selector, ambiguity: 'REF_RESULT_MISMATCH' };
  }
  const t = inlineTarget(primary, text);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: t.reason.replace(/^target-/, '').toUpperCase() };
  // GH #479 U11.3f: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read classify() relies on.
  return { ok: true, target: { kind: t.kind, text: t.text, ...(isTrackedNoteWrite(primary, op) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (EDIT_DELETE_KIND[op.intent]) {
    const sameNewText = !op.intent.startsWith('edit_') || JSON.stringify(target && targetLines(target)) === JSON.stringify(targetLines(op));
    const same = target && target.kind === 'note_edit_delete' && target.intent === op.intent && target.text === op.text && sameNewText;
    return same ? { ok: true } : { ok: false, dispatched: false, detail: 'note-edit-delete-target-unresolved' };
  }
  return target && typeof target.text === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'note-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  if (EDIT_DELETE_KIND[op.intent]) {
    const kind = EDIT_DELETE_KIND[op.intent];
    const isEdit = op.intent.startsWith('edit_');
    const meta = Object.freeze({ family: 'notes', action: isEdit ? 'editNote' : 'deleteNote', kind, text: target.text, ...(isEdit ? { newText: target.newText, ...(Array.isArray(target.newLines) ? { newLines: target.newLines } : {}) } : {}) });
    return { kind: 'callCommand', body: isEdit ? editNoteCommandBody(meta) : deleteNoteCommandBody(meta), meta };
  }
  const meta = Object.freeze({ family: 'notes', action: 'note', kind: KIND[op.intent], targetText: target.text, text: op.text });
  // GH #479 U11.3f: under track mode ON the family's OWN, unchanged add-note command body (public API) runs inside the track bracket; same meta plus the `tracked` mark and the session-identity gate.
  if (target.__trackedWrite === true && TRACKED_NOTE_INTENTS.includes(op.intent)) {
    return { kind: 'callCommand', body: trackedBracketBody(commandBody(meta), { receiptOnUndefined: true, writeFailureReason: 'add-note-tracked-write-threw' }), meta: Object.freeze({ ...meta, tracked: true, sessionAuthor: true }) };
  }
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand: the cursor must be in the main body; the note is attached at the end of the
 * target's selected range; the command ends by returning the cursor to the main body (measured,
 * see header) -- on every path after the note exists.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
  if (!doc || doc.GetCurrentFootEndnote() !== null) return;
${EXACT_PARAGRAPH_LOOKUP}
  const target = unitRangeOf(m.targetText, true); // a run+link unit too: the note goes at the range's end (paragraph-lookup.cjs)
  if (!target || String(target.GetText(textOpts) || '') !== m.targetText) return;
  target.Select();
  const note = m.kind === 'footnote' ? doc.AddFootnote() : doc.AddEndnote();
  if (!note) { doc.MoveCursorToStart(); return; }
  try { const first = note.GetElement(0); if (first) first.AddText(m.text); } finally { doc.MoveCursorToStart(); }
} catch (_) {}
`;
}

/**
 * edit_footnote / edit_endnote (v2, GH #482 U3): re-finds the note by its first-paragraph text in
 * the LIVE list (never the stale read), requires EXACTLY one match, then re-walks its CURRENT
 * chain live via GetNext() (never trusting the stale read's own chain length -- the SAME discipline
 * v1 already had, just now re-used for a chain that may be longer than one). `m.newLines` is
 * ALWAYS an array here (lower() carries it; a plain single-paragraph `newText` arrives as
 * `m.newText` only, normalised to a one-entry array below) -- `delta = newLines.length -
 * liveChainLength` decides: `delta === 0` rewrites every paragraph in place; `delta > 0` rewrites
 * the overlap then Push()es the rest (Select()+GetCurrentFootEndnote(), the SAME container
 * add_footnote already uses); `delta < 0` rewrites the overlap then RemoveElement()s the rest,
 * highest index first (table.cjs:439's own countdown convention).
 *
 * Each in-place rewrite (`rewriteOne`) NEVER calls RemoveAllElements() -- the LIVE-measured cause
 * of v1's two defects (module doc above): it finds the paragraph's own run-type elements
 * (starting the scan at element index 1 for the chain's ANCHOR paragraph, which carries an
 * implicit reference-mark run at index 0 that is never touched; at index 0 for every OTHER
 * paragraph, which has no such run). v3 (GH #482, a LIVE finding on the anchor path only --
 * the non-anchor rewrite, start=0 with nothing surviving the removal, was already confirmed
 * correct): the FIRST such run is REUSED IN PLACE (ClearContent()+AddText(), the SAME primitive
 * text.cjs's own rollback already uses on a run it does not want to replace) rather than removed
 * and recreated -- its own TextPr is never touched, so the run's formatting survives the text
 * change BY CONSTRUCTION, never cloned onto a new run (v2's own CreateRun()+SetTextPr(clonedPr)+
 * AddElement(nr, start) left the new run unformatted and a stray empty run behind on the real
 * engine, on the anchor path specifically). Any EXTRA pre-existing run (the mixed-formatting
 * case: two runs collapsing onto one target line) is removed BEFORE the reused run is touched,
 * highest index first (ApiParagraph.RemoveElement()) -- v8 (GH #482, a LIVE finding on the
 * two-content-run anchor): removing first, mutating last, means every removal index is still
 * valid against a paragraph nothing has mutated yet, and the reused run is never found again by
 * a re-looked-up index afterward (only by the object reference already held). None of the
 * removed indices depend on each other's removal, since every one of them is strictly above the
 * reused run's own index, and the reference mark (and everything before the scan's start) is
 * never in that removal range. A paragraph with no
 * existing run at all (the anchor stripped down to just its reference mark) simply gets a fresh,
 * unformatted run appended (Api.CreateRun()+AddElement() at the scan's start index); nothing is
 * removed. SELECTION-FREE for every in-place rewrite; Select()/GetCurrentFootEndnote() only for
 * Push/RemoveElement on the whole-note container, when the chain's own LENGTH is changing.
 */
function editNoteCommandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
  if (!doc) return;
  const newLines = Array.isArray(m.newLines) ? m.newLines : [m.newText];
  const noteText = x => String(x.GetText(textOpts) || '').replace(/^\\s+|[\\r\\n]+$/g, ''); // the SAME normalisation as the read's noteText (a note's own reference mark leaves a leading space)
  const firsts = (m.kind === 'footnote' ? doc.GetFootnotesFirstParagraphs() : doc.GetEndNotesFirstParagraphs()) || [];
  const hits = firsts.filter(p => noteText(p) === m.text);
  if (hits.length !== 1) return;

  // re-walk the LIVE chain, never trusting the stale read's own length (the SAME GetNext()
  // convention the read side's own noteChains uses, docx-driver.cjs).
  const oldParagraphs = [hits[0]];
  { let p = hits[0], guard = 0; while (guard < 40) { let next = null; try { next = p.GetNext(); } catch (_e) { break; } if (!next) break; oldParagraphs.push(next); p = next; guard += 1; } }

  const rewriteOne = (p, isAnchor, text) => {
    try {
      const start = isAnchor ? 1 : 0; // index 0 of the anchor paragraph is the implicit reference-mark run -- never touched
      const scanRuns = () => {
        const n = p.GetElementsCount();
        const out = [];
        for (let j = start; j < n; j += 1) {
          const el = p.GetElement(j);
          if (!el || typeof el.GetClassType !== 'function' || el.GetClassType() !== 'run') continue;
          let t = '';
          try { t = String((typeof el.GetText === 'function' ? el.GetText({ Numbering: false }) : '') || ''); } catch (_e) {}
          out.push({ idx: j, el, whitespaceOnly: t.trim() === '' });
        }
        return out;
      };
      // v4 (GH #482, a LIVE finding, point B): the anchor paragraph can carry a
      // WHITESPACE-ONLY separator run between the reference mark and the real content run (the
      // SAME category the read side's own noteParagraphFormats contentRuns filter already
      // excludes) -- v3 picked "the first run-type element" regardless, so on a [ref, whitespace,
      // bold-text] anchor it reused the whitespace run as the format/text source, explaining both
      // the "not bold" and the "stray extra run" symptoms the v3 fix did not resolve. The run
      // REUSED as the format/text source is the first NON-whitespace one.
      let runs = scanRuns();
      const contentIdx = runs.findIndex(r => !r.whitespaceOnly);
      if (contentIdx === -1) {
        // nothing to reuse as a format source (only whitespace-only runs, or none at all) --
        // v10 (GH #482, the v9 stepwise LIVE diagnostic): re-scan before EVERY removal here too
        // (see the loop below for why), highest remaining index first.
        for (;;) {
          const fresh = scanRuns();
          if (fresh.length === 0) break;
          try { p.RemoveElement(fresh[fresh.length - 1].idx); } catch (_e) { break; }
        }
        const nr = Api.CreateRun();
        nr.AddText(text);
        p.AddElement(nr, start);
        return null;
      }
      // v3 (GH #482, a LIVE finding): reuse the chosen run IN PLACE (ClearContent()+AddText(),
      // the SAME primitive text.cjs's own replaceRunText/rollback already uses on a run it does
      // NOT want to replace, e.g. text.cjs:1113) instead of v2's CreateRun()+SetTextPr(clonedPr)+
      // AddElement(nr, start) -- v2 LEFT THE NEW RUN UNFORMATTED and a stray empty run behind on
      // the real engine. Reusing the run sidesteps both symptoms BY CONSTRUCTION: the run's own
      // TextPr is never touched, and no AddElement call happens in this branch at all.
      // v10 (GH #482, the v9 stepwise LIVE diagnostic -- a LIVE finding v8's own offline NEG
      // control could not reproduce): the real engine can remove an ADJACENT run as a SIDE
      // EFFECT of a single RemoveElement call (an empty/whitespace-only neighbour silently
      // collapses too), so no index computed before a removal is trustworthy after one -- v8's
      // own "remove first, mutate last" order still used ONE pre-computed index list for every
      // removal in the loop, and the second removal's stale index landed on the just-shifted
      // reuse run instead of its intended target, erasing it. v10 removes this window two ways:
      // (1) whitespace-only runs are NEVER explicitly removed here at all -- the engine already
      // collapses them on its own, and the primitive's own goal (formatting preservation) never
      // needed their removal; (2) only a genuine EXTRA content run (the mixed-formatting case) is
      // removed, one at a time, re-scanning the paragraph FRESH before every single removal and
      // relocating the reuse run by OBJECT IDENTITY (never by index, which may have moved).
      // v11 (GH #482, LIVE finding on v10 -- a MIXED round left the document half-edited, the
      // SECOND content run surviving): v10's own relocation (\`fresh.findIndex(r => r.el ===
      // first.el)\`) assumed GetElement() returns the SAME wrapper object across calls for the
      // SAME underlying run -- the real engine does NOT: every fresh scan hands back a BRAND NEW
      // wrapper, so \`reuseIdx\` was always -1 and the removal loop exited on its FIRST iteration,
      // silently skipping every extra content run. v11 never tracks an object at all: BY
      // CONSTRUCTION, nothing before the reuse run is ever removed in this loop (the branch above
      // only runs when a content run exists), so the reuse run IS, on every fresh scan, simply
      // "the paragraph's own first non-whitespace run" -- re-derived the SAME way the initial scan
      // above already computes it, never carried forward as a reference.
      for (;;) {
        const fresh = scanRuns();
        const reuseIdx = fresh.findIndex(r => !r.whitespaceOnly);
        if (reuseIdx === -1) break; // the reuse run itself is gone -- should not happen, nothing left to remove safely
        const extra = fresh.slice(reuseIdx + 1).find(r => !r.whitespaceOnly);
        if (!extra) break;
        try { p.RemoveElement(extra.idx); } catch (_e) { break; }
      }
      const reuse = scanRuns().find(r => !r.whitespaceOnly);
      if (!reuse) return { error: 'rewrite-reuse-run-vanished' }; // named rather than silently guessed -- should not happen, the loop above never removes it
      try { reuse.el.ClearContent(); } catch (_e) {}
      reuse.el.AddText(text);
      // v10 point 4: verify, in this SAME callCommand, that the paragraph's
      // own text now equals what was just written -- a named mismatch here is the SAME class of
      // engine side effect this fix targets, surfacing it before the executor's own, separate
      // after-write read (L1, families/notes.cjs's own verifyEditDeletePrimitive) would otherwise
      // have to discover it.
      let verifyText = null;
      try { verifyText = String((typeof p.GetText === 'function' ? p.GetText({ Numbering: false }) : '') || '').replace(/^\\s+|[\\r\\n]+$/g, ''); } catch (_e) {}
      const textMismatch = verifyText !== null && verifyText !== text;
      let clonedPr = null;
      if (typeof reuse.el.GetRange === 'function') { try { const rr = reuse.el.GetRange(); if (rr) clonedPr = rr.GetTextPr(); } catch (_e) {} }
      return textMismatch ? { error: 'rewrite-live-paragraph-text-mismatch', expected: text, actual: verifyText } : clonedPr;
    } catch (_e) { return undefined; }
  };

  const overlap = Math.min(oldParagraphs.length, newLines.length);
  let lastClonedPr;
  // v10 point 4: a mismatch from rewriteOne is NEVER fed into lastClonedPr (it is not a TextPr,
  // and GROW's own SetTextPr call below would otherwise be handed a bogus object) -- collected
  // separately, named, and returned at the end instead of the usual implicit success.
  const mismatches = [];
  for (let i = 0; i < overlap; i += 1) {
    const r = rewriteOne(oldParagraphs[i], i === 0, newLines[i]);
    if (r && typeof r === 'object' && r.error) { mismatches.push({ paragraphIndex: i, ...r }); continue; }
    lastClonedPr = r;
  }

  const delta = newLines.length - oldParagraphs.length;
  if (delta > 0) {
    hits[0].Select();
    const wrapper = doc.GetCurrentFootEndnote();
    if (!wrapper) { doc.MoveCursorToStart(); return; }
    for (let i = oldParagraphs.length; i < newLines.length; i += 1) {
      const np = Api.CreateParagraph();
      const nr = Api.CreateRun();
      if (lastClonedPr && typeof nr.SetTextPr === 'function') { try { nr.SetTextPr(lastClonedPr); } catch (_e) {} }
      nr.AddText(newLines[i]);
      np.AddElement(nr, 0);
      wrapper.Push(np);
    }
    doc.MoveCursorToStart();
  } else if (delta < 0) {
    hits[0].Select();
    const wrapper = doc.GetCurrentFootEndnote();
    if (!wrapper) { doc.MoveCursorToStart(); return; }
    for (let i = oldParagraphs.length - 1; i >= newLines.length; i -= 1) { try { wrapper.RemoveElement(i); } catch (_e) {} }
    doc.MoveCursorToStart();
  }
  if (mismatches.length > 0) return { ok: false, error: 'rewrite-live-paragraph-text-mismatch', mismatches };
} catch (_) {}
`;
}

/**
 * delete_footnote / delete_endnote: re-finds the note's index in the LIVE list, then walks the
 * document's own body paragraphs in order, collecting every run styled '<kind> reference' (the SAME
 * style name read_notes' own noteRefs counts) -- re-verifies the SAME map-consistency invariant live
 * (the collected count must equal the list length) before touching anything, then Delete()s the
 * index-th collected run directly. Never Select()/SelectNoteReference() (measured broken, module
 * doc above).
 */
function deleteNoteCommandBody(meta) {
  const styleName = meta.kind === 'footnote' ? 'footnote reference' : 'endnote reference';
  return `
try {
  const m = ${JSON.stringify(meta)};
  const textOpts = { Numbering: false };
  const doc = Api.GetDocument();
  if (!doc) return;
  const firsts = (m.kind === 'footnote' ? doc.GetFootnotesFirstParagraphs() : doc.GetEndNotesFirstParagraphs()) || [];
  const hits = [];
  const noteText = x => String(x.GetText(textOpts) || '').replace(/^\\s+|[\\r\\n]+$/g, ''); // the SAME normalisation as the read's noteText
  for (let i = 0; i < firsts.length; i += 1) if (noteText(firsts[i]) === m.text) hits.push(i);
  if (hits.length !== 1) return;
  const targetIndex = hits[0];
  const isStyledRef = el => { if (!el || typeof el.GetClassType !== 'function' || el.GetClassType() !== 'run' || typeof el.GetTextPr !== 'function') return false; const st = el.GetTextPr().GetStyle ? el.GetTextPr().GetStyle() : null; return !!(st && typeof st.GetName === 'function' && String(st.GetName()) === ${JSON.stringify(styleName)}); };
  const refs = [];
  for (let i = 0; i < doc.GetElementsCount(); i += 1) {
    const para = doc.GetElement(i);
    if (!para || typeof para.GetElementsCount !== 'function') continue;
    for (let j = 0; j < para.GetElementsCount(); j += 1) { const el = para.GetElement(j); if (isStyledRef(el)) refs.push(el); }
  }
  if (refs.length !== firsts.length) return; // the map precondition re-checked live -- never dispatch on a stale count
  const run = refs[targetIndex];
  if (!run || typeof run.Delete !== 'function') return;
  run.Delete();
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: the text once, one more reference of the kind on the target, the cursor back in the main body. */
function verifyAddPrimitive(op, before, after) {
  const b = noteState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = noteState(after.primary, { ...op, selector: { text: b.text } });
  if (!a.ok) return { ok: false, evidence: { text: b.text, reason: `after-${a.reason}` } };
  const ok = a.count === 1 && a.refs === b.refs + 1 && a.inMainBody === true;
  return { ok, evidence: { text: b.text, note: op.text, count: a.count, refsBefore: b.refs, refsAfter: a.refs, inMainBody: a.inMainBody } };
}

/**
 * GH #377 U2c LIVE r6: the anchor block that owns the targetIndex-th
 * styled reference of `kind`, in document order (the SAME order sumNoteRefs walks) -- the block
 * whose own cumulative range [running total, running total + its own count) contains targetIndex.
 * Returns { blockIndex, refsBefore } or null (only reachable if sumNoteRefs's own invariant,
 * refTotal === listLength, somehow does not hold for the index asked -- never expected once
 * noteEditDeleteState has already verified it; kept defensive rather than assumed).
 */
function anchorRefFor(primary, kind, targetIndex) {
  let cursor = 0;
  const blocks = (primary && primary.blocks) || [];
  for (let i = 0; i < blocks.length; i += 1) {
    const b = blocks[i];
    if (b.kind !== 'paragraph' && b.kind !== 'heading') continue;
    const r = b.noteRefs;
    if (!r || typeof r !== 'object' || !Number.isInteger(r[kind])) return null;
    if (targetIndex >= cursor && targetIndex < cursor + r[kind]) return { blockIndex: i, refsBefore: r[kind] };
    cursor += r[kind];
  }
  return null;
}

/** GH #377 (fix5): the SAME cumulative-range walk as anchorRefFor above, but over the raw,
 * positional per-paragraph list (document.rawNoteRefs) instead of inventory BLOCKS -- the anchor
 * counterpart of sumNoteRefsRaw, for the SAME reason (a block-based lookup is null for a document
 * with ambiguous-text top-level paragraphs). Returns { rawIndex, refsBefore } or null. */
function anchorRefForRaw(primary, kind, targetIndex) {
  const list = primary && primary.document && Array.isArray(primary.document.rawNoteRefs) ? primary.document.rawNoteRefs : null;
  if (!list) return null;
  let cursor = 0;
  for (let i = 0; i < list.length; i += 1) {
    const r = list[i];
    if (!r || typeof r !== 'object' || !Number.isInteger(r[kind])) return null;
    if (targetIndex >= cursor && targetIndex < cursor + r[kind]) return { rawIndex: i, refsBefore: r[kind] };
    cursor += r[kind];
  }
  return null;
}

/**
 * GH #377 U2c LIVE r6: a successful delete's in-session read can land in
 * either of TWO genuine shapes, both real, never guessed, both re-verified from the fresh read:
 *   A (stale)   the list is UNCHANGED (the measured staleness, module doc above: it does not shrink
 *               until a save+reopen); the body-wide reference count of this kind is one SHORT.
 *   B (updated) the list IS one shorter, the deleted text is no longer in it, and the reference
 *               count already equals the new, shorter list length -- the in-session read, for
 *               whatever reason (a save+reopen the product's own write already triggered, a
 *               different DS session state), already caught up.
 * Anything else -- a changed length with the target STILL listed (another note vanished instead),
 * an unchanged length with a reference count that moved by anything other than one -- is NEITHER,
 * and every caller below fails this as a FAIL, never guessing it into one of the two.
 */
function classifyDeleteOutcome(b, afterPrimary, op, kind) {
  const textsAfter = noteTexts(afterPrimary, kind);
  if (!Array.isArray(textsAfter)) return { outcome: null, reason: 'after-notes-unreadable', textsAfter: null, refsAfter: null };
  let refsAfter = sumNoteRefs(afterPrimary, kind);
  let refsAfterSource;
  if (refsAfter === null) {
    // GH #377 (fix3): the SAME raw, positional fallback noteEditDeleteState's own precondition (and
    // anchorRefForRaw below) already use -- the AFTER-side read can hit the SAME duplicate-text/
    // empty-paragraph shape (module doc, gap (c)) the BEFORE-side precondition's own fallback was
    // built for; refusing here on an unrelated block would undo fix5's own fix one layer later.
    refsAfter = sumNoteRefsRaw(afterPrimary, kind);
    if (refsAfter === null) return { outcome: null, reason: 'after-refs-unreadable', textsAfter, refsAfter: null };
    refsAfterSource = 'raw-fallback';
  }
  if (textsAfter.length === b.listLength && refsAfter === b.refTotal - 1) return { outcome: 'A', textsAfter, refsAfter, ...(refsAfterSource ? { refsAfterSource } : {}) };
  if (textsAfter.length === b.listLength - 1 && !textsAfter.includes(op.text) && refsAfter === textsAfter.length) return { outcome: 'B', textsAfter, refsAfter, ...(refsAfterSource ? { refsAfterSource } : {}) };
  return { outcome: null, reason: 'unrecognized-end-state', textsAfter, refsAfter, ...(refsAfterSource ? { refsAfterSource } : {}) };
}

/**
 * L1 edit: the note (by its, unchanged, position in the stale list -- see module doc) now reads
 * newText, the list length and every OTHER note are unchanged. L1 delete: EITHER of the two outcomes
 * classifyDeleteOutcome names above -- outcome A additionally re-checks the SPECIFIC anchor block
 * this note's own reference lived in (not just the body-wide total, which a coincidental, unrelated
 * ref change elsewhere could also satisfy): that block's own reference count must be one short of
 * what it was before. Outcome B needs no such extra check -- the list itself already shrank, which
 * is the stronger signal. Neither outcome -> FAIL, named.
 */
function verifyEditDeletePrimitive(op, before, after) {
  const kind = EDIT_DELETE_KIND[op.intent];
  const b = noteEditDeleteState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (!op.intent.startsWith('edit_')) {
    const outcome = classifyDeleteOutcome(b, after && after.primary, op, kind);
    if (outcome.outcome === 'A') {
      const anchor = anchorRefFor(before.primary, kind, b.index);
      if (anchor) {
        const anchorBlockAfter = after && after.primary && after.primary.blocks[anchor.blockIndex];
        const anchorRefsAfter = anchorBlockAfter && anchorBlockAfter.noteRefs;
        const anchorOk = !!anchorRefsAfter && Number.isInteger(anchorRefsAfter[kind]) && anchorRefsAfter[kind] === anchor.refsBefore - 1;
        return { ok: anchorOk, evidence: { outcome: 'A', refsBefore: b.refTotal, refsAfter: outcome.refsAfter, ...(outcome.refsAfterSource ? { refsAfterSource: outcome.refsAfterSource } : {}), anchorBlockIndex: anchor.blockIndex, anchorRefsBefore: anchor.refsBefore, anchorRefsAfter: anchorRefsAfter && anchorRefsAfter[kind], kind } };
      }
      // GH #377 (fix5): the block-based anchor is null for the SAME reason the precondition's own
      // raw fallback exists (an ambiguous-text top-level paragraph, module doc above) -- fall back
      // to the raw, positional anchor before failing the whole verification on an unrelated block.
      const rawAnchor = anchorRefForRaw(before.primary, kind, b.index);
      const rawListAfter = after && after.primary && after.primary.document && after.primary.document.rawNoteRefs;
      const rawRefsAfter = rawAnchor && Array.isArray(rawListAfter) ? rawListAfter[rawAnchor.rawIndex] : null;
      const rawAnchorOk = !!rawAnchor && !!rawRefsAfter && typeof rawRefsAfter === 'object' && Number.isInteger(rawRefsAfter[kind]) && rawRefsAfter[kind] === rawAnchor.refsBefore - 1;
      return { ok: rawAnchorOk, evidence: { outcome: 'A', refsBefore: b.refTotal, refsAfter: outcome.refsAfter, ...(outcome.refsAfterSource ? { refsAfterSource: outcome.refsAfterSource } : {}), anchorRawIndex: rawAnchor && rawAnchor.rawIndex, anchorRefsBefore: rawAnchor && rawAnchor.refsBefore, anchorRefsAfter: rawRefsAfter && typeof rawRefsAfter === 'object' ? rawRefsAfter[kind] : null, anchorSource: 'raw-fallback', kind } };
    }
    if (outcome.outcome === 'B') {
      return { ok: true, evidence: { outcome: 'B', refsBefore: b.refTotal, refsAfter: outcome.refsAfter, ...(outcome.refsAfterSource ? { refsAfterSource: outcome.refsAfterSource } : {}), listLengthBefore: b.listLength, listLengthAfter: outcome.textsAfter.length, kind } };
    }
    return { ok: false, evidence: { outcome: null, reason: outcome.reason, refsBefore: b.refTotal, refsAfter: outcome.refsAfter, ...(outcome.refsAfterSource ? { refsAfterSource: outcome.refsAfterSource } : {}), kind } };
  }
  const textsAfter = noteTexts(after && after.primary, kind);
  if (!textsAfter) return { ok: false, evidence: { reason: 'after-notes-unreadable' } };
  const lines = targetLines(op);
  // GH #482 U3: the first-paragraph check (unchanged, the SAME signal v1 already verified) PLUS,
  // when the after-read's chain is available, the WHOLE chain -- a first-paragraph-only match is
  // not enough once a note can have more than one paragraph (a grow/shrink could have left a
  // stray paragraph behind, or the push could have landed the wrong text, and the first paragraph
  // alone would not catch it). The chain check is best-effort: an unreadable/incomplete after-chain
  // does not by itself fail L1 (the in-session staleness this family already documents for other
  // signals), it is simply not added as extra evidence.
  const firstOk = textsAfter.length === b.listLength && textsAfter[b.index] === lines[0];
  const afterChains = after && after.primary && after.primary.document && after.primary.document[`${kind}Chains`];
  const afterChain = Array.isArray(afterChains) ? afterChains[b.index] : null;
  const chainChecked = !!afterChain && afterChain.complete === true;
  const chainOk = !chainChecked || (afterChain.paragraphs.length === lines.length && afterChain.paragraphs.every((t, i) => t === lines[i]));
  const ok = firstOk && chainOk;
  return { ok, evidence: { newText: lines[0], ...(lines.length > 1 ? { newLines: lines } : {}), atIndex: textsAfter[b.index], countBefore: b.listLength, countAfter: textsAfter.length, ...(chainChecked ? { chainChecked: true, chainParagraphsAfter: afterChain.paragraphs } : {}) } };
}

/** GH #479 U11.3f: the tracked add's revision proof -- the before-state's OWN track flag decides (re-read, never a dispatch-side flag); every new revision sits in the anchor's host block or inside the
 * NEW note itself, none of the before-state's is gone. */
function trackedAddProof(op, before, after) {
  if (!isTrackedNoteWrite(before && before.primary, op)) return null;
  const b = noteState(before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}`, level: 'NOTE_TRACKED' } };
  return newRevisionsBoundToTargets(before, after, [b.text], { allowNotes: [{ kind: b.kind, text: op.text }], level: 'NOTE_TRACKED' });
}
const verifyPrimitive = (op, before, after) => {
  if (EDIT_DELETE_KIND[op.intent]) return verifyEditDeletePrimitive(op, before, after);
  const r = verifyAddPrimitive(op, before, after);
  const t = trackedAddProof(op, before, after);
  return t ? { ok: r.ok && t.ok, evidence: { ...r.evidence, tracked: true, noteOk: r.ok, ...t.evidence } } : r;
};

/**
 * L3, PRIMITIVE_INTEGRAL. The executor only calls this when preservationMode is PRIMITIVE_INTEGRAL
 * (core/execution/executor.cjs), which only edit_footnote / edit_endnote / delete_footnote /
 * delete_endnote declare (plan() above) -- add_footnote / add_endnote declare NONE and this is
 * structurally never reached for them. Checks: every OTHER note of the SAME kind, by text (never
 * position: delete shifts every later index in the stale list's own numbering), is unchanged; the
 * body's own paragraph TEXT is unchanged (the reference run carries no text, so its removal does not
 * move this -- NOT page-setup.cjs's shared `bodyKey`, which bakes the footnotes/endnotes LIST into
 * its hash and would therefore always read "changed" after a successful edit). edit additionally:
 * the note count is the SAME (a text change, not a row change).
 */
function bodyTextKey(primary) {
  return JSON.stringify(((primary && primary.blocks) || []).map(x => x.text));
}

/**
 * GH #479 U10.10: the family's own preservation check plus the pending-revision re-proof for the six note intents (the set of pending changes must be exactly the same before and
 * after the write). add_footnote / add_endnote carry no per-operation preservation check of their own (the integral placement was `NONE`): their core is a pass, so on a document
 * without pending revisions the re-proof is a no-op and the verdict is unchanged.
 */
function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  // GH #479 U11.3f: a tracked add ADDS revisions, so the untracked "pending set exactly unchanged" proof cannot hold; its tracked counterpart is "every before-state revision is still there".
  const t = trackedAddProof(op, before, after);
  if (t) return { ok: core.ok && t.ok, evidence: { ...core.evidence, tracked: true, priorRevisionsKept: t.evidence.lostRevisions === 0, ...t.evidence } };
  return isExemptNote(op) ? withPendingRevisionPreservation(core, before, after) : core;
}
function verifyPreservationCore(op, before, after) {
  if (!EDIT_DELETE_KIND[op.intent]) return { ok: true, evidence: { family: 'notes', addPreservation: 'no-family-check' } };
  const kind = EDIT_DELETE_KIND[op.intent];
  const b = noteEditDeleteState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const textsBefore = noteTexts(before.primary, kind);
  const textsAfter = noteTexts(after && after.primary, kind);
  if (!Array.isArray(textsAfter)) return { ok: false, evidence: { reason: 'after-notes-unreadable' } };
  const sameBody = bodyTextKey(before.primary) === bodyTextKey(after && after.primary);
  if (op.intent.startsWith('edit_')) {
    // the list's own ordering/length is stable across edit (the entry's text changes in place) --
    // the SAME index still names "every OTHER note" on both sides. A value-based re-find (by
    // op.text) breaks here: after a real edit op.text no longer names anything in the list at all.
    const othersBefore = textsBefore.filter((_, i) => i !== b.index);
    const othersAfter = textsAfter.filter((_, i) => i !== b.index);
    const sameOthers = JSON.stringify(othersBefore) === JSON.stringify(othersAfter);
    const sameCount = textsAfter.length === b.listLength;
    return { ok: sameOthers && sameBody && sameCount, evidence: { othersUnchanged: sameOthers, bodyUnchanged: sameBody, sameCount } };
  }
  // delete: BY TEXT (a multiset), never by index (GH #377 U2c LIVE r6) -- outcome B
  // (classifyDeleteOutcome above) shifts every later index when the list actually shrinks, so an
  // index-based "others" would compare the wrong rows. Removing exactly ONE instance of the target
  // text from EACH side (by precondition it occurs exactly once before dispatch) makes the SAME
  // comparison correct for both outcomes: outcome A still has it (removing it here undoes the
  // staleness for this comparison only); outcome B already lacks it (removal is then a no-op) --
  // one formula, not an A/B branch, and it also REJECTS the malformed shape neither outcome is (the
  // target still listed while the list shrank by one some OTHER way): there the two sides would
  // then be removing DIFFERENT notes, and the multisets would disagree.
  const removeOneText = (arr, text) => { const i = arr.indexOf(text); if (i === -1) return arr.slice(); const c = arr.slice(); c.splice(i, 1); return c; };
  const sorted = arr => arr.slice().sort();
  const othersBefore = removeOneText(textsBefore, op.text);
  const othersAfter = removeOneText(textsAfter, op.text);
  const sameOthers = JSON.stringify(sorted(othersBefore)) === JSON.stringify(sorted(othersAfter));
  return { ok: sameOthers && sameBody, evidence: { othersUnchanged: sameOthers, bodyUnchanged: sameBody } };
}

/**
 * L2: add_footnote / add_endnote -- unchanged (the note text exactly once, referenced, in the main
 * body). edit_footnote / edit_endnote / delete_footnote / delete_endnote: the SAME in-session
 * staleness verifyPrimitive names above applies here too (finalObservation is one more in-session
 * read, never a save+reopen -- core/execution/executor.cjs never saves). edit re-checks the new text
 * is in place. delete has NO "before" value at this layer (only `op` + the one final read) -- it
 * checks the SAME map-consistency invariant precondition (noteEditDeleteState) is now VIOLATED in
 * the one direction a successful delete causes (the body's styled-reference count one SHORT of the
 * stale list's length), which is only possible to observe this way, in-session, after a real removal.
 * Both end states are accepted (classifyDeleteOutcome): A = the stale list with the body reference
 * count one short, B = the list already one shorter (what the product's own read showed LIVE, r8).
 *
 * GH #377 U2c LIVE r6: delete accepts the SAME two outcomes
 * classifyDeleteOutcome (above) names for L1 -- stale (still listed, reference count one short) OR
 * updated (no longer listed, reference count already equal to the new, shorter length). This layer
 * has no `before` (module doc above), so it re-derives both conditions from `finalObservation`
 * alone; neither -> FAIL, the SAME malformed shape (list shorter, target STILL listed) that is
 * neither stale nor updated.
 */
function wholeTaskChecks(op, finalObservation) {
  if (!EDIT_DELETE_KIND[op.intent]) {
    const s = noteState(finalObservation.primary, op);
    return [{ name: `${op.id}: ${KIND[op.intent]} "${op.text}" exactly once, referenced from "${keyText(op)}"`, ok: s.ok && s.count === 1 && s.refs >= 1 && s.inMainBody === true }];
  }
  const kind = EDIT_DELETE_KIND[op.intent];
  const texts = noteTexts(finalObservation.primary, kind);
  if (op.intent.startsWith('edit_')) {
    // GH #482 U3: `texts` is read_notes' own identity space (FIRST paragraph only), so this check
    // -- unchanged in shape from v1 -- still only names the first line; a multi-paragraph note's
    // remaining lines are covered by verifyPrimitive's own after-chain check above, not repeated here.
    const lines = targetLines(op);
    return [{ name: `${op.id}: ${kind} now reads "${lines[0]}"${lines.length > 1 ? ` (+${lines.length - 1} more paragraph(s))` : ''}`, ok: Array.isArray(texts) && texts.includes(lines[0]) }];
  }
  // GH #377 (fix3): the SAME raw, positional fallback noteEditDeleteState/classifyDeleteOutcome use --
  // this L2 check re-derives the SAME body-wide count from the SAME finalObservation, on the SAME
  // possibly-ambiguous-text document, and was otherwise exposed to the identical null (module doc, gap (c)).
  let refTotal = sumNoteRefs(finalObservation.primary, kind);
  if (refTotal === null) refTotal = sumNoteRefsRaw(finalObservation.primary, kind);
  const stillListedStale = Array.isArray(texts) && texts.includes(op.text);
  const okStale = stillListedStale && typeof refTotal === 'number' && refTotal === texts.length - 1;
  const okUpdated = Array.isArray(texts) && !stillListedStale && typeof refTotal === 'number' && refTotal === texts.length;
  const ok = Array.isArray(texts) && (okStale || okUpdated);
  return [{ name: `${op.id}: the ${kind} "${op.text}" is gone (the stale list still shows it with the body reference count one short -- OR the list has already shrunk and the reference count matches it)`, ok }];
}

// the target text is unchanged (the reference marker is not text), so a later step may name it.
// edit_footnote/edit_endnote produce the NEW text; delete produces nothing (no later step can name a
// deleted note by its old text). GH #482 U3: read_notes' own identity space is FIRST-paragraph-only,
// so a later step naming this note can only ever name its FIRST line -- `targetLines(op)[0]`.
function producedText(op) {
  if (EDIT_DELETE_KIND[op.intent]) return op.intent.startsWith('edit_') ? targetLines(op)[0] : null;
  return keyText(op);
}

module.exports = { plan, classify, resolve, preDispatchCheck, lower, commandBody, editNoteCommandBody, deleteNoteCommandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, noteState, noteEditDeleteState, sumNoteRefs, sumNoteRefsRaw, firstUnreadableNoteRefsBlock, targetLines, KIND, EDIT_DELETE_KIND };
