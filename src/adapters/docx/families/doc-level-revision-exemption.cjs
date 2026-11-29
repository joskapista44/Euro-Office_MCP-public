'use strict';
// GH #479 U10.2 (parent #467, track mode OFF only): the document/section-global write intents (modify_style joined in U10.2b)
// below do not address body text, so a pending tracked change in the document is not a reason to
// refuse them -- ONLY `document-has-pending-revisions`; `document-track-changes-on-unsupported` and
// `revision-state-unobservable` keep refusing every intent. Defined in ONE place: adapter.cjs's
// adapterTrackChangesGate reads this list. None of the three families calls trackChangesRefusal from
// its own classify(), so the adapter-level exemption is the only gate to open.
const PENDING_REVISIONS_EXEMPT_DOC_INTENTS = Object.freeze(['set_core_properties', 'set_page_setup', 'define_style', 'modify_style']);

// GH #479 U10.3 (track mode OFF only): attribute-only writes on an EXISTING drawing object or table
// (size / wrap / fill / line / table format). They change no text, so a pending tracked change in
// the document is not a reason to refuse them -- ONLY `document-has-pending-revisions`, exactly
// like the list above, and the same L3 re-proof applies. Kept in this one module so two patches
// never edit the adapter's gate separately.
const PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS = Object.freeze(['set_image_size', 'set_image_wrap', 'resize_shape', 'set_shape_fill', 'set_shape_line', 'resize_chart', 'format_table']);

// GH #479 U10.4 (track mode OFF only): insertion of a NEW object or paragraph block next to a named
// anchor paragraph. Listed here, with the same `document-has-pending-revisions`-only scope and the
// same L3 re-proof. insert_image is exempt for its BODY anchor form only ({ afterParagraph }); its
// table-cell and header/footer targets keep the blanket refusal, because the revision count the
// gate reads has not been shown to cover those parts.
const PENDING_REVISIONS_EXEMPT_INSERT_INTENTS = Object.freeze(['insert_paragraphs', 'insert_table', 'insert_image', 'insert_shape', 'insert_chart', 'insert_section_break']);
const isExemptInsert = op => !!op && PENDING_REVISIONS_EXEMPT_INSERT_INTENTS.includes(op.intent)
  && (op.intent !== 'insert_image' || (!!op.selector && typeof op.selector.afterParagraph === 'string'));

// GH #479 U10.5 (track mode OFF only): removing or replacing an EXISTING object / link / bookmark /
// section break. Same `document-has-pending-revisions`-only scope and the same L3 re-proof. These
// writes DESTROY content, so (unlike the attribute-only and insert lists above) the question of a
// target that is itself inside a pending change is not only a preservation question: an untracked
// removal of tracked content would already have altered the revision set when L3 looks. The LIVE
// probe's 'tracked' rounds decide whether a pre-dispatch target gate is also required.
const PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS = Object.freeze(['delete_image', 'replace_image', 'delete_shape', 'delete_chart', 'remove_section_break', 'remove_link', 'remove_bookmark']);
const isExemptObjectEdit = op => !!op && (PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS.includes(op.intent) || PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS.includes(op.intent));
const isExemptRemoval = op => !!op && PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS.includes(op.intent);

// GH #479 U10.v3 (+ remove_section_break in v5): the six intents whose TARGET can itself be a pending change or sit inside one.
// For them the post-write L3 re-proof is not enough (a live run showed a removal of a tracked
// shape / chart passing L3 while the revision set shrank, and format_table dispatching before the
// check caught it): a write that already happened is not undone by a failing check. So the opening
// above is paired with a dispatch-BEFORE gate, built on the same fact the text-level gates use
// (which block a pending change is located in, inventory.cjs trackedChangesListOf).
// GH #479 U10.6 (track mode OFF only): the nine table-structure / cell-content intents. Same `document-has-pending-revisions`-only scope, the same
// L3 re-proof, and the same dispatch-BEFORE gate (the host is the target table's own block).
const PENDING_REVISIONS_EXEMPT_TABLE_INTENTS = Object.freeze(['replace_table_cell', 'insert_table_row_before', 'insert_table_row_after', 'delete_table_row', 'insert_table_column_before', 'insert_table_column_after', 'delete_table_column', 'merge_table_cells', 'split_table_cell']);
const isExemptTable = op => !!op && PENDING_REVISIONS_EXEMPT_TABLE_INTENTS.includes(op.intent);

// GH #479 U10.9 (track mode OFF only): the four text-anchored intents -- add_bookmark / add_link (a range inside one text unit), set_numbering (the numbering
// definition a list item sits on) and set_content_control_value (a content control's typed value). Same `document-has-pending-revisions`-only scope, the same
// L3 re-proof, and the same dispatch-BEFORE gate; the host is the block(s) the target lives in (textHostBlocks / numberingHostBlocks / controlHostBlocks below).
// Both gates open: the adapter-level one (adapter.cjs) AND the family's own copy of the document-wide check (rich.cjs / numbering.cjs).
const PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS = Object.freeze(['add_bookmark', 'add_link', 'set_numbering', 'set_content_control_value']);
const isExemptAnchored = op => !!op && PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS.includes(op.intent);

// GH #479 U10.11 (track mode OFF only): the three PART intents -- edit_header / edit_footer (a header / footer part) and update_table_of_contents (the TOC control). Same
// `document-has-pending-revisions`-only scope, the same L3 re-proof and the same dispatch-BEFORE gate; the host is the target's OWN part: the header / footer part itself
// (a change located in ANOTHER part, or in the body, does not block) or, for the TOC, the TOC control's block. The revisions of those parts are visible to the product
// (the U10.11 coverage measurement: header, footer and TOC all COVERED), and the locator now places them by id (partLocation / the control's block).
const PENDING_REVISIONS_EXEMPT_PART_INTENTS = Object.freeze(['edit_header', 'edit_footer', 'update_table_of_contents']);
const isExemptPart = op => !!op && PENDING_REVISIONS_EXEMPT_PART_INTENTS.includes(op.intent);

// GH #479 U10.10 (track mode OFF only): the six NOTE intents -- add_footnote / add_endnote (a reference mark added at a text anchor in the body; the host is the anchor's block) and
// edit_footnote / edit_endnote / delete_footnote / delete_endnote (the note's own content; the host is that NOTE and, for a delete, also the body block holding its reference mark).
// Same `document-has-pending-revisions`-only scope, the same L3 re-proof and the same dispatch-BEFORE gate. The product sees a tracked change inside a footnote / endnote
// (the U10.10 coverage measurement: COVERED, ids in the note container), and the locator places it by id (`noteLocation`, from the driver's noteContentIds).
const PENDING_REVISIONS_EXEMPT_NOTE_INTENTS = Object.freeze(['add_footnote', 'add_endnote', 'edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote']);
const isExemptNote = op => !!op && PENDING_REVISIONS_EXEMPT_NOTE_INTENTS.includes(op.intent);
/** The note key a located change / a target names: `<footnote|endnote>|<index in the note list>`. */
const noteKeyOf = l => (l && typeof l === 'object' ? `${l.kind}|${l.index}` : null);

const PENDING_REVISIONS_TARGET_GATED_INTENTS = Object.freeze(['delete_shape', 'delete_chart', 'delete_image', 'replace_image', 'format_table', 'remove_section_break', ...PENDING_REVISIONS_EXEMPT_TABLE_INTENTS, ...PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS, ...PENDING_REVISIONS_EXEMPT_PART_INTENTS, ...PENDING_REVISIONS_EXEMPT_NOTE_INTENTS]);

/** The part key a located change / a target names: `<header|footer>|<section>|<variant>`. */
const partKeyOf = l => (l && typeof l === 'object' ? `${l.part}|${l.section}|${l.variant}` : null);
/** The host PART(s) of an edit_header / edit_footer target: exactly its own section / kind / variant. */
function partHostsOf(op) {
  if (!op || !['edit_header', 'edit_footer'].includes(op.intent) || !Number.isInteger(op.sectionIndex)) return [];
  return [partKeyOf({ part: op.part, section: op.sectionIndex, variant: op.variant })];
}
/** The TOC control's block as a one-element host list, or [] when the document carries no identifiable TOC. */
function tocHostBlocks(primary) {
  const t = primary && primary.document && primary.document.toc;
  return t && Number.isInteger(t.index) && ((primary.blocks || [])[t.index] !== undefined) ? [t.index] : [];
}

/** The text-anchored intents whose dispatch-before gate is scoped to the target's own host block (GH #479 U10.13). */
const ANCHORED_SCOPED_INTENTS = Object.freeze(['add_bookmark', 'add_link', 'set_content_control_value']);
/** One top-level block's own text: a paragraph / heading, every list item, every table cell (normalized). */
function blockTextOf(b) {
  if (!b) return '';
  if (b.kind === 'list') return (b.items || []).map(it => normText(it && it.text)).join('\n');
  if (b.kind === 'table') return (b.rows || []).map(r => (r || []).map(c => normText(c && c.text)).join('\n')).join('\n');
  return normText(b.text);
}
const normText = t => String(t === null || t === undefined ? '' : t).replace(/\s+/g, ' ').trim();
/**
 * The top-level block(s) a unit of text lives in: a paragraph / heading block whose text equals it, a list block with an item that equals it, and (a content
 * control or a bookmark may sit in a table cell) a table block with a cell that equals it. Every match is a host -- the wider set is the fail-closed one.
 */
function textHostBlocks(primary, text) {
  const want = normText(text);
  if (!want) return [];
  const hosts = [];
  ((primary && primary.blocks) || []).forEach((b, i) => {
    if ((b.kind === 'paragraph' || b.kind === 'heading') && normText(b.text) === want) hosts.push(i);
    else if (b.kind === 'list' && (b.items || []).some(it => normText(it.text) === want)) hosts.push(i);
    else if (b.kind === 'table' && (b.rows || []).some(row => (row || []).some(c => normText(c && c.text) === want))) hosts.push(i);
  });
  return hosts;
}
/** Every list block that carries an item on the numbering `numId` (any level): a set_numbering write changes the level format of every item on that numbering. */
function numberingHostBlocks(primary, numId) {
  if (numId === null || numId === undefined) return [];
  return ((primary && primary.blocks) || []).map((b, i) => (b.kind === 'list' && (b.items || []).some(it => it && it.numbering && it.numbering.present && it.numbering.numId === numId) ? i : -1)).filter(i => i >= 0);
}

/** The top-level block index of the `ti`-th table (the tables the families read are indexed in body order), as a one-element host list, or [] when it cannot be tied to a block. */
function tableHostsOf(primary, ti) {
  const tableBlocks = ((primary && primary.blocks) || []).map((b, i) => (b.kind === 'table' ? i : -1)).filter(i => i >= 0);
  return Number.isInteger(ti) && tableBlocks[ti] !== undefined ? [tableBlocks[ti]] : [];
}

/**
 * Dispatch-before target gate. `hostBlockIndexes` = the block(s) the target object lives in (an empty
 * list when the target cannot be tied to a paragraph block, e.g. a table). Refuses, named, when:
 *   - a pending change is positively located in one of those blocks            -> target-in-pending-change
 *   - any pending change cannot be located at all (so the target cannot be
 *     shown NOT to be one of them), or the list is unreadable                   -> pending-revision-location-unproven
 * Returns null (no objection) when the document never asked for its revision state, has a readable count of 0, the intent is
 * not gated, or every pending change is located in a block that is not a host of the target.
 */
function pendingRevisionTargetGate(primary, op, hostBlockIndexes, hostParts, hostNotes) {
  if (!op || !PENDING_REVISIONS_TARGET_GATED_INTENTS.includes(op.intent)) return null;
  const doc = primary && primary.document;
  // A document that never asked for its revision state (`trackChanges` absent) has nothing to gate on -- the SAME convention
  // paragraph-lookup.cjs trackChangesRefusal follows. Anything PRESENT but unreadable (a named UNOBSERVABLE string, null, a malformed
  // object, a count that is not an integer) is NOT "no pending revisions": it cannot be shown that the target is not a pending change,
  // so it refuses. Only a readable count of exactly 0 lets the target through.
  if (!doc || typeof doc !== 'object' || doc.trackChanges === undefined) return null;
  const tc = doc.trackChanges;
  if (!tc || typeof tc !== 'object' || !Number.isInteger(tc.pendingRevisionCount) || tc.pendingRevisionCount < 0) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'pending-revision-location-unproven', detail: 'the revision state is present but unreadable' } };
  }
  if (tc.pendingRevisionCount === 0) return null;
  // GH #479 U10.10: `null` host blocks = the caller could not determine WHERE the target lives (a note's reference block): with pending changes in the document that cannot be shown safe.
  if (hostBlockIndexes === null) return { state: 'FAIL_CLOSED', evidence: { reason: 'pending-revision-location-unproven', detail: 'the host block of the target could not be determined', pendingRevisionCount: tc.pendingRevisionCount } };
  const { trackedChangesListOf } = require('../inventory.cjs');
  const list = trackedChangesListOf(doc, (primary && primary.blocks) || []);
  if (!list || !Array.isArray(list.changes) || list.changes.length === 0) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'pending-revision-location-unproven', detail: 'the pending-revision list could not be read', pendingRevisionCount: tc.pendingRevisionCount } };
  }
  const hosts = new Set((hostBlockIndexes || []).filter(Number.isInteger));
  const parts = new Set((hostParts || []).filter(k => typeof k === 'string'));
  const noteKeys = new Set((hostNotes || []).filter(k => typeof k === 'string'));
  // a change is LOCATED when it sits in a body block, in a header / footer part (`partLocation`) or in a footnote / endnote (`noteLocation`) -- the part's / note's own id match
  const located = c => (!!c.object && Number.isInteger(c.object.blockIndex)) || !!c.partLocation || !!c.noteLocation;
  const partHit = c => !!c.partLocation && parts.has(partKeyOf(c.partLocation));
  const partOnly = list.changes.find(partHit);
  if (partOnly && !list.changes.some(c => !!c.object && Number.isInteger(c.object.blockIndex) && hosts.has(c.object.blockIndex))) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'target-in-pending-change', partLocation: partOnly.partLocation, changeType: partOnly.type, author: partOnly.author, hostParts: [...parts], hostBlockIndexes: [...hosts], pendingRevisionCount: tc.pendingRevisionCount } };
  }
  const hit = list.changes.find(c => !!c.object && Number.isInteger(c.object.blockIndex) && hosts.has(c.object.blockIndex));
  if (hit) return { state: 'FAIL_CLOSED', evidence: { reason: 'target-in-pending-change', blockIndex: hit.object.blockIndex, changeType: hit.type, author: hit.author, hostBlockIndexes: [...hosts], pendingRevisionCount: tc.pendingRevisionCount } };
  const noteHit = list.changes.find(c => !!c.noteLocation && noteKeys.has(noteKeyOf(c.noteLocation)));
  if (noteHit) return { state: 'FAIL_CLOSED', evidence: { reason: 'target-in-pending-change', noteLocation: noteHit.noteLocation, changeType: noteHit.type, author: noteHit.author, hostNotes: [...noteKeys], hostBlockIndexes: [...hosts], pendingRevisionCount: tc.pendingRevisionCount } };
  let unresolved = list.changes.filter(c => !located(c));
  // GH #479 U10.11 v14 (LIVE finding 1): an edit_header / edit_footer target is ONE part. A change the locator could not place anywhere is only
  // a threat to the target when it could sit INSIDE that part; it is shown NOT to when the part's own top-level content was read in full, is paragraphs
  // only (a table would hide cell paragraphs the id list does not carry), and the change names an element id that is not one of the part's own. The
  // other parts' revisions are still guarded by the exact before/after set identity (L3) and the post-save fresh-session check.
  if (parts.size > 0 && unresolved.length > 0) {
    const partIdsAll = doc.partContentIds;
    const own = Array.isArray(partIdsAll) ? partIdsAll.filter(t => parts.has(partKeyOf(t))) : null;
    const proven = !!own && own.every(t => t.cls === 'paragraph');
    if (proven) {
      const ownIds = new Set(own.map(t => t.id));
      unresolved = unresolved.filter(c => c.reviewedElement === null || c.reviewedElement === undefined || ownIds.has(String(c.reviewedElement)));
    }
  }
  // GH #479 U10.13: the SAME scoping for the text-anchored intents (add_bookmark / add_link / set_content_control_value). Their target is one paragraph (or the
  // table / list that hosts it). An unplaced change only threatens it when it could sit INSIDE that host. It is shown NOT to when (a) every top-level id and every
  // table-cell id was read and lines up with the blocks (so the target's own paragraph ids are all in the lists the locator searched and this change's id is none
  // of them), (b) the change names an element id, and (c) it carries no inserted / removed text that appears in a host block's own text. Fail-closed otherwise:
  // null id, an unread / misaligned id list, no host, or a value found in a host. The other blocks' revisions are guarded by the exact before/after set identity.
  // GH #479 U10.15: (1) set_numbering joins the scoped intents (its hosts are every list block on the target's numbering); (2) the element id is now ALSO compared with the
  // host blocks' OWN ids -- a list item is a top-level paragraph the locator cannot place on a `list` block, so an unplaced change whose id IS a host's top-level id (or a host
  // table's cell id) sits INSIDE the host and stays unresolved. U10.13 only tested the inserted text, so an empty-valued ParaAdd in a host list item was let through.
  const bodyScoped = ANCHORED_SCOPED_INTENTS.includes(op.intent) || op.intent === 'set_numbering' || isExemptNote(op);
  /** The unplaced changes that may still sit in a HOST block (the rest are shown not to). Unchanged list when the proof does not apply. */
  const keepNearBody = list => {
    if (!(bodyScoped && hosts.size > 0 && list.length > 0)) return list;
    const blocks = (primary && primary.blocks) || [];
    const idsOk = Array.isArray(doc.topLevelIds) && doc.topLevelIds.length === blocks.length && Array.isArray(doc.tableCellIds);
    // GH #479 U10.16: the cell-id list does not walk a nested table, so a change inside one cannot be shown to be outside a host table that holds it. A host table with a
    // nested table (or one whose nested-table read is a named string) keeps the full fail-closed rule.
    const hasNested = i => { const b = blocks[i]; return !!b && b.kind === 'table' && (b.rows || []).some(r => (r || []).some(c => c && (typeof c.nestedTables === 'string' || (Array.isArray(c.nestedTables) && c.nestedTables.length > 0)))); };
    if (!idsOk || [...hosts].some(hasNested)) return list;
    const hostText = [...hosts].map(i => blockTextOf(blocks[i])).join('\n');
    const hostIds = new Set();
    [...hosts].forEach(i => { const t = doc.topLevelIds[i]; if (t && typeof t.id === 'string') hostIds.add(t.id); });
    const tableBlocks = blocks.map((b, i) => (b.kind === 'table' ? i : -1)).filter(i => i >= 0);
    doc.tableCellIds.forEach(cell => { if (cell && hosts.has(tableBlocks[cell.tableIndex])) hostIds.add(cell.id); });
    return list.filter(c => {
      if (c.reviewedElement === null || c.reviewedElement === undefined) return true;
      if (hostIds.has(String(c.reviewedElement))) return true;
      const v = normText(c.value);
      return v !== '' && hostText.indexOf(v) >= 0;
    });
  };
  /**
   * GH #479 U10.10: the unplaced changes that may still sit INSIDE a host note. The driver captured the ids of every paragraph of every note (complete or absent); an unplaced
   * change that names an id which is not one of the host note's own is shown not to be inside it. Unchanged list when the ids were not read or the host note has none captured.
   */
  const keepNearNote = list => {
    if (noteKeys.size === 0) return list;
    const noteIds = doc.noteContentIds;
    if (!Array.isArray(noteIds)) return list;
    const own = new Set(noteIds.filter(t => noteKeys.has(noteKeyOf(t))).map(t => t.id));
    if (own.size === 0) return list;
    return list.filter(c => c.reviewedElement === null || c.reviewedElement === undefined || own.has(String(c.reviewedElement)));
  };
  if (isExemptNote(op) && noteKeys.size > 0) {
    // edit / delete: a change survives when it may sit in the host NOTE or in the host BLOCK (an edit names no block: nothing can sit there)
    const nearBody = hosts.size > 0 ? keepNearBody(unresolved) : [];
    const nearNote = keepNearNote(unresolved);
    unresolved = unresolved.filter(c => nearBody.includes(c) || nearNote.includes(c));
  } else {
    unresolved = keepNearBody(unresolved);
  }
  if (unresolved.length > 0) {
    // the first few unlocated changes, scalars only, so a refusal on a clean target shows WHICH change types the locator could not place
    const sample = unresolved.slice(0, 5).map(c => ({ type: c.type, ...(c.rawType ? { rawType: c.rawType } : {}), author: c.author, reason: c.unresolvedReason || null, ...(c.reviewedElement !== undefined && c.reviewedElement !== null ? { reviewedElement: String(c.reviewedElement).slice(0, 40) } : {}) }));
    return { state: 'FAIL_CLOSED', evidence: { reason: 'pending-revision-location-unproven', unresolvedCount: unresolved.length, firstUnresolvedReason: unresolved[0].unresolvedReason || null, unresolved: sample, hostBlockIndexes: [...hosts], pendingRevisionCount: tc.pendingRevisionCount } };
  }
  return null;
}

/**
 * The same re-proof the comment and list families carry: the document's pending-revision set must
 * be exactly the same before and after the write. A difference fails L3, named; an unreadable
 * count keeps `ok` on the core result and attaches the evidence (it surfaces as
 * `pending-revision-preservation-not-measured:<reason>` on the operation), never a silent pass.
 */
function withPendingRevisionPreservation(core, before, after) {
  // Required lazily: comments.cjs reaches the page-setup / style families through the text family, which would close a require cycle at load time.
  const { pendingRevisionsExactlyUnchanged } = require('./comments.cjs');
  const revision = pendingRevisionsExactlyUnchanged(before, after);
  if (!revision.ok) return { ok: false, evidence: { ...core.evidence, pendingRevisionPreservation: revision.evidence } };
  if (revision.evidence.unmeasured) return { ok: core.ok, evidence: { ...core.evidence, pendingRevisionPreservation: revision.evidence } };
  // measured and unchanged: the counts ride along on the evidence so a receipt can show WHAT the in-session check compared (additive; `ok` is the core's own).
  // `beforeSignatures` (second-precision, sorted) is the INTERNAL expectation the post-save fresh-session check compares against; the receipt never copies it.
  const sigs = revision.evidence.beforeCount > 0 ? pendingRevisionSignatures(before && before.primary) : null;
  const extra = sigs ? { beforeSignatures: sigs } : {};
  return { ok: core.ok, evidence: { ...core.evidence, pendingRevisionPreservation: { ...revision.evidence, ...extra } } };
}

/** A date at SECOND precision: a save/reload can narrow a millisecond date to whole seconds (measured live), which is a read artefact, not a change. */
const dateSecond = d => (typeof d === 'number' && Number.isFinite(d) ? Math.floor(d / 1000) : (typeof d === 'string' && /^\d{10,}$/.test(d) ? Math.floor(Number(d) / 1000) : d));
/** One pending change's identity for a cross-session comparison: type + author + second-precision date + value (reviewedElement is per-session, never part of it). */
const revisionSignatureOf = c => JSON.stringify([c.type, c.author, dateSecond(c.date), c.value]);
/** The sorted signature list of a normalized primary's pending changes, or null when the list cannot be read. */
function pendingRevisionSignatures(primary) {
  const doc = primary && primary.document;
  if (!doc) return null;
  const { trackedChangesListOf } = require('../inventory.cjs');
  const list = trackedChangesListOf(doc, (primary && primary.blocks) || []);
  if (!list || !Array.isArray(list.changes)) return null;
  return list.changes.map(revisionSignatureOf).sort();
}

const PENDING_REVISIONS_EXEMPT_ALL_INTENTS = Object.freeze([...new Set([
  ...PENDING_REVISIONS_EXEMPT_DOC_INTENTS, ...PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, ...PENDING_REVISIONS_EXEMPT_INSERT_INTENTS,
  ...PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS, ...PENDING_REVISIONS_EXEMPT_TABLE_INTENTS, ...PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS, ...PENDING_REVISIONS_EXEMPT_PART_INTENTS, ...PENDING_REVISIONS_EXEMPT_NOTE_INTENTS,
])]);

module.exports = { PENDING_REVISIONS_EXEMPT_NOTE_INTENTS, isExemptNote, noteKeyOf, PENDING_REVISIONS_EXEMPT_PART_INTENTS, isExemptPart, partKeyOf, partHostsOf, tocHostBlocks, PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS, isExemptAnchored, textHostBlocks, numberingHostBlocks, PENDING_REVISIONS_EXEMPT_ALL_INTENTS, dateSecond, revisionSignatureOf, pendingRevisionSignatures, PENDING_REVISIONS_EXEMPT_DOC_INTENTS, PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, PENDING_REVISIONS_EXEMPT_INSERT_INTENTS, PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS, PENDING_REVISIONS_EXEMPT_TABLE_INTENTS, PENDING_REVISIONS_TARGET_GATED_INTENTS, isExemptTable, tableHostsOf, pendingRevisionTargetGate, isExemptInsert, isExemptObjectEdit, isExemptRemoval, withPendingRevisionPreservation };
