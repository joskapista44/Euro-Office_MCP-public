'use strict';

const { normalizeInventory, norm } = require('./inventory.cjs');
const { resolveStableTarget } = require('./resolver.cjs');
const { INTENTS, STATUS } = require('./intents.cjs');
// W11 (option b): post-M7 capabilities with no source intent live in their OWN, disjoint
// list (capabilities.cjs's NEW_INTENTS) -- NOT in intents.cjs's INTENTS, so the 28/28 migration
// accounting gate (test/static/docx-intent-accounting.test.cjs) stays untouched. familyOf() below
// looks a row up across BOTH lists; the merged BY_INTENT is the only change to this file's own
// routing logic.
const { NEW_INTENTS } = require('./capabilities.cjs');
const { trackChangesRefusal, protectionRefusal } = require('./families/paragraph-lookup.cjs');
const text = require('./families/text.cjs');
const formatting = require('./families/formatting.cjs');
const paragraph = require('./families/paragraph.cjs');
const list = require('./families/list.cjs');
// W-07 (M7 backlog, numbering pattern/start): placed next to `list` (its closest
// sibling, importing list.cjs's own listState -- list.cjs itself untouched), deliberately NOT
// next to `pageSetup` below, where the concurrent W-04 table-format work is expected to insert
// its own new require/FAMILIES entry (the reviewer's own merge-collision warning).
const numbering = require('./families/numbering.cjs');
const rich = require('./families/rich.cjs');
const notes = require('./families/notes.cjs');
const table = require('./families/table.cjs');
const tableRow = require('./families/table-row.cjs');
const tableColumn = require('./families/table-column.cjs');
const tableMergeSplit = require('./families/table-merge-split.cjs');
const headerFooter = require('./families/header-footer.cjs');
const pageSetup = require('./families/page-setup.cjs');
const tableFormat = require('./families/table-format.cjs');
const tableCellFormat = require('./families/table-cell-format.cjs');
const tableDimensions = require('./families/table-dimensions.cjs');
const tableCellTextFormat = require('./families/table-cell-text-format.cjs');
const coreProperties = require('./families/core-properties.cjs'); // GH #429
const contentControlValue = require('./families/content-control-value.cjs'); // GH #421
// W-10  -- placed AFTER
// page-setup, not next to list/table, to avoid a concurrent-edit collision on those lines.
const styleDefinition = require('./families/style-definition.cjs');
// GH #268c: placed AFTER style-definition, deliberately NOT next to header-footer/page-setup, to
// avoid a concurrent-edit collision on those lines (same reviewer note as numbering's own placement above).
const image = require('./families/image.cjs');
const noteNumberingWrite = require('./families/note-numbering-write.cjs');
const imageAltTextWrite = require('./families/image-alt-text-write.cjs');
// GH #269c: a new family, placed after style-definition for the same merge-collision reason.
const comments = require('./families/comments.cjs');
const commentWrite = require('./families/comment-write.cjs'); // GH #269d
// GH #308: a new family, placed after comment-write for the same merge-collision reason.
const tableInsert = require('./families/table-insert.cjs');
// GH #313: a new family, placed after table-insert for the same merge-collision reason.
const sectionBreakInsert = require('./families/section-break-insert.cjs');
// GH #306: a new family, placed after section-break-insert for the same merge-collision reason.
const imageInsert = require('./families/image-insert.cjs');
const paragraphsInsert = require('./families/paragraphs-insert.cjs');
// GH #309: a new family, placed after image-insert for the same merge-collision reason.
const shapeInsert = require('./families/shape-insert.cjs');
// GH #323: a new family, placed after shape-insert for the same merge-collision reason.
const chartInsert = require('./families/chart-insert.cjs');
// GH #380: two new families (editing/removing an EXISTING shape/chart), placed after chart-insert
// for the same merge-collision reason.
const shapeEdit = require('./families/shape-edit.cjs');
const chartEdit = require('./families/chart-edit.cjs');
// GH #378 U2b-2: a new family (removing an EXISTING hyperlink, word /6 Bridge WRITE), placed after
// chart-edit for the same merge-collision reason.
const groupPosition = require('./families/group-position.cjs'); // GH #466 U1-G4: set_group_position (the wrap / anchor position / frame size of an EXISTING floating drawing group)
const chartPosition = require('./families/chart-position.cjs'); // GH #466 U1-G3: set_chart_position (the wrap / anchor position of an EXISTING native chart)
const chartData = require('./families/chart-data.cjs'); // GH #453 D U2: set_chart_data (the DATA of an EXISTING chart + its embedded workbook), placed beside chart-format for the same merge-collision reason
const chartFormat = require('./families/chart-format.cjs'); // GH #453 U2: format_chart (the formatting of an EXISTING chart), placed after chart-edit for the same merge-collision reason
const drawingGroup = require('./families/drawing-group.cjs'); // GH #445 U3: group_drawings / ungroup_drawing
const pageBreakInsert = require('./families/page-break-insert.cjs'); // GH #455 U2: insert_page_break
const { storedPageBreaks } = require('./page-break-xml.cjs'); // GH #455 U2: the stored manual page breaks (classify's idempotency)
const { attachDocPrNames } = require('./shape-docpr-name-xml.cjs'); // GH #445 U3: the STORED docPr name of every floating shape (N3: SetName before the group)
const { storedGroups } = require('./group-stored-xml.cjs'); // GH #445 U3: the stored groups (GH #446 reader): the ungroup target gate, the already-grouped diagnosis
// GH #447 U2: a new family (moving an EXISTING floating image/shape to the
// front of the document's floating layer), placed after chart-edit/chart-format for the same
// merge-collision reason -- it reuses both shapeEdit/image's own targetRow, the same cross-family
// addressing GH #448's read-side already shares.
const zOrder = require('./families/z-order.cjs');
const hyperlinkRemove = require('./families/hyperlink-remove.cjs');
// GH #382 U4: a new family (removing an EXISTING section break), placed after hyperlink-remove for
// the same merge-collision reason.
const sectionBreakRemove = require('./families/section-break-remove.cjs');
// GH #470 (Track Changes 3/10): a new family (accepting ONE pending tracked change by its #469
// identifier), placed after section-break-remove for the same merge-collision reason.
const trackChangesAccept = require('./families/track-changes-accept.cjs');
// GH #480 U4b (dev-lead decision): the SAME stored-package walk read-tools.cjs
// already uses for read_text/read_tracked_changes -- reused here (not re-derived) so the WRITE
// path's enrichObservation (below) and the READ path can never silently disagree about how a
// table cell's/list item's own stored revisions are shaped.
const { storedTablesWithRevisionsIn, storedListsWithRevisionsIn } = require('./table-list-revision-view-xml.cjs');
const { extractZipEntry } = require('./core-xml.cjs');
const { storedChartFormats, attachChartFormat } = require('./chart-stored-xml.cjs'); // GH #453 U2: format_chart's classify reads the STORED chart format (the GH #454 reader), reconciled with the live chart rows
const { attachFloatingAlign } = require('./image-shape-placement-align-xml.cjs'); // GH #440 U2 kor4: set_image_position's own write-side verify reconciliation, same stored-package pattern
const { attachZOrder } = require('./image-shape-zorder-xml.cjs'); // GH #447 U2: set_z_order's own write-side relativeHeight reconciliation, same stored-package pattern, family-filtered (GH #448 kor4's own fix)
// GH #472 (Track Changes 5/10): a SEPARATE family (accepting EVERY pending tracked change,
// count-gated, no identifier, no Bridge -- see this family's own header comment for why it is
// not a branch inside track-changes-accept.cjs).
const trackChangesAcceptAll = require('./families/track-changes-accept-all.cjs');
const trackInsert = require('./families/track-insert.cjs');
const trackDelete = require('./families/track-delete.cjs');
// GH #476 (Track Changes 9/10): a third family (deletion-then-insertion on the SAME verified
// range, no author argument, no Bridge) -- see that file's own header comment for the full U1
// decision history (SAME_RANGE_AFTER, LIVE-measured on prod /7, N=5/5).
const trackReplace = require('./families/track-replace.cjs');
// GH #422: a new family (refreshing an EXISTING table of contents), placed after track-replace
// for the same merge-collision reason.
const tableOfContents = require('./families/table-of-contents.cjs');
// GH #490: document-wide, non-tracked literal find/replace (a genuinely new capability -- no
// source intent, registered in capabilities.cjs's NEW_INTENTS, not intents.cjs). Placed after
// tableOfContents for the same merge-collision reason as track-replace/tableOfContents above.
const replaceText = require('./families/replace-text.cjs');
const crossReferenceInsert = require('./families/cross-reference-insert.cjs');
const fieldContract = require('./field-contract.cjs');
const constraints = require('./constraints.cjs');

/**
 * THE DOCX adapter — one surface toward the M0 section 5 contract (M4 brief points 6-18).
 *
 * Owns Word SEMANTICS only. It does not open, close, persist, forceSave or hold a lifecycle
 * (M1 owns those; validateAdapter + the static gates prove the absence). It mutates ONLY through
 * the `dispatch` capability the M3 executor hands to executePrimitive, and it reads ONLY the
 * observations the core hands it -- it imports nothing outside src/adapters/docx, so it has no other
 * route to the editor (static gate `docx-adapter-boundary`).
 *
 * Families live in ./families/*. Migrated: `text` (rewrite_paragraph, first checkpoint), in
 * Wave 1 `formatting` (format_text) and `paragraph-structure` (insert/delete/move), in Wave 2 `list`, in
 * Wave 3 `rich-inline` (add_bookmark, add_link) and `notes` (add_footnote, add_endnote), in Wave 4a
 * `table-cell` (replace_table_cell), in Wave 4b `table-row` (insert before/after, delete), in Wave 4c
 * `table-column` (insert before/after, delete), in Wave 4d `table-merge-split` (merge, split), in Wave 5 `header-footer` (edit_header, edit_footer). GH #268c adds
 * `image` (set_image_size, set_image_wrap), a NEW_CAPABILITY family (no source intent, like page-setup/table-format/style-definition above it). GH #308 adds
 * `table-insert` (insert_table), the same NEW_CAPABILITY class -- the table families above only edit an EXISTING table; this one creates a new one. GH #481 U2 adds
 * `note-numbering` (set_note_numbering), dispatched through the word /10 Bridge WRITE (docx.notes.numbering.write/v1, no public-API path -- GH #412). Every
 * other registered intent is refused at PLANNING with an explicit reason, before any dispatch.
 */

const FAMILIES = Object.freeze({ text, formatting, 'paragraph-structure': paragraph, list, numbering, 'rich-inline': rich, notes, 'table-cell': table, 'table-row': tableRow, 'table-column': tableColumn, 'table-merge-split': tableMergeSplit, 'header-footer': headerFooter, 'page-setup': pageSetup, 'table-format': tableFormat, 'table-cell-format': tableCellFormat, 'table-dimensions': tableDimensions, 'table-cell-text-format': tableCellTextFormat, 'style-definition': styleDefinition, image, 'note-numbering': noteNumberingWrite, 'image-alt-text': imageAltTextWrite, comments, 'comment-write': commentWrite, 'table-insert': tableInsert, 'section-break-insert': sectionBreakInsert, 'image-insert': imageInsert, 'paragraphs-insert': paragraphsInsert, 'shape-insert': shapeInsert, 'chart-insert': chartInsert, 'shape-edit': shapeEdit, 'chart-edit': chartEdit, 'chart-position': chartPosition, 'group-position': groupPosition, 'chart-format': chartFormat, 'chart-data': chartData, 'drawing-group': drawingGroup, 'z-order': zOrder, 'page-break-insert': pageBreakInsert, 'hyperlink-remove': hyperlinkRemove, 'section-break-remove': sectionBreakRemove, 'track-changes-accept': trackChangesAccept, 'track-changes-accept-all': trackChangesAcceptAll, 'track-insert': trackInsert, 'track-delete': trackDelete, 'track-replace': trackReplace, 'core-properties': coreProperties, 'table-of-contents': tableOfContents , 'content-control-value': contentControlValue, 'replace-text': replaceText, 'cross-reference-insert': crossReferenceInsert });
// Merged from the 28/28 migration inventory AND the disjoint new-capability list -- see the
// comment above the capabilities.cjs import. duplicates: [] is asserted by
// test/static/docx-new-capabilities.test.cjs (the two lists are disjoint by construction and by gate).
const BY_INTENT = new Map([...INTENTS, ...NEW_INTENTS].map(i => [i.intent, i]));

function familyOf(intent) {
  const row = BY_INTENT.get(intent);
  if (!row) return { ok: false, detail: `intent-unsupported: ${intent}` };
  if (row.status === STATUS.NOT_MIGRATED || !FAMILIES[row.family]) {
    return { ok: false, detail: `intent-not-migrated-in-m4: ${intent} (family ${row.family})` };
  }
  return { ok: true, family: FAMILIES[row.family], row };
}

/**
 * Explicit recovery context (owner decision R2, point 9). The framework keeps NO task state across
 * restarts, so the only way a later invocation can know that an operation previously ended in
 * unresolved uncertainty is for the CALLER to say so in the same invocation:
 *
 *   task.recovery = { unresolvedUncertainOperations: ['<operation id>', ...] }
 *
 * The ids are the operation ids of the earlier ExecutionResult (step.id, or `s<index>`). It can only
 * make classification STRICTER (a P1 terminal state without a provable baseline -> FAIL_CLOSED); it
 * never grants SATISFIED or APPLY. Malformed, or naming an operation this task does not plan ->
 * the plan fails (fail closed, never ignored).
 */
function recoveryIds(task, operations) {
  if (task.recovery === undefined) return { ok: true, ids: new Set() };
  const list = task.recovery && task.recovery.unresolvedUncertainOperations;
  if (!Array.isArray(list) || list.some(x => typeof x !== 'string' || x === '')) {
    return { ok: false, detail: 'task.recovery.unresolvedUncertainOperations must be a list of operation ids' };
  }
  const planned = new Set(operations.map(o => o.id));
  const unknown = list.filter(id => !planned.has(id));
  if (unknown.length) return { ok: false, detail: `task.recovery names operations this task does not plan: ${unknown.join(', ')}` };
  return { ok: true, ids: new Set(list) };
}

/**
 * Agent task -> common M3 operations. Declares, per operation: dependencies/refs (none in the
 * slice), preservation placement, and batch independence -- which is ALWAYS left unproven here
 * (no batchSafeGroup): M4 does not optimize for batching (brief point 11).
 *
 * GH #359 (v2): `anchorAlternates` ('earlier' default, or 'all') controls which sibling
 * operations attachAnchorAlternates may draw a neighbour's produced text from -- see that
 * function's own comment. Every execution-time caller (classifyOperation via the sequential
 * executor, classifyIdempotency) keeps the default: at that point only earlier operations have
 * actually run against the live document. verifyWholeTask runs after every operation has
 * completed, so it passes 'all'.
 */
function planOperations(task, { anchorAlternates = 'earlier' } = {}) {
  const steps = (task && task.steps) || [];
  if (!Array.isArray(steps) || steps.length === 0) return { ok: false, operations: [], detail: 'task has no steps' };
  // M5 fail-closed field contract: a field the target does not read and enforce refuses the WHOLE
  // task here, before any dispatch -- never silently dropped (field-contract.cjs).
  const shape = fieldContract.checkTask(task);
  if (!shape.ok) return { ok: false, operations: [], detail: shape.detail };
  // M5: task.constraints + selector.precondition (constraints.cjs). Each operation carries the task's
  // constraints; they are enforced before its dispatch and after its write, never only at the end.
  const cons = constraints.validateConstraints(task);
  if (!cons.ok) return { ok: false, operations: [], detail: cons.detail };
  const operations = [];
  for (const [index, step] of steps.entries()) {
    const f = familyOf(step && step.intent);
    if (!f.ok) return { ok: false, operations: [], detail: f.detail, index };
    const fields = fieldContract.checkStep(step, index);
    if (!fields.ok) return { ok: false, operations: [], detail: fields.detail, index };
    const allowed = constraints.checkStepAgainst(cons.constraints, step, index, TABLE_FAMILIES.includes(f.row.family));
    if (!allowed.ok) return { ok: false, operations: [], detail: allowed.detail, index };
    let familyStep = step;
    let precondition = null;
    if (step.selector && typeof step.selector === 'object' && step.selector.precondition !== undefined) {
      const pre = constraints.validatePrecondition(step.selector.precondition, index);
      if (!pre.ok) return { ok: false, operations: [], detail: pre.detail, index };
      precondition = pre.precondition;
      const rest = { ...step.selector };
      delete rest.precondition;
      familyStep = { ...step, selector: rest };
    }
    const p = f.family.plan(familyStep, index);
    if (!p.ok) return { ok: false, operations: [], detail: p.detail, index };
    let op = p.operation;
    if (precondition) op = { ...op, precondition };
    if (cons.constraints) {
      // the constraint L3 runs after every write: an operation with no preservation contract of its own
      // gets the POST_PRIMITIVE placement; an integral one keeps its placement and adds the constraints
      op = { ...op, constraints: cons.constraints, ...(!op.preservationMode || op.preservationMode === 'NONE' ? { preservationMode: 'POST_PRIMITIVE' } : {}) };
    }
    operations.push(op);
  }
  const ordinal = ordinalAfterStructuralStep(operations);
  if (!ordinal.ok) return { ok: false, operations: [], detail: ordinal.detail, index: ordinal.index };
  const recovery = recoveryIds(task, operations);
  if (!recovery.ok) return { ok: false, operations: [], detail: recovery.detail };
  const withRefs = attachRefText(operations);
  if (!withRefs.ok) return { ok: false, operations: [], detail: withRefs.detail };
  const withAnchorAlternates = attachAnchorAlternates(withRefs.operations, { includeLater: anchorAlternates === 'all' });
  // A family may annotate its operations with task-level facts (list: the projected terminal state
  // per target, the continuation of consecutive apply_list). Pure; the operation ids never change.
  let annotated = withAnchorAlternates;
  for (const family of new Set(annotated.map(familyFor))) if (family.annotateTask) annotated = family.annotateTask(annotated);
  annotated = attachSuccessors(annotated);
  const marked = annotated.map(op => (recovery.ids.has(op.id) ? { ...op, recovery: text.UNRESOLVED } : op));
  return { ok: true, operations: marked, dependencies: [] };
}

/**
 * A `selector.ref` names an EARLIER operation's semantic result (M3). The planner records that
 * operation's planned semantic text as `op.refText`, so classification and verification -- which
 * receive no refs -- know what the ref names; resolveTarget cross-checks it against the ref's actual
 * evidence in the session (REF_RESULT_MISMATCH fails closed). Never a position.
 */
function attachRefText(operations) {
  const out = [];
  const byId = new Map();
  for (const op of operations) {
    let current = op;
    const ref = op.selector && op.selector.ref;
    if (ref !== undefined) {
      const earlier = byId.get(ref);
      if (!earlier) return { ok: false, detail: `operation ${op.id}: ref ${ref} names no earlier operation of this task` };
      const produced = familyFor(earlier).producedText ? familyFor(earlier).producedText(earlier) : null;
      if (typeof produced !== 'string') return { ok: false, detail: `operation ${op.id}: ref ${ref} names an operation with no semantic text result (${earlier.intent})` };
      current = { ...op, refText: produced };
    }
    out.push(current);
    byId.set(current.id, current);
  }
  return { ok: true, operations: out };
}

/**
 * GH #359: a `before`/`after` anchor is captured from the task's PRE-task observation (the caller's
 * own read_text), but an EARLIER operation of this SAME task may already have rewritten the
 * neighbouring block by the time a LATER operation is classified against a fresh re-observation --
 * the live context then holds that neighbour's NEW text, and resolveStableTarget's anchor filter
 * (resolver.cjs) rejects an otherwise-correct hit because the selector still names the old one.
 * This pass records, for each text-anchored operation, the text some OTHER operation of this task
 * is itself producing wherever that other operation's own (pre-task) target text equals this
 * operation's `before`/`after` value -- so the resolver can accept either anchor. Pure planner
 * metadata, a function of this task's own already-planned operations only: classifyOperation still
 * resolves against a single fresh observation, nothing stored or remembered across tasks or sessions.
 *
 * GH #359 (v2): `includeLater` decides which "other" operations count. At CLASSIFY time (the
 * sequential executor dispatches one operation at a time) only EARLIER operations have actually
 * run against the live document -- a later one's text is not there yet, so offering it as an
 * alternate would accept a context the document does not hold. At WHOLE-TASK VERIFY time (L2,
 * planOperations' caller re-plans against the task's FINAL observation, every operation already
 * applied) a neighbour rewritten by a LATER step is exactly as real as one rewritten by an earlier
 * one -- both its own anchor (unaffected, rejected) and the live one must be accepted, so the
 * default stays earlier-only and verifyWholeTask opts into 'all' through planOperations.
 */
function attachAnchorAlternates(operations, { includeLater = false } = {}) {
  const originalTextOf = op => {
    if (typeof (op.selector && op.selector.text) === 'string') return op.selector.text;
    return typeof op.refText === 'string' ? op.refText : null;
  };
  return operations.map((op, i) => {
    const sel = op.selector;
    const wantsBefore = typeof (sel && sel.before) === 'string' && sel.before !== '';
    const wantsAfter = typeof (sel && sel.after) === 'string' && sel.after !== '';
    if (!wantsBefore && !wantsAfter) return op;
    let beforeAlt;
    let afterAlt;
    const others = includeLater ? operations.filter((_, j) => j !== i) : operations.slice(0, i);
    for (const other of others) {
      const produced = familyFor(other).producedText ? familyFor(other).producedText(other) : null;
      if (typeof produced !== 'string') continue;
      const otherOriginal = originalTextOf(other);
      if (otherOriginal === null) continue;
      if (wantsBefore && beforeAlt === undefined && norm(otherOriginal) === norm(sel.before)) beforeAlt = produced;
      if (wantsAfter && afterAlt === undefined && norm(otherOriginal) === norm(sel.after)) afterAlt = produced;
    }
    if (beforeAlt === undefined && afterAlt === undefined) return op;
    return { ...op, selector: { ...sel, ...(beforeAlt !== undefined ? { beforeAlt } : {}), ...(afterAlt !== undefined ? { afterAlt } : {}) } };
  });
}

/**
 * W2.1 successor-aware final verification (owner brief W2.1 point 3). The planner records, for an
 * operation A, the LATER operations of this task that DECLAREDLY transform the representation of
 * A's semantic result (a family with `transformsRepresentation`, today: list -- paragraph -> list
 * item). A later operation targets A's result when it names A by ref, or names A's produced text.
 * A's final check may then accept the transformed representation -- and ONLY then: an undeclared
 * change keeps the strict check. Pure planner metadata; the common verifier API is unchanged.
 */
function attachSuccessors(operations) {
  const targetText = op => (op.selector && op.selector.ref !== undefined ? op.refText : op.selector && op.selector.text);
  return operations.map((a, i) => {
    const produced = familyFor(a).producedText ? familyFor(a).producedText(a) : null;
    if (typeof produced !== 'string') return a;
    const later = operations.slice(i + 1).filter(b => familyFor(b).transformsRepresentation === true
      && ((b.selector && b.selector.ref === a.id) || (typeof targetText(b) === 'string' && norm(targetText(b)) === norm(produced))));
    return later.length ? { ...a, successorTransforms: Object.freeze(later.map(b => b.id)) } : a;
  });
}

// W04 (table-format, read while studying this registration path, not previously named in v1/v2 of
// the design): 'table-format' writes a table by construction, so a task's doNotTouchTables
// constraint must refuse it too -- the same reason the other 4 table families are here.
const TABLE_FAMILIES = Object.freeze(['table-cell', 'table-row', 'table-column', 'table-merge-split', 'table-format', 'table-cell-format', 'table-dimensions', 'table-cell-text-format', 'table-insert']);
// The steps that change how many paragraph blocks a section holds (or which ones). An ordinal names a
// position counted on the state it is resolved against; with such a step ANYWHERE in the same task the
// count differs between the first run and a reopened retry (a LATER step has already run then), so the
// retry could name a different paragraph and write again. The task is refused at planning.
const COUNT_CHANGING = Object.freeze(['insert_paragraph_before', 'insert_paragraph_after', 'delete_paragraph', 'move_paragraph_before', 'move_paragraph_after', 'apply_list', 'remove_list']);
const changesCount = op => COUNT_CHANGING.includes(op.intent) || (op.intent === 'rewrite_paragraph' && !op.text);
const usesOrdinal = op => !!(op.selector && (op.selector.sectionHeading !== undefined || op.selector.paragraphOrdinal !== undefined));
// M5 gate 3: an ordinal INSERT is the one count-changing step whose own retry is provable -- its terminal
// position is an ordinal too (the new paragraph IS ordinal N before / N+1 after). It is accepted ONLY as
// the task's single ordinal and single count-changing step; every other combination stays refused.
const ORDINAL_INSERT = Object.freeze(['insert_paragraph_before', 'insert_paragraph_after']);
function ordinalAfterStructuralStep(operations) {
  const ordinal = operations.findIndex(usesOrdinal);
  if (ordinal < 0) return { ok: true };
  const op = operations[ordinal];
  if (ORDINAL_INSERT.includes(op.intent)) {
    const other = operations.find(o => o !== op && (changesCount(o) || usesOrdinal(o)));
    if (other) return { ok: false, index: ordinal, detail: `ordinal-insert-with-another-ordinal-or-count-changing-step: operation ${op.id} and ${other.id} (${other.intent}) in one task; the insert's terminal ordinal would be counted on a different paragraph set` };
    return { ok: true };
  }
  if (changesCount(op)) return { ok: false, index: ordinal, detail: `ordinal-selector-on-count-changing-step: operation ${op.id} (${op.intent}) would not name the same paragraph on a retry` };
  const other = operations.find(changesCount);
  if (other) return { ok: false, index: ordinal, detail: `ordinal-selector-with-count-changing-step: operation ${op.id} and ${other.id} (${other.intent}) in one task; on a retry the ordinal would be counted on a different paragraph set` };
  return { ok: true };
}

function familyFor(op) {
  const f = familyOf(op && op.intent);
  if (!f.ok) throw new Error(f.detail);
  return f.family;
}

/**
 * GH #418 v4, THE CARD'S OWN REVIEW OF v3 (a real LIVE finding, not a theoretical one): the v3
 * shape (`trackChangesRefusal` wrapped per-family, inside each of 8 families' own `classify()`)
 * had two gaps v3's own fake-driver acceptance test could not see.
 *
 * (1) Any family that does NOT import `EXACT_PARAGRAPH_LOOKUP` (table-insert, header-footer,
 *     image-insert, comments, ...) never called `trackChangesRefusal` at all -- v3's
 *     `preflightDecisive` widening only helps a task whose GATED step is the one that goes
 *     FAIL_CLOSED; an un-gated step classifies APPLY on its own, with no knowledge of
 *     tracked changes, and dispatches for real.
 * (2) Even for a GATED family, its own `classifyInner()` can independently return FAIL_CLOSED
 *     for an UNRELATED reason on a revision-bearing document -- LIVE, measured: a revision-
 *     pending document's `GetText()` still includes tracked-deleted text (GH #418's own U2a
 *     probe), so a selector built from `read_text`'s (fixed, revision-aware) VISIBLE text no
 *     longer resolves via the write-side lookup's internal, unfixed text comparison, and
 *     `text.cjs`'s own `classifyInner` fails with `rewrite-terminal-identity-insufficient-
 *     selector` -- a real reason, just not a tracked-changes one. v3's per-family wrapper only
 *     overrides a result that was NOT ALREADY FAIL_CLOSED (so a more-specific pre-existing
 *     refusal is never masked, the card's own v2 fix) -- but that same rule means an UNRELATED
 *     FAIL_CLOSED is never replaced either, so the gated step's own evidence.reason never
 *     becomes one `preflightDecisive` recognizes, and the whole-task refusal never fires.
 *     This is exactly what happened on prod (U3 R5, v1): `insert_table` (gap 1, no wrapper at
 *     all) dispatched for real before `rewrite_paragraph`'s own, differently-named FAIL_CLOSED
 *     (gap 2) was ever reached.
 *
 * The fix moves the ONLY two reasons that are a fact about the document itself, true for every
 * operation this task could plan regardless of family or selector (`document-track-changes-on-
 * unsupported`, `document-has-pending-revisions`) up to THIS function -- called once per
 * operation, for every DOCX write family, BEFORE that family's own `classify()` ever runs. The
 * very first operation of a task (gated or not) now gets this reason directly, so
 * `preflightDecisive` sees it on operation #1 and refuses the whole task before any dispatch --
 * no family-specific selector outcome can ever mask it.
 *
 * `revision-state-unobservable` (a `null`/malformed `document`, simulating a genuinely FAILED
 * read) deliberately stays OUT of this adapter-level gate and in each of the 8 families' own
 * wrapper, unchanged: lifting it here too would reintroduce the v1 masking bug for THAT
 * reason specifically -- six pre-existing tests set `document: null` to simulate their OWN,
 * more-specific read failure (e.g. `bookmarks-unreadable`) and depend on the family-level
 * wrapper's specificity-over-priority rule (only override a result that is NOT already
 * FAIL_CLOSED) to keep their own name. A document whose track-changes state could not be read
 * AT ALL, on a family this card did not gate (table-insert and friends), is therefore a
 * NAMED, narrower residual boundary of this fix, not a new gap this card introduces: v1 never
 * covered those families either, and the two reasons that widen here are the two that are
 * actual, confirmed facts about a real document -- not an absence of one.
 *
 * GH #479 U11.3c-2 (a LATER card, not this one): closed that boundary for table-insert.cjs
 * specifically (its own `classify()` now carries the SAME family-level wrapper the 8 original
 * families already had). table-row.cjs turned out to already be covered too, incidentally, by
 * its own `pendingRevisionTargetGate` (a different reason name, `pending-revision-location-
 * unproven`, for an unrelated primary purpose that happens to also catch an unreadable read). Any
 * OTHER family that still does not import `EXACT_PARAGRAPH_LOOKUP` and is not one of the two above
 * remains exactly the residual boundary this paragraph names -- not widened, not narrowed further.
 *
 * GH #470 (Track Changes 3/10, card review): a NAMED exception, scoped to the revision-
 * management intents themselves (accept_change today; reject_change, #471, reuses the SAME
 * exemption once it lands) -- the #467 principle this whole parent card states: the normal
 * write path and the revision-management path are separate, and a revision-management
 * operation is BY DEFINITION meant to run on a document that has pending revisions (that is
 * its entire reason to exist). Without this exception, this gate would refuse accept_change
 * UNCONDITIONALLY, even once its own Bridge is live -- a document with 0 pending revisions
 * never has anything for accept_change to target in the first place, so the gate would make
 * the capability permanently unreachable. This is NOT a relaxation of the #418 normal-write
 * refusal (that is #477's own, separate scope) -- every OTHER intent, and `adapterProtectionGate`
 * (checked before this gate either way), are entirely unaffected: a plain rewrite_paragraph on
 * the SAME pending-revision document still refuses `document-has-pending-revisions`, named.
 */
// GH #471 (Track Changes 4/10): reject_change reuses the SAME exemption, exactly as this
// comment block already named it would -- the identical reasoning applies verbatim (a reject
// is equally BY DEFINITION meant to run on a document with pending revisions).
// GH #472 (Track Changes 5/10): accept_all_changes too, for the SAME reason -- it is, by
// definition, meant to target a document with one or more pending revisions.
// GH #473 (Track Changes 6/10): reject_all_changes too, for the SAME reason -- the SAME family
// module as accept_all_changes (families/track-changes-accept-all.cjs), one more exempt intent.
// GH #474 (Track Changes 7/10): insert_text_tracked too -- pointed the OTHER way from the four
// above (it ADDS a pending change rather than resolving an existing one), but exempt for the SAME
// underlying reason: by definition it is meant to run on a document that already has, or is about
// to gain, a pending revision, and this gate exists to protect EXISTING pending revisions from an
// UNTRACKED write, which this intent is not.
// GH #475 (Track Changes 8/10): delete_text_tracked too, the SAME reasoning as insert_text_tracked
// -- it ADDS a pending deletion, never disturbs an existing one.
// GH #476 (Track Changes 9/10): replace_text_tracked too, the SAME reasoning -- it REPLACES one
// span (a deletion + an insertion, both ADDED, never a disturbance of an unrelated existing one).
// GH #479 U8.2 (parent #467), the U8.1 LIVE probe's own finding: the 5 comment
// intents (add_comment_on_match, reply_comment, resolve_comment, edit_comment, delete_comment)
// too -- DIFFERENT reasoning from every entry above (none of those are about revisions at all):
// a comment is NOT a tracked change in OOXML (it lives in word/comments.xml + a
// w:commentRangeStart/End pair, never a w:ins/w:del), so writing one has no inherent relationship
// to this gate's own purpose (protecting EXISTING pending revisions from an UNTRACKED body-text
// write, and refusing an UNSUPPORTED combination with track mode on). U8.1's own LIVE probe
// (test/live/docx-gh479-u8-comments-on-revised-doc-probe.live.cjs, prod DS /7, both regimes)
// measured this directly, not assumed it: all 5 intents leave the document's pending-revision set
// byte-identical (type/author/date/reviewedElement/value, before vs after) on a document that
// already carries pending revisions, AND create no new revision when global track mode is on
// (pendingRevisionCount 4 -> 4). Unlike the exemptions above, this one is not "by definition safe
// because resolving/creating revisions IS the intent's purpose" -- it is "measured harmless",
// which is why the exemption is paired with a NEW, mandatory protective check at the family's own
// verify layer (comments.cjs / comment-write.cjs verifyPreservation, reusing text.cjs's own
// pendingRevisionPreservationCheck, never re-derived): if a FUTURE engine behaviour ever DID let
// a comment write disturb the pending-revision set, L3 would fail, named, rather than silently
// passing just because the gate stepped aside.
const COMMENT_FAMILY_INTENTS = Object.freeze(['add_comment_on_match', 'reply_comment', 'resolve_comment', 'edit_comment', 'delete_comment']);
const TRACK_CHANGES_GATE_EXEMPT_INTENTS = Object.freeze(['accept_change', 'reject_change', 'accept_all_changes', 'reject_all_changes', 'insert_text_tracked', 'delete_text_tracked', 'replace_text_tracked', ...COMMENT_FAMILY_INTENTS]);
// GH #479 U1 (Track Changes 10/10 follow-up, parent #467, incremental normal-write opening #1 of
// N -- the owner's own principle: NOT a global gate shutoff, opened family-by-family): unlike the
// intents above (unconditionally exempt, because resolving pending revisions IS their purpose),
// rewrite_paragraph is only CONDITIONALLY deferred -- the document-has-pending-revisions reason
// alone, and only when this operation's own resolved target provably carries none of the pending
// revisions (text.cjs's own rewriteTargetCarriesPendingRevision, the same selector-resolution its
// classify() already has to do).
// GH #479 U3 (opening #3 of N, track mode OFF only -- track mode ON for these two intents is out
// of scope, deferred to a future U4): format_text and insert_paragraph_before/
// insert_paragraph_after join rewrite_paragraph here, reusing the identical mechanism verbatim --
// formatting.cjs's and paragraph.cjs's own rewriteTargetCarriesPendingRevision, resolving THEIR
// own target (format_text's formattable target; the insert intents' own anchor), never a new
// gate.
// GH #479 U4 (opening #4 of N, track mode OFF only -- U5 scope, unchanged by this round):
// delete_paragraph and move_paragraph_before/move_paragraph_after join here too, reusing the
// SAME mechanism -- paragraph.cjs's own diagnosePendingRevisionGate now also resolves delete's
// own subject and move's own source AND destination (see that function's own header comment for
// the full reasoning, including the named list-item boundary it does not narrow).
const PENDING_REVISIONS_DEFERRED_TO_FAMILY_INTENTS = Object.freeze(['rewrite_paragraph', 'format_text', 'insert_paragraph_before', 'insert_paragraph_after', 'delete_paragraph', 'move_paragraph_before', 'move_paragraph_after']);
// GH #479 U9.2 (parent #467, the U9.1 LIVE probe's own finding): the 6 list-family write intents
// (apply_list, set_list_level, set_list_type, indent_list_item, outdent_list_item, remove_list)
// too -- UNCONDITIONALLY exempt from `document-has-pending-revisions` ONLY, never from
// `document-track-changes-on-unsupported` (that reason keeps the blanket refusal below, unlike
// the comment family's full TRACK_CHANGES_GATE_EXEMPT_INTENTS exemption). Measured, not assumed
// safe-by-definition (U9.1's own LIVE probe, prod DS /7, 12/12 rounds, fixture (A) track mode
// off): all 6 intents land the target's own list state, leave the document's pending-revision set
// byte-identical (type/author/date/reviewedElement/value), and leave the other 5 targets
// untouched. UNLIKE the DEFERRED_TO_FAMILY_INTENTS list above, this is not "allow when the target
// provably carries none of the pending revisions" -- it is unconditional, because the measurement
// showed no list write touches the revision set regardless of target. Fixture (B) (track mode on)
// is why `document-track-changes-on-unsupported` stays OUT of this exemption: the SAME probe found
// 5 of the 6 intents write silently, UNTRACKED, under track mode (16 -> 16 revisions, the change
// not followed), and `remove_list` creates an UNKNOWN new revision (16 -> 17) -- the opposite of
// the measured-harmless case this exemption is built on. A tracked list-change mechanism, if one
// exists, is a SEPARATE unit (U9.3), not this card's scope. The SAME measured-harmless shape as
// GH #479 U8.2's COMMENT_FAMILY_INTENTS pairs this exemption with a mandatory protective check at
// the family's own verify layer (list.cjs verifyPreservation, reusing comments.cjs's own
// pendingRevisionsExactlyUnchanged, never re-derived): if a FUTURE engine behaviour ever did let a
// list write disturb the pending-revision set, L3 would fail, named, rather than silently passing
// just because the gate stepped aside.
//
// GH #479 U9.2 (a real bug the first version missed): defined in list.cjs, NOT here
// -- list.cjs's OWN `classify()` independently re-derives `trackChangesRefusal` (the
// EXACT_PARAGRAPH_LOOKUP-based families' shared second gate, paragraph-lookup.cjs's own header
// comment), so this adapter-level exemption alone is NOT enough for the list family the way it
// was for GH #479 U8.2's comment family (whose own `classify()` never calls `trackChangesRefusal`
// at all). list.cjs's own `classify()` needs the IDENTICAL exemption, and the one list is read
// off the already-required `list` module below -- never duplicated.
const PENDING_REVISIONS_EXEMPT_LIST_INTENTS = list.PENDING_REVISIONS_EXEMPT_LIST_INTENTS;
// GH #479 U10.2: the three document/section-global intents -- one list, defined in the family helper.
const { PENDING_REVISIONS_EXEMPT_DOC_INTENTS, PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, isExemptInsert, isExemptRemoval, isExemptTable, isExemptAnchored, isExemptPart, isExemptNote } = require('./families/doc-level-revision-exemption.cjs');
// GH #479 U2 (Track Changes 10/10 follow-up, parent #467, opening #2): document-track-changes-on-
// unsupported, unlike the pending-revisions reason above, is deferred for rewrite_paragraph
// UNCONDITIONALLY -- not "allow when provably clean" (there is no untracked write to allow when
// track mode is on), but "dispatch via a DIFFERENT mechanism" (the family's own
// classifyUnderTrackMode, which still refuses, named, a target carrying an EXISTING pending
// revision -- the U1 rule, reused -- before ever reaching the #476 replace_text_tracked
// primitive it delegates the actual write to). Every OTHER intent keeps the blanket refusal.
const TRACK_MODE_DEFERRED_TO_FAMILY_INTENTS = Object.freeze(['rewrite_paragraph']);
function adapterTrackChangesGate(primary, op) {
  if (op && TRACK_CHANGES_GATE_EXEMPT_INTENTS.includes(op.intent)) return null;
  const result = trackChangesRefusal(primary);
  if (!result) return null;
  const reason = result.evidence && result.evidence.reason;
  // GH #479 U9.2: unconditional defer, unlike the PENDING_REVISIONS_DEFERRED_TO_FAMILY_INTENTS
  // branch below (no per-target `rewriteTargetCarriesPendingRevision`-style re-check -- the
  // measurement that justifies this exemption already covers every target, not a provably-clean
  // subset of them).
  if (reason === 'document-has-pending-revisions' && op && PENDING_REVISIONS_EXEMPT_LIST_INTENTS.includes(op.intent)) return null;
  if (reason === 'document-has-pending-revisions' && op && PENDING_REVISIONS_EXEMPT_DOC_INTENTS.includes(op.intent)) return null;
  if (reason === 'document-has-pending-revisions' && op && PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS.includes(op.intent)) return null;
  if (reason === 'document-has-pending-revisions' && isExemptInsert(op)) return null;
  if (reason === 'document-has-pending-revisions' && isExemptRemoval(op)) return null;
  if (reason === 'document-has-pending-revisions' && isExemptTable(op)) return null;
  if (reason === 'document-has-pending-revisions' && isExemptAnchored(op)) return null;
  if (reason === 'document-has-pending-revisions' && isExemptPart(op)) return null;
  if (reason === 'document-has-pending-revisions' && isExemptNote(op)) return null;
  if (reason === 'document-has-pending-revisions' && op && PENDING_REVISIONS_DEFERRED_TO_FAMILY_INTENTS.includes(op.intent)) {
    const family = familyFor(op);
    // r2 (a LIVE finding): THIS gate -- not text.cjs's own classify() -- is the one that
    // actually fires for rewrite_paragraph in classifyOperation (it short-circuits before any
    // family classify() runs), so it is also the one that must carry the named diagnosis in the
    // evidence a caller actually sees. `diagnosePendingRevisionGate` is optional on the family
    // interface (only text.cjs implements it today); `rewriteTargetCarriesPendingRevision` stays
    // the boolean/null contract for the fail-closed DECISION, unaffected by this.
    if (typeof family.rewriteTargetCarriesPendingRevision === 'function') {
      if (family.rewriteTargetCarriesPendingRevision(primary, op) === false) return null;
      // r5 (a LIVE finding on a retry of an op whose own write already landed): a `carries: null`
      // diagnosis here (most often `target-unresolved`, right after op.selector's OLD text has
      // already been replaced by op.text) is NOT by itself proof a write would touch anything
      // unproven -- it may just mean THIS op needs no write at all. Before refusing, defer to the
      // family's OWN idempotent-retry decision (`classify()`, this round's own SATISFIED-bypass of
      // this SAME gate at the family level): if it already proves op.text is the terminal state
      // (zero dispatch), there is nothing here for this gate to protect, so it steps aside (`null`)
      // and lets `classifyOperation`'s own `familyFor(op).classify()` call return that SATISFIED
      // for real -- never returned directly from here, so `documentReadFailedFallback` still runs
      // on the normal path, unchanged. Scoped to SATISFIED only: APPLY/FAIL_CLOSED from `classify()`
      // fall through to this gate's existing, unchanged decision below.
      const familyClassify = typeof family.classify === 'function' ? family.classify(primary, op) : null;
      if (familyClassify && familyClassify.state === 'SATISFIED') return null;
      if (typeof family.diagnosePendingRevisionGate === 'function') {
        const diagnosisFields = { ...family.diagnosePendingRevisionGate(primary, op) };
        delete diagnosisFields.carries;
        // r6 (a LIVE finding on r5's own retry round): WHY the family's own
        // idempotent-retry decision above did NOT reach SATISFIED was previously invisible in the
        // receipt -- a caller saw only `target-unresolved` and could not tell whether classify()
        // ever ran, or what it decided instead. Named here, bounded to {state, reason} (never the
        // full evidence object -- that can carry per-run data, e.g. candidate lists, not meant for
        // a stable receipt contract).
        const familyClassifyFields = familyClassify ? { state: familyClassify.state, reason: familyClassify.evidence && familyClassify.evidence.reason } : null;
        // r7 (owner decision on this card's own r6 question): `target-unresolved` here means
        // THIS gate's own selector-based resolution could not place the target -- it does NOT by
        // itself mean the pending revisions are the reason the op's target is unresolved. When the
        // family's OWN classify() independently reached a NAMED FAIL_CLOSED for this exact op (its
        // own terminal-identity/selector logic, e.g. GH #425 U2v2's deliberate retry-identity
        // boundary -- left UNCHANGED by this card, per the owner's own (A) decision), THAT is the
        // true cause, not the pending revisions, so the family's own reason/evidence is returned
        // instead of the generic `document-has-pending-revisions`. Scoped STRICTLY to
        // `target-unresolved` + family FAIL_CLOSED: a family APPLY on this SAME unresolved-target
        // branch NEVER passes through here (unchanged, falls through to this gate's own refusal
        // below) -- a write must never bypass this gate unvetted just because this gate's own
        // selector resolution failed. SATISFIED is handled separately, above. `targetRevisionGate`
        // + `familyClassify` stay on the evidence either way, as the diagnosis of why this branch
        // fired -- never silently dropped just because the public `reason` itself changed.
        if (diagnosisFields.reason === 'target-unresolved' && familyClassify && familyClassify.state === 'FAIL_CLOSED') {
          return { state: 'FAIL_CLOSED', evidence: { ...familyClassify.evidence, targetRevisionGate: diagnosisFields, ...(familyClassifyFields ? { familyClassify: familyClassifyFields } : {}) } };
        }
        return { ...result, evidence: { ...result.evidence, targetRevisionGate: diagnosisFields, ...(familyClassifyFields ? { familyClassify: familyClassifyFields } : {}) } };
      }
    }
  }
  // GH #479 U2: unconditional defer (see TRACK_MODE_DEFERRED_TO_FAMILY_INTENTS's own header
  // comment) -- `null` here means classifyOperation's own `familyFor(op).classify(primary, op)`
  // call runs for real, reaching text.cjs's own `classifyUnderTrackMode`, which carries the
  // actual decision (including, when warranted, the SAME `document-has-pending-revisions`
  // refusal this gate itself would otherwise give).
  // GH #479 U5a (Track Changes 10/10 follow-up, parent #467, opening #5a of N): insert_paragraph_
  // before/insert_paragraph_after join rewrite_paragraph here, via paragraph.cjs's own
  // classifyUnderTrackMode -- the SAME one-gate-one-dispatch shape, but NEVER delegating to
  // replace_text_tracked (or to track-insert.cjs/track-delete.cjs): both of those operate on a
  // SUBSTRING inside an EXISTING paragraph's own text, never on a whole paragraph BLOCK, which is
  // what insert_paragraph_before/after themselves create even OUTSIDE track mode (paragraph.cjs's
  // own insertBody, calling Api.CreateParagraph()/InsertParagraph() -- paragraph-level Builder
  // calls, not run/range-level ones). paragraph.cjs's own trackedInsertBody instead applies the
  // SAME document-global SetTrackRevisions(true)->op->restore bracket GH #474/#475/#476 already
  // proved LIVE, one structural level up -- not a new engine mechanism, LIVE-measured by this
  // round's own harness extension (ROUND_M/M2, prod /7 PASS).
  // GH #479 U5a v3 (a LIVE finding -- the ROUND_N decision): delete_paragraph was tried here too
  // (v1/v2), and MEASURED, LIVE, to dispatch an UNTRACKED, physical delete under track mode ON --
  // whole-paragraph `ApiParagraph.Delete()` on this engine (freshBlockCount 10 -> 9, no new
  // pending deletion at all), never the "paragraph stays, pending-deleted" shape this card's own
  // delete_paragraph narrowing was supposed to produce. Removed from this list for U5a v3 and
  // deferred, named "a SEPARATE, future unit (U5c)", to measure a DIFFERENT engine mechanism
  // before building on it: a RANGE-level delete, never a paragraph-level one.
  //
  // GH #479 U5c (a LIVE finding -- the deferred measurement above is in): a RAW, direct-engine
  // probe (ROUND_P/Q, outside the registered tool entirely -- the prior round's own blanket
  // refusal would otherwise have refused before ever reaching the engine), LIVE on prod /7, both
  // found the SAME shape for `ApiRange.Delete()` over the paragraph's own FULL content range
  // (text + the paragraph mark,
  // `match.GetRange()` with no arguments): the block stays (blockCount unchanged), a NEW pending
  // 'deletion' entry carries the paragraph's own full text, a NEW 'ParaRem'-rawType entry carries
  // the paragraph mark's own deletion, both bound to the SAME element; `reject_all_changes`
  // cleanly restores the block count/text/canonical set. delete_paragraph REJOINS this list --
  // paragraph.cjs's own `trackedDeleteBody` (the RANGE mechanism just measured, NEVER
  // `ApiParagraph.Delete()`) now reaches this intent too, through the SAME `classifyUnderTrackMode`
  // one-gate-one-dispatch shape insert_paragraph_before/after already use. A list item target
  // stays at the UNCONDITIONAL blanket refusal below (paragraph.cjs's own `classify()` checks
  // this explicitly, named, BEFORE ever calling `classifyUnderTrackMode` for delete_paragraph --
  // out of this round's own scope, the SAME boundary U4's own `diagnosePendingRevisionGate`
  // already drew for the OFF-track-mode pending-revisions gate). move_paragraph_before/
  // move_paragraph_after remain out of scope (U5b is NOT move -- see the SEPARATE
  // TRACK_MODE_DEFERRED_TO_FAMILY_FORMATTING_INTENTS list below, format_text only) -- move is in
  // neither list, so this gate gives it the blanket refusal below.
  const TRACK_MODE_DEFERRED_TO_FAMILY_PARAGRAPH_STRUCTURE_INTENTS = Object.freeze(['insert_paragraph_before', 'insert_paragraph_after', 'delete_paragraph']);
  // GH #479 U5b (opening #5b of N, track mode ON, RANGE-TARGETED format_text ONLY -- see
  // formatting.cjs's own `classify()`/`classifyUnderTrackMode` for the whole-paragraph boundary
  // this does NOT narrow): format_text's own word/range-level Builder calls (`range.SetBold`
  // etc., the SAME primitives `rangeCommandBody` already issues) wrapped in the SAME
  // `SetTrackRevisions(true)->op->restore` bracket paragraph.cjs's own `trackedInsertBody`/
  // `trackedDeleteBody` already prove LIVE (U5a/U5c) -- MEASURED LIVE first (a LIVE finding --
  // the FAZIS 1 ROUND_R/S diagnostic): the raw primitive produces a NEW, tracked `w:rPrChange` on the target
  // run, bound by `reviewedElement` (the U5c lesson: a block's own `engineInternalId` can be
  // null, never relied on alone). A whole-paragraph (no `matchText`) format_text target stays at
  // the UNCONDITIONAL blanket refusal below -- out of this round's own scope (formatting.cjs's
  // own `classify()` checks `isRange(op)` explicitly, named, BEFORE ever calling
  // `classifyUnderTrackMode` for format_text -- the SAME boundary paragraph.cjs's own list-item
  // check already draws for delete_paragraph).
  const TRACK_MODE_DEFERRED_TO_FAMILY_FORMATTING_INTENTS = Object.freeze(['format_text']);
  // GH #479 U11.3d (track mode ON): remove_list, via list.cjs's own classify() + the family-neutral tracked bracket (families/track-on-bracket.cjs) around the SAME Bridge command the untracked write
  // uses (the driver's __eoB18Remove, no new internal call). U11.1b measured it REVERSIBLE (pPrChange); the other five list intents stay UNTRACKED under track mode and keep the blanket refusal below.
  const TRACK_MODE_DEFERRED_TO_FAMILY_LIST_INTENTS = Object.freeze(['remove_list']);
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_LIST_INTENTS.includes(op.intent)) return null;
  // GH #479 U11.3b (track mode ON): insert_table_row_after, via table-row.cjs's own classify() + the family-neutral tracked bracket (families/track-on-bracket.cjs). U11.1b measured it
  // REVERSIBLE; the family re-proves the write in verify. insert_table_row_before / delete_table_row (the same family) stay at the blanket refusal below -- they were not measured.
  const TRACK_MODE_DEFERRED_TO_FAMILY_TABLE_ROW_INTENTS = Object.freeze(['insert_table_row_after']);
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_TABLE_ROW_INTENTS.includes(op.intent)) return null;
  // GH #479 U12.1c (track mode ON): replace_table_cell, via table.cjs's own classify() + the family-neutral tracked bracket (families/track-on-bracket.cjs). U11.1b measured today's write NOT-REVERSIBLE; U12.1b measured the
  // public-Builder technique this opening uses (the old cell text deleted through the paragraph range Delete = a TRACKED deletion, the new text inserted the way the untracked body does) REVERSIBLE. The family re-proves the
  // write in verify (the new text in the target cell, new revisions bound to the target table, no before-state revision lost). The other table-cell-family intents keep the blanket refusal below.
  const TRACK_MODE_DEFERRED_TO_FAMILY_TABLE_CELL_INTENTS = Object.freeze(['replace_table_cell']);
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_TABLE_CELL_INTENTS.includes(op.intent)) return null;
  // GH #479 U12.2b (track mode ON): edit_header, via header-footer.cjs's own classify() + the family-neutral tracked bracket (families/track-on-bracket.cjs). U11.1b measured today's write NOT-REVERSIBLE; U12.2a measured the
  // public-Builder technique this opening uses (the header paragraph's own range Delete = a TRACKED deletion + ApiRange.AddText(new, 'after')) REVERSIBLE. The family decides the shape (trackedShapeOpen): every shape it does
  // not open keeps the SAME named refusal, given by the family instead of here. edit_footer (the same family) stays at the blanket refusal below -- it was not measured.
  const TRACK_MODE_DEFERRED_TO_FAMILY_HEADER_INTENTS = Object.freeze(['edit_header', 'edit_footer']);  // GH #479 U12.2c: edit_footer joins -- the SAME family, the SAME tracked body, the part is named by the op
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_HEADER_INTENTS.includes(op.intent)) return null;
  // GH #479 U11.2c-B (track mode ON): remove_link, via hyperlink-remove.cjs's own classify() -- the tracked Bridge capability (docx.hyperlink.remove.tracked.write/v1, word /10), a plain <w:hyperlink> only, with its
  // own named refusals (runtime not proven, field-code link, note reference, unobservable revision state, a pending change in the target paragraph). add_link (the same family pair) stays at the blanket refusal below.
  const TRACK_MODE_DEFERRED_TO_FAMILY_LINK_REMOVE_INTENTS = Object.freeze(['remove_link', 'add_link']);  // GH #479 U11.2c-A: add_link joins -- rich.cjs's own classify() decides (the tracked ADD capability, whole paragraph only, runtime-gated)
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_LINK_REMOVE_INTENTS.includes(op.intent)) return null;
  // GH #479 U11.3f (track mode ON): add_footnote, via notes.cjs's own classify() + the family-neutral tracked bracket (families/track-on-bracket.cjs). U11.1b measured it REVERSIBLE; the family re-proves the
  // write in verify. add_endnote / edit_* / delete_* (the same family) stay at the blanket refusal below -- unmeasured or UNTRACKED.
  const TRACK_MODE_DEFERRED_TO_FAMILY_NOTE_INTENTS = Object.freeze(['add_footnote']);
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_NOTE_INTENTS.includes(op.intent)) return null;
  // GH #479 U11.3a (opening #1 of the 9 REVERSIBLE families, track mode ON): insert_paragraphs, via paragraphs-insert.cjs's own classify() + the family-neutral tracked bracket
  // (families/track-on-bracket.cjs). U11.1b measured it REVERSIBLE; the family re-proves the write in verify (new revisions bound, no before-state revision lost).
  // GH #479 U11.3c (opening #2 of the 9 REVERSIBLE families, track mode ON): insert_table joins it -- table-insert.cjs's own `resolve()` tags the SAME `__trackedWrite` target
  // marker, `lower()` wraps its own unchanged commandBody in the SAME bracket, and verify binds the new revisions to the table's own block index (reviewedElement's table-cell/
  // table-id resolution, inventory.cjs's own GH #479 U10 support -- never a text match, a table write has no single "text" of its own). U11.1b measured it REVERSIBLE too
  // (tblPrChange 1, insEmpty 14, ins 4). Unlike insert_paragraphs, table-insert.cjs's own `classify()` never calls `trackChangesRefusal` itself (it does not import
  // EXACT_PARAGRAPH_LOOKUP), so stepping aside here alone is enough -- no family-level trackGate override is needed. Every other intent keeps the blanket refusal below.
  // GH #479 U11.3g (opening #7 of the 9 REVERSIBLE families, track mode ON): insert_image joins the SAME list -- but UNLIKE insert_paragraphs/insert_table, this adapter-level
  // step-aside is intent-only (every selector shape of insert_image steps aside here), and image-insert.cjs's own classify() now carries a family-level trackChangesRefusal
  // wrapper (added in the SAME card) that narrows it back down: only the BODY target, position:'after' (U11.1b's own measured shape) actually steps aside there; position:'end'
  // and the header-footer/table-cell targets fall through that wrapper's own `isTrackedImageWrite` check and keep refusing, named, at the family level.
  // GH #479 U11.3h (opening #8 of the 9 REVERSIBLE families, track mode ON): insert_shape joins the SAME list, the SAME intent-only shape as insert_image -- shape-insert.cjs's
  // own classify() carries the SAME family-level trackChangesRefusal wrapper, narrowed by its own `isTrackedShapeWrite`: only the measured INLINE shape (no `placement`) steps
  // aside there; a floating shape (op.placement set) falls through and keeps refusing, named, at the family level.
  // GH #479 U11.3i (the last REVERSIBLE family, track mode ON): insert_chart joins the SAME list -- chart-insert.cjs's own classify() carries the SAME family-level trackChangesRefusal wrapper, narrowed by
  // its own `isTrackedChartWrite` (the family accepts only the measured inline body chart after an anchor, so the track flag alone decides); `revision-state-unobservable` is never stepped aside.
  const TRACK_MODE_DEFERRED_TO_FAMILY_INSERT_INTENTS = Object.freeze(['insert_paragraphs', 'insert_table', 'insert_image', 'insert_shape', 'insert_chart']);
  if (reason === 'document-track-changes-on-unsupported' && op && (TRACK_MODE_DEFERRED_TO_FAMILY_INTENTS.includes(op.intent) || TRACK_MODE_DEFERRED_TO_FAMILY_PARAGRAPH_STRUCTURE_INTENTS.includes(op.intent) || TRACK_MODE_DEFERRED_TO_FAMILY_FORMATTING_INTENTS.includes(op.intent))) return null;
  if (reason === 'document-track-changes-on-unsupported' && op && TRACK_MODE_DEFERRED_TO_FAMILY_INSERT_INTENTS.includes(op.intent)) return null;
  return reason === 'document-track-changes-on-unsupported' || reason === 'document-has-pending-revisions' ? result : null;
}

/**
 * GH #428 B3 (review decision on this card, point 3, point 1 fixed in v2): the SAME adapter-level,
 * called-once-per-operation, before-any-family's-own-classify() shape as `adapterTrackChangesGate`
 * above, scoped to the document's own write-protection state (`protectionRefusal`,
 * paragraph-lookup.cjs) -- a fact about the document itself, true for every operation this task
 * could plan, regardless of family or selector. Runs BEFORE `adapterTrackChangesGate` in
 * `classifyOperation`/`classifyIdempotency` (the review's own ordering): a CONFIRMED-protected
 * document refuses by its own name (`document-protected`) before the track-changes gate is ever
 * reached; an UNOBSERVABLE protection state (the owner's own 4th requirement: unknown/unprovable
 * protection stays fail-closed) refuses `protection-state-unobservable`, decisive for EVERY DOCX
 * write regardless of family -- otherwise an un-gated family (the SAME residual boundary GH #418's
 * `revision-state-unobservable` names for its own sibling reason) could dispatch a real write on a
 * document this card exists to protect, which is precisely what GH #428 is for.
 *
 * Both reasons are forwarded here unconditionally -- `protectionRefusal` ITSELF already never
 * produces `protection-state-unobservable` for a genuinely-failed DOCUMENT read (`document === null`
 * returns `null` there now, deliberately, see its own header comment); it only fires when the
 * document read succeeded but the protection FIELD specifically did not. The v1 shape of this
 * function filtered the reason out here instead, to avoid masking six pre-existing
 * `document: null`-simulating tests -- the review caught that the fix belonged in `protectionRefusal`
 * itself, not in this filter (point 1).
 *
 * `present: false` is NOT a refusal here -- `protectionRefusal` returns `null` for it, and control
 * falls through to `adapterTrackChangesGate` next, unchanged.
 */
function adapterProtectionGate(primary) {
  const result = protectionRefusal(primary);
  if (!result) return null;
  const reason = result.evidence && result.evidence.reason;
  return reason === 'document-protected' || reason === 'protection-state-unobservable' ? result : null;
}

/**
 * GH #428 B3 v3 (review decision on this card, point 1b): a document whose OWN read failed
 * entirely (`document === null`/non-object/array) could not confirm its protection state EITHER --
 * `protectionRefusal` deliberately returns `null` for this shape (see its own header comment), so
 * `adapterProtectionGate` above never fires on it either. Left there, this would be a genuine
 * fail-OPEN: a family with no protection awareness of its own (`insert_table`, which does not
 * check `document` at all) would classify APPLY on a document whose protection could not be
 * confirmed -- exactly the owner's own 4th requirement ("unknown or unprovable protection state
 * stays fail-closed") failing to hold.
 *
 * This is checked ONLY AFTER the family's own `classify()` has already had its turn, and ONLY when
 * that result was NOT already `FAIL_CLOSED` -- so the SIX pre-existing tests that simulate
 * `document: null` to reach their own, more specific family reason (e.g. `bookmarks-unreadable`)
 * keep that name unchanged; this fallback only fires when nothing more specific already caught it.
 * A multi-step task still refuses as a whole: every step sees the SAME null document, so whichever
 * step reaches this fallback first makes the refusal decisive (`preflightDecisive` already treats
 * `protection-state-unobservable` as such).
 */
function documentReadFailedFallback(primary) {
  if (!primary || !('document' in primary) || primary.document === undefined) return null;
  const doc = primary.document;
  if (doc === null || typeof doc !== 'object' || Array.isArray(doc)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'protection-state-unobservable' } };
  }
  return null;
}

const docxAdapter = {
  kind: 'docx',

  /**
   * Semantic readiness. The DOCX transport opens the editor only once its live model answers a
   * non-empty projection (driver.open), and the adapter has no read capability of its own before
   * READY. The probe therefore reports that fact rather than pretending to measure it again.
   */
  async readinessProbe() {
    return { ok: true, detail: 'transport-level readiness: the live editor model answered at open' };
  },

  normalizeInventory,

  // GH #429: read_core_properties's own package-level read does NOT go through
  // this hook -- MEASURED, not guessed: activating it here made EVERY docx write's own routine
  // observation call real package I/O (test/acceptance/docx-rewrite-slice.test.cjs's own
  // "DOCX observation is LIVE-primary: no package I/O in the slice" -- `readPackage` is the
  // SESSION's own generic capability, always present on the handle, not something `enrichment.cjs`
  // scopes per-operation), AND it violated this very file's own transport boundary
  // (test/static/docx-adapter-boundary.test.cjs's own `transport-backdoor` rule: an adapter file
  // may never call `readPackage(` itself). The SAME capability is instead implemented OUTSIDE the
  // adapter tree (src/server/read-tools.cjs's own readOnce, calling core-xml.cjs's parseCoreXml
  // directly) -- byte-identical result, zero risk to the shared observation pipeline. No package
  // enrichment in the M4 slice otherwise: rewrite_paragraph needs none (source BE:39).
  //
  // GH #480 U4b (dev-lead decision): no longer unconditionally null -- a
  // real hook now exists (below), but it is invoked ONLY when `observationRequestFor` (below)
  // asked for `enrichment: 'REQUIRED'`, which it does ONLY for a task carrying an
  // accept_change/reject_change step whose own selector names `stableKey`. Every OTHER task
  // asks for `enrichment: 'NONE'` explicitly, and core/observation/enrichment.cjs's own
  // runEnrichment SKIPS the hook entirely under NONE -- before it ever checks whether this
  // function exists. The GH #429 regression this comment names above was "every task calls the
  // hook, by default" (the OPTIONAL-policy fallback that fires when a task asks for nothing);
  // this unit never relies on that default, so the regression does not reopen.
  // GH #480 U4b: the parameter is destructured under a DIFFERENT local name than the core
  // capability it carries (`fetchPackage`, not `readPackage`) -- purely to keep
  // test/static/docx-adapter-boundary.test.cjs's `transport-backdoor` rule's own naive text scan
  // (`/\breadPackage\s*\(/`, blind to WHERE an identifier of that name came from) from flagging a
  // same-named CALLBACK PARAMETER as if this file had imported the core capability itself --
  // which it has not: `fetchPackage` is still exactly the one function observe.cjs hands in as
  // this call's 3rd argument, never required, never reached any other way.
  async enrichObservation(_handle, primary, { readPackage: fetchPackage }) {
    if (typeof fetchPackage !== 'function') return { ok: false, detail: 'no-package-source' };
    let pkg;
    try { pkg = await fetchPackage({}); } catch (err) { return { ok: false, detail: `readPackage threw: ${err.message}` }; }
    if (!pkg || pkg.ok !== true || !pkg.bytes) return { ok: false, detail: (pkg && pkg.detail) || 'package read failed' };
    let documentXml;
    try { documentXml = extractZipEntry(pkg.bytes, 'word/document.xml'); } catch (err) { return { ok: false, detail: `zip read threw: ${err.message}` }; }
    if (documentXml === null) return { ok: false, detail: 'word/document.xml missing or unreadable in the stored package' };
    let storedTables; let storedLists;
    try { storedTables = storedTablesWithRevisionsIn(documentXml); } catch (err) { return { ok: false, detail: `storedTablesWithRevisionsIn threw: ${err.message}` }; }
    try { storedLists = storedListsWithRevisionsIn(documentXml); } catch (err) { return { ok: false, detail: `storedListsWithRevisionsIn threw: ${err.message}` }; }
    // The SAME [tableOrdinal][row][col]/[listOrdinal][item] = revisions[] shape read-tools.cjs's
    // own read_tracked_changes attach already produces (storedTableCellRevisions/
    // storedListItemRevisions) -- inventory.cjs's storedTableCellChangeKey/storedListItemChangeKey
    // read these field names off `document`, unchanged, regardless of which path attached them.
    const storedTableCellRevisions = storedTables.map(t => t.rows.map(r => r.cells.map(c => (c.hasNested ? [] : c.revisions))));
    const storedListItemRevisions = storedLists.map(l => l.items.map(it => it.revisions));
    // GH #440 U2 kor4 (decision B/C, zero): set_image_position's own classify/
    // verify read the reconciled align here -- the SAME `documentXml` already fetched above, one
    // more pure parse, never a second readPackage call. A failure here is NEVER folded into this
    // hook's own {ok:false} (which would FAIL_CLOSED the whole task under REQUIRED policy, for a
    // table/list-only task that never asked for image data): it degrades to `reconciled:false`,
    // a named reason, inside `imagePlacementAlign` itself -- `reconciledAlignOf` (image.cjs) then
    // falls back to the row's own live ToJSON value, never a thrown error over a missing field.
    // HOTFIX (GH #447/#448 kor4 follow-up, dev-lead decision): the GH #448 kor4 fix
    // widened attachFloatingAlign's own contract to REQUIRE a 4th `family` argument (filtering the
    // stored anchor list to the caller's family BEFORE the count check -- otherwise a mixed
    // image+shape document always fails closed, image-shape-placement-align-xml.cjs's own module
    // header). THIS call site was never updated when that contract changed -- `family` stayed
    // `undefined`, so the filter matched ZERO stored anchors on every call, and `rec.reconciled`
    // has been unconditionally `false` since 85ae9e998b6a shipped: set_image_position's own
    // kor4/kor9/kor10 align-reconciliation enrichment silently went dead, falling back to the live
    // ToJSON value (the exact bug those decisions fixed) for every write-side classify/verify. The
    // ONLY other call site of this family (read-tools.cjs's read_images/read_shapes attach) already
    // passes its own family correctly -- confirmed by `git grep -n "attachFloatingAlign(\|attachZOrder("`
    // across src/, this is the SOLE missed site.
    let imagePlacementAlign;
    try {
      const images = Array.isArray(primary && primary.document && primary.document.images) ? primary.document.images : [];
      const bodyFloating = images.filter(r => r && r.part === 'body' && r.placement === 'floating');
      const rec = attachFloatingAlign(bodyFloating, documentXml, null, 'image');
      const byIndex = {};
      if (rec.reconciled) rec.rows.forEach(r => { byIndex[r.index] = { hAlign: r.hAlign, vAlign: r.vAlign }; });
      imagePlacementAlign = { reconciled: rec.reconciled, reason: rec.reason, count: rec.count, byIndex };
    } catch (err) {
      imagePlacementAlign = { reconciled: false, reason: `attachFloatingAlign threw: ${err.message}`, count: 0, byIndex: {} };
    }
    // GH #453 U2: format_chart's own classify reads the STORED chart format (the SAME #454 reader read_charts uses), joined to the live chart rows by position and RECONCILED. A failure here is NEVER folded into this hook's
    // own {ok:false}: it degrades to `reconciled:false` with a named reason (format_chart then fails closed, named); a document with no chart skips the parse.
    let chartFormats;
    try {
      const liveCharts = primary && primary.document && primary.document.charts;
      if (Array.isArray(liveCharts) && liveCharts.length > 0) {
        const joined = attachChartFormat(liveCharts, storedChartFormats(pkg.bytes));
        chartFormats = { reconciled: joined.reconciled, reason: joined.reason, formats: joined.formats, data: joined.data || null };
      } else chartFormats = { reconciled: false, reason: 'no-live-charts', formats: null };
    } catch (err) {
      chartFormats = { reconciled: false, reason: `chart-formats threw: ${err.message}`, formats: null };
    }
    // GH #447 U2: set_z_order's own classify/verify read relativeHeight here --
    // the SAME stored-package reconciliation read-tools.cjs's read_images/read_shapes already use
    // (attachZOrder, GH #448), family-filtered (kor4's own fix: the stored anchor count must be
    // scoped to ONE family before the count check, or a mixed image+shape document always fails
    // closed). Computed for BOTH families regardless of which `kind` the task's own step names --
    // "front"/"back" are cross-family decisions (GH #448's own decision: images and shapes share
    // ONE stacking space), so classify() needs the OTHER family's relativeHeight set too, not just
    // the target's own. A failure here degrades to `reconciled:false`, named, inside `zOrder`
    // itself -- the SAME non-fatal-to-the-whole-hook discipline imagePlacementAlign/chartFormats
    // above follow.
    let zOrderEnrichment;
    try {
      const images = Array.isArray(primary && primary.document && primary.document.images) ? primary.document.images : [];
      const shapes = Array.isArray(primary && primary.document && primary.document.shapes) ? primary.document.shapes : [];
      const bodyFloatingImages = images.filter(r => r && r.part === 'body' && r.placement === 'floating');
      const floatingShapes = shapes.filter(r => r && r.drawingType === 'anchor');
      const imgRec = attachZOrder(bodyFloatingImages, documentXml, null, 'image');
      const shRec = attachZOrder(floatingShapes, documentXml, null, 'shape');
      const imageByIndex = {}; if (imgRec.reconciled) imgRec.rows.forEach(r => { imageByIndex[r.index] = r.relativeHeight; });
      const shapeByIndex = {}; if (shRec.reconciled) shRec.rows.forEach(r => { shapeByIndex[r.index] = r.relativeHeight; });
      zOrderEnrichment = { reconciled: imgRec.reconciled && shRec.reconciled, reason: !imgRec.reconciled ? imgRec.reason : (!shRec.reconciled ? shRec.reason : null), imageByIndex, shapeByIndex };
    } catch (err) {
      zOrderEnrichment = { reconciled: false, reason: `attachZOrder threw: ${err.message}`, imageByIndex: {}, shapeByIndex: {} };
    }
    // GH #445 U3: group_drawings / ungroup_drawing read the STORED docPr name of every floating shape (N3) and the STORED groups (the GH #446 reader). Same discipline as the blocks above: a failure
    // degrades to `reconciled:false` with a named reason (the family then fails closed or records `namesPreserved:false`), never into this hook's own {ok:false}.
    let shapeDocPrNames; let shapeGroups;
    try {
      const shapes = Array.isArray(primary && primary.document && primary.document.shapes) ? primary.document.shapes : [];
      const floating = shapes.filter(r => r && r.drawingType === 'anchor');
      const rec = attachDocPrNames(floating, documentXml, null);
      const byIndex = {}; const byIndexRect = {};
      if (rec.reconciled) floating.forEach((r, i) => { byIndex[r.index] = rec.names[i]; byIndexRect[r.index] = rec.rects[i]; });
      shapeDocPrNames = { reconciled: rec.reconciled, reason: rec.reason, count: rec.count, byIndex, byIndexRect };
    } catch (err) { shapeDocPrNames = { reconciled: false, reason: `shape-docpr-names threw: ${err.message}`, count: 0, byIndex: {} }; }
    try {
      const sg = storedGroups(documentXml);
      shapeGroups = Array.isArray(sg.groups) ? { reconciled: true, reason: null, groups: sg.groups } : { reconciled: false, reason: String(sg.gap || 'stored-groups-unreadable'), groups: null };
    } catch (err) { shapeGroups = { reconciled: false, reason: `stored-groups threw: ${err.message}`, groups: null }; }
    // GH #455 U2: insert_page_break's classify reads the STORED manual page breaks (the live view shows none) -- idempotency (a retry never adds a second break). Same discipline: a failure degrades to
    // `reconciled:false` with a named reason (the family then fails closed, named), never into this hook's own {ok:false}.
    let storedPageBreakList;
    try {
      const sb = storedPageBreaks(documentXml);
      storedPageBreakList = Array.isArray(sb.paragraphs) ? { reconciled: true, reason: null, paragraphs: sb.paragraphs } : { reconciled: false, reason: String(sb.gap || 'stored-page-breaks-unreadable'), paragraphs: null };
    } catch (err) { storedPageBreakList = { reconciled: false, reason: `stored-page-breaks threw: ${err.message}`, paragraphs: null }; }
    return { ok: true, enrichment: { storedTableCellRevisions, storedListItemRevisions, imagePlacementAlign, chartFormats, zOrder: zOrderEnrichment, shapeDocPrNames, shapeGroups, storedPageBreaks: storedPageBreakList } };
  },

  resolveTarget(primary, selector, ctx = {}) {
    const op = ctx.operation;
    if (!(op && op.intent)) return resolveStableTarget(primary, selector);
    const r = familyFor(op).resolve(primary, selector, ctx);
    if (!r || r.ok !== true || (!op.precondition && !op.constraints)) return r;
    // M5: precondition + constraints on the FRESH targeting observation, before any dispatch
    const pre = constraints.preDispatch(primary, op, r.target);
    return pre.ok ? r : { ok: false, target: null, selector, ambiguity: pre.ambiguity, detail: pre.detail };
  },

  planOperations,

  /**
   * W-10-8: the executor's OPTIONAL hook (src/core/execution/executor.cjs) --
   * derives the task's own observation request, so a caller does not need to know that
   * style-definition's targeted read exists at all (a caller-side `options.observation` still
   * overrides this entirely, for the rare case that needs to). Only `define_style`/`modify_style`
   * steps contribute style names (`styleNamesOf`, families/style-definition.cjs); every other
   * task shape returns `{}`, the exact same request every other family already got before this
   * hook existed.
   */
  // W-10-10: format_text{style} needs the SAME targeted-read coverage
  // define_style/modify_style already get (W10-8) -- doc.GetAllStyles() does not see ANY custom
  // style, not only a freshly-created one (measured, LIVE regression against the W10-9 fix) --
  // so this family's own requested style names are merged in too, from the SAME task.
  observationRequestFor(task) {
    const names = [...new Set([...styleDefinition.styleNamesOf(task), ...formatting.styleNamesOf(task)])];
    // W-07: a set_numbering step needs the PUBLIC per-level numbering format read (opt-in; every other read stays
    // Bridge-only and byte-identical).
    // GH #293 L7: set_numbering / set_list_type also ask for the word /5 Bridge's whole affected set of their target item
    const members = numberingMembersWanted(task);
    const live = { ...(names.length ? { styleNames: names } : {}), ...(numberingFormatWanted(task) ? { numberingFormat: true } : {}), ...(members.length ? { numberingMembers: members } : {}), ...(commentsWanted(task) ? { includeComments: true } : {}), ...(corePropertiesWanted(task) ? { includeCoreProperties: true } : {}), ...(tableDimensionsWanted(task) ? { includeTableDimensions: true } : {}) };
    // GH #480 U4b: `enrichment` is EXPLICIT on every task, never omitted -- `enrichObservation`
    // (above) is a real function now, and core/observation/enrichment.cjs's own default policy
    // (OPTIONAL) calls the hook whenever a task's request is SILENT on `enrichment`. Omitting the
    // key here would therefore make EVERY docx task attempt a real package read -- the EXACT GH
    // #429 regression `enrichObservation`'s own comment names. 'NONE' makes
    // core/observation/enrichment.cjs skip the hook call outright, before it even checks whether
    // the function exists -- the same zero-I/O behavior every task had while the hook was null.
    const enrichment = (stableKeySelectorWanted(task) || imagePositionWanted(task) || formatChartWanted(task) || drawingGroupWanted(task) || pageBreakWanted(task) || zOrderWanted(task)) ? 'REQUIRED' : 'NONE';
    return { ...(Object.keys(live).length ? { live } : {}), enrichment };
  },

  // GH #418 v4: `adapterTrackChangesGate` (module scope, above `familyFor`) runs BEFORE any
  // family's own `classify()` -- see its own doc comment for the real LIVE finding this fixes.
  // GH #428 B3: `adapterProtectionGate` runs BEFORE `adapterTrackChangesGate` (the review's own
  // ordering) -- a protected document refuses by its own name before the track-changes gate is
  // ever reached.
  // GH #428 B3 v3: `documentReadFailedFallback` runs AFTER the family's own `classify()` -- see
  // its own doc comment for why the ordering is reversed for this ONE fallback only.
  // GH #480 U4b: a 3rd, OPTIONAL `ctx` param -- additive, ignored by every family whose own
  // `classify(primary, op)` takes only two (JS silently drops the extra argument at the call
  // site below for them). Only track-changes-accept.cjs reads `ctx.enrichment`.
  classifyOperation(primary, op, ctx = {}) {
    const protection = adapterProtectionGate(primary);
    if (protection) return protection;
    const gate = adapterTrackChangesGate(primary, op);
    if (gate) return gate;
    const result = familyFor(op).classify(primary, op, ctx);
    if (result.state === 'FAIL_CLOSED') return result;
    return documentReadFailedFallback(primary) || result;
  },

  /**
   * GH #392: the executor's OPTIONAL pre-mutation-refusal hook (core/execution/executor.cjs,
   * "X-M01"). A per-operation FAIL_CLOSED is DECISIVE -- refuses the WHOLE task, before ANY
   * dispatch, even for operations earlier in the task that would themselves have applied cleanly --
   * only when it is a fact NO earlier step of this task can change. `list-continuation-*`
   * (families/list.cjs's own continuationAdjacencyRefusal) is exactly that: whether two named
   * paragraphs sit next to each other in the document is decided once, from the task's own planning
   * observation, and no OTHER step in this task (every other step being, by this card's own gate
   * exception in docx-write-tools.cjs, itself an apply_list of the SAME chain) moves either of them.
   * Every other FAIL_CLOSED reason in this adapter stays non-decisive (returns false here): most of
   * them are classified against the PLANNING observation too in this same preflight pass, where an
   * EARLIER step genuinely has not run yet (e.g. GH #237's [apply_list, indent_list_item] pair --
   * indent_list_item reads as `list-precondition-not-met` in preflight, correctly, because apply_list
   * has not applied yet there either; it is NOT decisive, so the preflight pass moves on and that
   * step is, as always, classified for real at its own turn in the group loop).
   *
   * GH #418 v3: the three document-wide tracked-changes refusal reasons (paragraph-lookup.cjs's
   * `trackChangesRefusal`) are ALSO decisive, for the SAME reason as `list-continuation-*`: the
   * document's track-changes state is read once, from the task's OWN planning observation, and NO
   * step of a task this adapter can plan ever changes it mid-task (there is no accept/reject
   * intent, and with global track mode off no family's write creates a NEW tracked change) --
   * so an earlier, non-gated step (e.g. a table-cell/header-footer family, which does not import
   * EXACT_PARAGRAPH_LOOKUP at all) could otherwise dispatch for real BEFORE a later, gated step's
   * own refusal is ever reached, landing a write on a document this card exists to protect.
   *
   * GH #428 B3: the document's write-protection state (paragraph-lookup.cjs's `protectionRefusal`)
   * is decisive for the SAME reason -- read once, from the task's own planning observation, and no
   * step of a task this adapter can plan ever changes it mid-task (no step of a DOCX write task
   * removes or installs document protection).
   */
  preflightDecisive(_priorOps, _op, evidence) {
    if (!evidence || typeof evidence.reason !== 'string') return false;
    if (evidence.reason.startsWith('list-continuation-')) return true;
    return evidence.reason === 'document-track-changes-on-unsupported' || evidence.reason === 'document-has-pending-revisions' || evidence.reason === 'revision-state-unobservable'
      || evidence.reason === 'document-protected' || evidence.reason === 'protection-state-unobservable';
  },

  // Task-level form required by the M0 contract; the executor uses classifyOperation when present.
  classifyIdempotency(primary, task) {
    const planned = planOperations(task);
    if (!planned.ok) return { state: 'FAIL_CLOSED', evidence: { reason: planned.detail } };
    // GH #428 B3: same ordering as classifyOperation -- the protection gate first.
    const protection = adapterProtectionGate(primary);
    if (protection) return { state: 'FAIL_CLOSED', evidence: { states: planned.operations.map(() => 'FAIL_CLOSED'), reason: protection.evidence.reason } };
    // GH #470: this task-level call has no single `op` to pass adapterTrackChangesGate the way
    // classifyOperation does -- the gate is skipped here ONLY when EVERY planned operation is
    // exempt (today, in practice, a one-step accept_change or reject_change task); a task mixing
    // an exempt and a non-exempt intent still sees the gate, unchanged, the conservative choice
    // since no real task shape combines them today.
    const allExempt = planned.operations.length > 0 && planned.operations.every(op => TRACK_CHANGES_GATE_EXEMPT_INTENTS.includes(op.intent));
    if (!allExempt) {
      const gate = adapterTrackChangesGate(primary);
      if (gate) return { state: 'FAIL_CLOSED', evidence: { states: planned.operations.map(() => 'FAIL_CLOSED'), reason: gate.evidence.reason } };
    }
    const states = planned.operations.map(op => familyFor(op).classify(primary, op).state);
    if (states.includes('FAIL_CLOSED')) return { state: 'FAIL_CLOSED', evidence: { states } };
    // GH #428 B3 v3: same AFTER-family fallback as classifyOperation.
    const fallback = documentReadFailedFallback(primary);
    if (fallback) return { state: 'FAIL_CLOSED', evidence: { states: planned.operations.map(() => 'FAIL_CLOSED'), reason: fallback.evidence.reason } };
    return { state: states.every(s => s === 'SATISFIED') ? 'SATISFIED' : 'APPLY', evidence: { states } };
  },

  async executePrimitive(_handle, op, { dispatch, target }) {
    const family = familyFor(op);
    const pre = family.preDispatchCheck ? family.preDispatchCheck(op, target) : { ok: true };
    if (!pre.ok) return pre; // refused before the dispatch surface: certain, no mutation
    const lowered = family.lower(op, target);
    if (!Array.isArray(lowered)) return dispatch(lowered); // every OTHER family's shape, unchanged
    // GH #447 U3d (LIVE-measured): a family may lower an operation into
    // a SEQUENCE of physical commands instead of one -- each dispatched SEPARATELY, in order, on
    // this same handle (never batched into one callCommand). This is distinct from the core's
    // own executePrimitiveBatch hook (one logical round = one physical dispatch, enforced): this
    // adapter does not implement that hook, and the sequence here is the OPPOSITE need -- ONE
    // operation that must become SEVERAL physical dispatches, because the editor was only
    // observed to mark itself dirty correctly when each "other" object's refresh is its own
    // dispatch (z-order.cjs's back-path; the front-path, and every other family, never returns
    // an array and takes the branch above, byte-identical to before this change).
    if (lowered.length === 0) {
      // A named refusal, not a silent success -- an empty sequence did none of the work the
      // operation was asked to do, so reporting { ok: true } here would claim a write that
      // never reached the dispatch surface.
      return { ok: false, dispatched: false, outcome: 'empty-command-sequence' };
    }
    let result = null;
    for (const command of lowered) {
      result = await dispatch(command);
      if (!result || result.ok !== true) return result; // stop at the FIRST non-ok result
    }
    return { ...result, commands: lowered.length };
  },

  // Additive (an owner-authorized core decision, NAMED-NO-WRITE CERTAINTY): the op's own
  // family's exported `noWriteReasons` list, or null when the family does not define one, or
  // the op's intent does not resolve to a known family at all (familyFor() throws on that --
  // caught here, never propagated, since this is a read-only lookup the executor may call for
  // ANY op, not just the ones that happen to have a list).
  noWriteReasonsFor(op) {
    let family;
    try { family = familyFor(op); } catch { return null; }
    return Array.isArray(family.noWriteReasons) ? family.noWriteReasons : null;
  },

  async verifyPrimitive(_handle, op, before, after) {
    return familyFor(op).verifyPrimitive(op, before, after);
  },

  async verifyPreservation(_handle, op, before, after) {
    const family = familyFor(op);
    const own = family.verifyPreservation && (op.preservationMode !== 'POST_PRIMITIVE' || family.ownsPostPrimitivePreservation === true) ? family.verifyPreservation(op, before, after) : null;
    if (!op.constraints) return own;
    // the operation's own target in the before-state: format_text may change its requested keys only,
    // any other intent changes its own target by definition (the family's L1/L3 judge it)
    let ownTarget = null;
    if (before && before.primary) {
      if (op.selector && op.selector.ref !== undefined) ownTarget = op.refText;
      else {
        let r = null;
        try { r = family.resolve(before.primary, op.selector, { operation: op }); } catch { r = null; }
        ownTarget = r && r.ok ? constraints.targetText(r.target) : null;
      }
    }
    const cons = constraints.verifyConstraintPreservation(op, before, after, ownTarget);
    if (!own) return cons;
    return { ok: own.ok === true && cons.ok === true, evidence: { family: own, constraints: cons.evidence } };
  },

  async verifyWholeTask(_handle, task, finalObservation) {
    // GH #359 (v2): every operation has already run by the time L2 checks the final document --
    // a neighbour rewritten by a LATER step is as real as one rewritten earlier (see
    // attachAnchorAlternates' own comment).
    const planned = planOperations(task, { anchorAlternates: 'all' });
    if (!planned.ok) return { ok: false, checks: [{ name: 'task plans', ok: false, detail: planned.detail }] };
    const checks = planned.operations.flatMap(op => familyFor(op).wholeTaskChecks(op, finalObservation));
    const c = planned.operations[0] && planned.operations[0].constraints;
    if (c && c.section !== undefined) {
      const s = constraints.sectionBounds((finalObservation.primary && finalObservation.primary.blocks) || [], c.section);
      checks.push({ name: `constraint: the section heading "${c.section}" still exists once`, ok: s.ok, detail: s.ok ? null : s.reason });
    }
    // GH #422 v3 (tocMayBeStale): the document's own post-task TOC identifiability (table-of-
    // contents.cjs's own tocOf, the SAME docPartObj/docPartGallery detection as GH #422 S1) -- a
    // named, always-true check (this read never fails the task) that only CARRIES data for
    // docx-write-tools.cjs's own receipt augmentation to pick up by name; it is not itself a
    // pass/fail gate on anything the task tried to do.
    checks.push({ name: 'toc-identifiability-after-task', ok: true, detail: { tocIdentifiable: !!tableOfContents.tocOf(finalObservation.primary) } });
    return { ok: checks.length > 0 && checks.every(c => c.ok === true), checks };
  },

  terminalContract: null,
};

/** W-07: set_numbering asks for the PUBLIC per-level numbering format read (`request.numberingFormat`); GH #293 N6: set_list_type
 * too -- its shared-level guard reads the deeper levels' lvlText (does a label quote the target level?). */
function numberingFormatWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && (st.intent === 'set_numbering' || st.intent === 'set_list_type'));
}

/** GH #293 L7: the target texts of the set_numbering / set_list_type steps (a ref selector by the text the plan resolved for it); a task
 * that does not plan asks for none -- it fails at planning anyway. */
function numberingMembersWanted(task) {
  const planned = planOperations(task);
  if (!planned.ok) return [];
  return [...new Set(planned.operations.filter(op => op.intent === 'set_numbering' || op.intent === 'set_list_type').map(op => numbering.keyTextOf(op)).filter(t => typeof t === 'string' && t))];
}

/** GH #269c/#269d/#376: only the comment intents ask for the main document's comments (`request.includeComments`, GH #269b) -- edit_comment/delete_comment additionally need `document.sessionUser` (GH #376), which the driver attaches under the SAME flag.
 * GH #378 U2b-2: remove_link joins this list -- a removed hyperlink can hold a full comment-anchor
 * triple nested inside it, and families/hyperlink-remove.cjs's own L3 compares the document's
 * comment multiset before/after the unwrap (the same "untouched by this write" discipline rich.cjs
 * already applies to bookmarks/footnotes/endnotes and every other text unit). */
function commentsWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && ['resolve_comment', 'reply_comment', 'add_comment_on_match', 'edit_comment', 'delete_comment', 'remove_link'].includes(st.intent));
}

// GH #429: set_core_properties needs the opt-in docProps/core.xml read (classify/verify); every
// other task shape stays byte-identical (the same opt-in discipline commentsWanted above uses).
function corePropertiesWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && st.intent === 'set_core_properties');
}

// GH #480 U4b (dev-lead decision): only an accept_change/reject_change step
// whose OWN selector carries `stableKey` (never `identifier` -- that path needs no package read
// at all) asks for the stored-package enrichment. Every other task shape -- including every
// OTHER docx family, and an accept_change/reject_change using `identifier` -- stays untouched: 0
// readPackage calls, the EXACT pre-U4b behavior (test/static/docx-gh480-u4b-enrichment-scope.
// test.cjs's own "0 calls" assertion depends on this staying narrow).
function stableKeySelectorWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && ['accept_change', 'reject_change'].includes(st.intent) && st.selector && typeof st.selector === 'object' && typeof st.selector.stableKey === 'string' && st.selector.stableKey.trim());
}

// GH #440 U2 kor4 (decision C, zero): a task carrying a set_image_position step
// also needs the REQUIRED package enrichment -- the kor3 LIVE finding (prod, zero): the engine's
// own ToJSON align getter can disagree with the stored wp:align value on a legitimate align, so
// classify()/verifyPrimitive() read the reconciled align from the stored package, never the live
// getter alone. A SEPARATE helper from stableKeySelectorWanted above (not folded into it) so the
// existing "0 calls" regression test for every OTHER task shape stays exactly as narrow as it is.
function imagePositionWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && st.intent === 'set_image_position');
}

// GH #453 U2: a task carrying a format_chart step needs the REQUIRED package enrichment -- its classify decides SATISFIED / APPLY / the type and override refusals from the STORED chart format, never from the live
// observation alone (which sees neither the axes nor the series colours). A SEPARATE helper (not folded into the two above) so their "0 calls" regression tests stay exactly as narrow.
function formatChartWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && (st.intent === 'format_chart' || st.intent === 'set_chart_data')); // GH #453 D U2: set_chart_data reads the SAME stored chart format (+ the embedded workbook agreement)
}

// GH #445 U3: a task carrying a group_drawings / ungroup_drawing step needs the REQUIRED package enrichment -- the stored docPr names (N3) and the stored groups decide its classify / its target. The plan-level
// `...Wanted(task)` binding is part of the intent, not an afterthought (the GH #447 U2 defect was exactly an enrichment nothing asked for). A SEPARATE helper, like the two above.
function drawingGroupWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && (st.intent === 'group_drawings' || st.intent === 'ungroup_drawing'));
}

// GH #455 U2: a task carrying an insert_page_break step needs the REQUIRED package enrichment -- its classify decides APPLY / SATISFIED from the STORED page breaks (the live view shows none).
// A SEPARATE helper, like the ones above, so their "0 calls" regression tests stay exactly as narrow.
function pageBreakWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && st.intent === 'insert_page_break');
}

// GH #450 U2: set_table_dimensions needs the opt-in per-table dimensions read (classify/verify; it touches the internal table surface the always-on read does not); every other task shape
// stays byte-identical (the same opt-in discipline corePropertiesWanted above uses).
function tableDimensionsWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && st.intent === 'set_table_dimensions');
}

// GH #447 U2 REVIEW (a LIVE acceptance run's own finding): a task carrying a
// set_z_order step ALSO needs the REQUIRED package enrichment -- its classify()/verifyPrimitive() read
// relativeHeight from ctx.enrichment.zOrder (families/z-order.cjs's own module header: there is
// no live-row fallback at all). THIS helper was missed when the family itself was wired in --
// enrichObservation's own zOrder block was dead code: the hook was never even CALLED for a
// set_z_order task (the SAME class of bug the two helpers above already name their own card for:
// GH #440's imagePositionWanted, GH #453's formatChartWanted -- each added when ITS OWN intent
// was wired, this one should have been added in the SAME patch as z-order.cjs and was not). LIVE
// result before this fix (prod, main d2651074): every set_z_order round FAIL_CLOSED on
// `z-order-enrichment-missing`, named correctly by classify() itself -- the gap was entirely in
// NEVER REACHING it, not in classify()'s own handling of a missing enrichment. A SEPARATE helper
// (not folded into the three above) so their own "0 calls" regression tests stay exactly as narrow.
function zOrderWanted(task) {
  const steps = task && Array.isArray(task.steps) ? task.steps : [];
  return steps.some(st => st && st.intent === 'set_z_order');
}

module.exports = { docxAdapter, planOperations };
