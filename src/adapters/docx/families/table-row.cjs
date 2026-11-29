'use strict';

const { isExemptTable, withPendingRevisionPreservation, pendingRevisionTargetGate, tableHostsOf } = require('./doc-level-revision-exemption.cjs');

const { norm, textUnits } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');
const { tableReadWithVerticalMerges, cellSelector, cellPositionSelector, scopeOf, CELL_KEYS } = require('./table.cjs');
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets } = require('./track-on-bracket.cjs');

/**
 * DOCX `table-row` family (M4 Wave 4b): insert_table_row_before, insert_table_row_after,
 * delete_table_row -- all P1, PRIMITIVE_INTEGRAL (owner brief W4b, owner channel, 29 points).
 *
 * Source oracle (joskapista44/euro-mcp f8c6d6cf, read-only; audit: tracker #ref):
 *   planner     docx-agent-planner.cjs:59 (terminalRowCount required; delete: terminalTableAnchor)
 *   target      docx-agent-preflight.cjs:66-73 (a GLOBAL cell text across every table)
 *   lower       docx-session-tables.cjs nativeMutation (callCommand Search + Select, then
 *               frame.evaluate selectCell + addRowAbove / addRowBelow / remRow -- the backdoor)
 *   L1          docx-tables.cjs:214-525 (rows +-1, the inserted row's cell count, every original row
 *               at its shifted place, the deleted target's text absent)
 *   retry       docx-agent-idempotency.cjs:118-125 (row count == terminalRowCount; delete: the
 *               surviving terminalTableAnchor table)
 *   L2          docx-agent-whole-verify.cjs:71
 *
 * Measured live (test/live/docx-row-probe*.live.cjs, 2026-09-24):
 *   - public ApiTable.AddRow(cell, isBefore) inside callCommand puts ONE row directly before/after
 *     the target row -- first, middle and last row alike; the new row has the target row's cell
 *     count, empty cells (one empty paragraph). RemoveRow(cell) removes exactly the target row, and
 *     RETURNS false even then: the callback value is never evidence, the fresh read is (probe 3);
 *   - a ragged table (public Split) and a colspan row keep their shape; the new row takes the
 *     target row's shape (probe 3);
 *   - a VERTICAL merge: deleting the row that carries its top removed the merged content (probe 3);
 *     an insert inside the span EXTENDED the merge; the projection renders rowspan and omits the
 *     continuation cell (probe 4) -> a table with a vertical merge was refused before dispatch.
 *     M5 (owner decision after Talk 28963, #ref; the SOURCE inserts a row outside a vertical merge
 *     correctly, run m5-srcdiff ...dce796): on such a table a row INSERT is supported when the fresh
 *     reconciled grid (table.cjs tableReadWithVerticalMerges) shows that the new row's boundary cuts NO
 *     vertical merge in ANY column AND the target row is outside every merge (a row copied from inside
 *     or at the edge of a merge could extend it -- NOT_MEASURED, so refused); an unreconciled grid ->
 *     refused. A DELETE is refused ONLY when the deleted row falls INSIDE a vertical merge's span
 *     (FAIL_CLOSED_UNSUPPORTED_SHAPE:row-delete-inside-a-vertical-merge, W06-3 -- narrowed
 *     from the earlier per-table blanket: an unrelated row's delete elsewhere in the SAME table is
 *     clean, LIVE-measured); a row inside the span is refused because the TOP row's own
 *     delete is measured destructive (the merged content disappears, (a)) -- the BOTTOM
 *     row's delete measured clean on one two-row merge (b)) is NOT widened into a narrower
 *     allow-rule here (n=1, not generalized);
 *   - an inserted row does NOT inherit the target row's text properties (bold 14 pt target ->
 *     plain 11 pt new row, probe 4): the contract claims the new row's SHAPE and emptiness only.
 *
 * Contract (owner brief W4b points 2, 4-9, 17-19):
 *   identity     TABLE identity + CELL identity (the W4a `cellSelector`: { tableCell: { text,
 *                tableAnchor } }, { text }, or the source's combined form). The source's
 *                `terminalTableAnchor` is accepted as the table anchor.
 *   terminal     `terminalRowCount` (the target table's row count after THIS operation) is carried
 *                by the operation, as the source requires; delete REQUIRES a table anchor (the
 *                surviving identity: it may not sit in the deleted row).
 *   task         two or more row operations in one task must each carry a table anchor; the
 *                operations with the same anchor are one GROUP, and the group's LAST terminal row
 *                count is the final projected state (successor-aware L2, W2.1 principle).
 *   insert       SATISFIED only when the target is present, the declared-side neighbour is an
 *                empty row of the target row's shape, and the row count is the operation's (or,
 *                with later group operations, the group's final) terminal count.
 *   delete       SATISFIED only when the target is absent from the anchor table and its row count
 *                is terminal -- never from a receipt. A count that is both this operation's start
 *                and the group's final is decided by the claims: this operation's holds ->
 *                SATISFIED; every LATER group operation's holds but not this one's -> FAIL_CLOSED;
 *                else it is the start -> APPLY.
 *   L1           rows +-1; the new row directly on the declared side, empty, of the target shape;
 *                every original row's texts in ORDER at its shifted place; delete: the target gone.
 *   L3           every preserved row's cells (text, paragraphs, content shape, first-paragraph
 *                properties) and HTML spans; every other table unchanged; the text units outside
 *                the tables unchanged in order.
 */

/** GH #479 U11.3b: the ONE intent of this family opened under track mode ON (U11.1b measured it REVERSIBLE); before / delete are not. */
const TRACKED_INTENTS = Object.freeze(['insert_table_row_after']);
const INTENTS = Object.freeze({
  insert_table_row_before: { action: 'add', before: true },
  insert_table_row_after: { action: 'add', before: false },
  delete_table_row: { action: 'remove', before: null },
});

/**
 * GH #434 (owner decision A): delete_table_row ALSO accepts the position-addressed selector --
 * { tableCell: { tableAnchor, row, column, currentText } } -- "a sor a cella sora": the cell names
 * the ROW to delete, with the SAME currentText precondition replace_table_cell's own position mode
 * uses (named fail-closed on a mismatch, which also catches a shifted table transparently). NOT
 * supported by insert_table_row_before/after (the card's own scope -- "HASZNALJA: replace_table_cell
 * ES delete_table_row" -- an insert names WHERE via the existing text-mode selector unchanged;
 * it gains the SEPARATE `cellTexts` field instead, below).
 */
function planPosition(step, index, kind, pos) {
  if (kind.action !== 'remove') return { ok: false, detail: `step ${index}: a position-addressed selector ({ tableCell: { tableAnchor, row, column, currentText } }) is only supported by delete_table_row` };
  if (step.terminalTableAnchor !== undefined && typeof step.terminalTableAnchor === 'string' && norm(step.terminalTableAnchor) !== pos.tableAnchor) {
    return { ok: false, detail: `step ${index}: tableCell.tableAnchor and terminalTableAnchor name different cells` };
  }
  if (!Number.isInteger(step.terminalRowCount) || step.terminalRowCount < 1) return { ok: false, detail: `step ${index}: ${step.intent} requires terminalRowCount, the target table's row count after this operation` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector: step.selector, mode: 'position',
      tableAnchor: pos.tableAnchor, row: pos.row, column: pos.column, currentText: pos.currentText,
      terminalRowCount: step.terminalRowCount, preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

/** GH #434 (owner decision A): insert_table_row_before/after's optional `cellTexts` -- an array of
 * strings matching the new row's own width (checked at classify time, once the width is known from
 * a fresh read; `plan()` is pure and validates SHAPE only). A blank entry ('' or omitted beyond the
 * array) keeps today's blank-cell shape -- this is purely additive, never required. */
function cellTextsProblem(step, kind) {
  if (step.cellTexts === undefined) return null;
  if (kind.action !== 'add') return `cellTexts is only supported by insert_table_row_before / insert_table_row_after`;
  if (!Array.isArray(step.cellTexts) || !step.cellTexts.every(x => typeof x === 'string' && !/[\t\r\n]/.test(x))) return `cellTexts must be an array of strings, none containing a tab or line break`;
  return null;
}

function plan(step, index) {
  const kind = INTENTS[step.intent];
  if (!kind) return { ok: false, detail: `step ${index}: ${step.intent} is not a table-row intent` };
  const posSel = cellPositionSelector(step.selector);
  if (posSel) return planPosition(step, index, kind, posSel);
  const ctProblem = cellTextsProblem(step, kind);
  if (ctProblem) return { ok: false, detail: `step ${index}: ${ctProblem}` };
  const sel = cellSelector(step.selector);
  if (!sel || !norm(sel.text)) return { ok: false, detail: `step ${index}: a ${step.intent} selector is { text }, { tableCell: { text [, tableAnchor] } } or the combined form with the same non-empty text` };
  if (step.terminalTableAnchor !== undefined && typeof step.terminalTableAnchor !== 'string') return { ok: false, detail: `step ${index}: terminalTableAnchor must be a string` };
  const fromStep = typeof step.terminalTableAnchor === 'string' ? norm(step.terminalTableAnchor) : null;
  const fromSel = sel.tableAnchor === null ? null : norm(sel.tableAnchor);
  if (fromStep !== null && fromSel !== null && fromStep !== fromSel) return { ok: false, detail: `step ${index}: tableCell.tableAnchor and terminalTableAnchor name different cells` };
  const tableAnchor = fromSel !== null ? fromSel : fromStep;
  if (tableAnchor !== null && (!tableAnchor || tableAnchor === norm(sel.text))) return { ok: false, detail: `step ${index}: a table anchor must be a non-empty cell text other than the target cell's` };
  if (kind.action === 'remove' && tableAnchor === null) return { ok: false, detail: `step ${index}: delete_table_row requires a surviving table anchor (tableCell.tableAnchor or terminalTableAnchor)` };
  if (!Number.isInteger(step.terminalRowCount) || step.terminalRowCount < (kind.action === 'add' ? 2 : 1)) return { ok: false, detail: `step ${index}: ${step.intent} requires terminalRowCount, the target table's row count after this operation` };
  // GH #291 T-05: the explicit merge-extending insert mode -- only `true`, only on an insert
  if (step.extendMerge !== undefined && (step.extendMerge !== true || kind.action !== 'add')) return { ok: false, detail: `step ${index}: extendMerge is only true, and only on insert_table_row_before / insert_table_row_after` };
  return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, selector: step.selector, mode: 'text', targetText: norm(sel.text), tableAnchor, terminalRowCount: step.terminalRowCount, preservationMode: 'PRIMITIVE_INTEGRAL', ...(step.extendMerge === true ? { extendMerge: true } : {}), ...(Array.isArray(step.cellTexts) ? { cellTexts: step.cellTexts } : {}), ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
}

/**
 * Task level (pure): row operations of one task are grouped by their table anchor; each operation
 * learns the group's final terminal row count and whether later group operations follow it. Two or
 * more row operations with an anchor-less one among them cannot be grouped provably -> the task is
 * marked, and every row operation of it fails closed at classification.
 */
function annotateTask(operations) {
  const rows = operations.filter(op => INTENTS[op.intent]);
  if (rows.length < 2) return operations;
  const ungroupable = rows.some(op => op.tableAnchor === null);
  const finalOf = new Map();
  for (const op of rows) if (op.tableAnchor !== null) finalOf.set(op.tableAnchor, op.terminalRowCount);
  return operations.map((op, i) => {
    if (!INTENTS[op.intent]) return op;
    if (ungroupable) return { ...op, rowGroup: Object.freeze({ ungroupable: true }) };
    const later = operations.slice(i + 1).filter(b => INTENTS[b.intent] && b.tableAnchor === op.tableAnchor);
    // GH #434: a later op's minimal re-locate shape must carry its OWN mode's fields -- a position-
    // mode op has no targetText, a text-mode op has no row/column/currentText.
    const laterOpShape = b => (b.mode === 'position'
      ? { intent: b.intent, mode: 'position', tableAnchor: b.tableAnchor, row: b.row, column: b.column, currentText: b.currentText }
      : { intent: b.intent, mode: 'text', targetText: b.targetText, tableAnchor: b.tableAnchor, ...(Array.isArray(b.cellTexts) ? { cellTexts: b.cellTexts } : {}) });
    return { ...op, rowGroup: Object.freeze({ finalRowCount: finalOf.get(op.tableAnchor), later: Object.freeze(later.map(b => b.id)),
      laterOps: Object.freeze(later.map(b => Object.freeze(laterOpShape(b)))) }) };
  });
}

// ---- the observation ----------------------------------------------------------------------------

const cellKey = c => JSON.stringify([c.text, c.paragraphs, c.simple, CELL_KEYS.filter(k => c.format[k] !== undefined).map(k => [k, c.format[k]])]);
const rowTexts = row => row.map(c => c.text);
const isEmptyRow = row => row.every(c => c.text === '');

/**
 * GH #434 (owner decision A): delete_table_row's position-addressed locate -- "a sor a cella
 * sora" (the row is the row of the named cell). Unlike text search, a position can't naturally
 * report "the target is gone" by finding nothing: a row index stays IN RANGE after a delete if a
 * later row shifted into it. The rule: if the cell CURRENTLY at (row, column) matches
 * `currentText` (and is not a vertical-merge continuation), THIS is the not-yet-deleted target
 * row (ri = op.row). Otherwise, if the table's row count ALREADY equals `terminalRowCount` (the
 * post-delete state), the target is presumed gone (ri = null) -- the SAME "absent + terminal
 * count" shape `classify()` already turns into SATISFIED for the text-mode delete. If NEITHER
 * holds (not the target, and not yet the terminal count either), the position does not currently
 * prove anything -- refused, named `table-cell-precondition-mismatch` (this also covers a
 * genuinely shifted table transparently, the same defense `replace_table_cell`'s own position
 * mode relies on).
 */
function locatePositionForDelete(primary, op) {
  const read = tableReadWithVerticalMerges(primary);
  if (!read.ok) return read;
  const scope = scopeOf(read, op.tableAnchor);
  if (!scope.ok) return scope;
  const ti = scope.prefix;
  const table = read.tables[ti];
  const html = read.html[ti];
  const rows = table.rows.length;
  const rowInBounds = op.row < rows;
  const columnInBounds = rowInBounds && op.column < table.rows[op.row].length;
  let ri = null;
  if (rowInBounds && columnInBounds) {
    const spans = read.vspans[ti] || [];
    const inMerge = spans.some(([top, bottom, col]) => col === op.column && top < op.row && op.row <= bottom);
    if (!inMerge && norm(table.rows[op.row][op.column].text) === op.currentText) ri = op.row;
  }
  // NOTE: ri === null here is NOT itself FAIL_CLOSED -- this function is also used for
  // verifyPreservation's AFTER-read, where the target legitimately being gone (post-delete) must
  // stay ok:true. The dispatch-time-only rule (GH #434 v3: position-mode delete has no idempotent
  // retry) lives in classify(), the ONE caller that needs it, not here.
  if (ri === null && rows !== op.terminalRowCount) return { ok: false, reason: 'table-cell-precondition-mismatch' };
  if (ri !== null && table.rows[ri].some(c => c.text === op.tableAnchor)) return { ok: false, reason: 'table-anchor-in-target-row' };
  const vguard = ri !== null ? verticalMergeGuard(read.vspans[ti], op, ri) : null;
  if (vguard) return { ok: false, reason: vguard };
  return { ok: true, read, ti: Number(ti), ri, table, html, rows };
}

/**
 * The target table and row, from ONE fresh read: the scope (anchor table, or every table), the
 * target cell unique in it. With an anchor, the table is found even when the target is gone.
 */
function locate(primary, op) {
  if (op.mode === 'position') return locatePositionForDelete(primary, op);
  const read = tableReadWithVerticalMerges(primary);
  if (!read.ok) return read;
  const scope = scopeOf(read, op.tableAnchor);
  if (!scope.ok) return scope;
  const hits = scope.cells.filter(c => c.cell.text === op.targetText);
  if (hits.length > 1) return { ok: false, reason: 'table-row-target-ambiguous', candidates: hits.length };
  let ti = scope.prefix;
  let ri = null;
  if (hits.length === 1) { const [t, r] = hits[0].at.split(':'); ti = t; ri = Number(r); }
  if (ti === null) return { ok: false, reason: 'table-row-target-not-found' };
  const table = read.tables[Number(ti)];
  const html = read.html[Number(ti)];
  // a DELETE of the anchor's own row would remove the anchor it is proven by; an insert only adds an
  // empty row beside it, the anchor stays unique (M5, owner decision on Talk 28972: the source does it)
  if (INTENTS[op.intent].action === 'remove' && op.tableAnchor !== null && ri !== null && table.rows[ri].some(c => c.text === op.tableAnchor)) return { ok: false, reason: 'table-anchor-in-target-row' };
  const vguard = verticalMergeGuard(read.vspans[Number(ti)], op, ri);
  if (vguard) return { ok: false, reason: vguard };
  return { ok: true, read, ti: Number(ti), ri, table, html, rows: table.rows.length };
}

/**
 * M5: a row operation on a table with vertical merges ([top, bottom] rows). Insert before row R
 * cuts a merge covering R-1 and R; after R one covering R and R+1 -- every merge, i.e. every
 * column, is checked. A target row inside any merge is refused too (the copied row could extend
 * it). The target row may be absent (an operation's terminal state): then no further check
 * applies, and `locate()`'s caller is free to reach a SATISFIED/retry verdict on that absence.
 *
 * W06-3 (LIVE-measured, the reviewer's decision): DELETE narrowed from "refused whenever the
 * table has ANY vertical merge" to "refused only when the DELETED ROW falls inside a span" --
 * (A) measured an UNRELATED row's delete as clean (the merge, elsewhere in the table,
 * untouched); (a) measured the merge's OWN TOP row's delete as DESTRUCTIVE (the merged
 * content disappeared, the surviving row left with no vMerge at all) -- genuine data loss, not a
 * theoretical caution. (b) measured the OWN BOTTOM row's delete as clean (the merge shrinks to
 * one row, content kept) on a single two-row merge -- NOT widened into a narrower allow-rule
 * here: n=1, one specific shape (a 2-row merge, its bottom row only), and (a)'s own outcome on
 * the SAME merge's other row shows the two rows are not symmetric. A future unit may build on
 * (b) with its own measurement; this one does not generalize from it. The new reason name is
 * DISTINCT from the insert-side ones (never conflate "a row delete would corrupt a merge" with
 * "an insert would cut or land inside one" -- different operations, different mechanisms).
 */
function verticalMergeGuard(spans, op, ri) {
  if (!spans || spans.length === 0) return null;
  const kind = INTENTS[op.intent];
  if (kind.action === 'remove') {
    // GH #291 T-06 (LIVE, docs/evidence/gh291-vmerge-structure-probe-20261021.json): a CONTINUATION row's delete is clean -- the
    // owner keeps its content, its rowspan shrinks by one (a two-row merge ends); the OWNER (top) row stays refused (W06-2a, destructive)
    if (ri !== null && spans.some(([top]) => top === ri)) return 'FAIL_CLOSED_UNSUPPORTED_SHAPE:row-delete-inside-a-vertical-merge';
    return null;
  }
  if (ri === null) return null;
  const [a, b] = kind.before ? [ri - 1, ri] : [ri, ri + 1];
  // GH #291 T-05 (LIVE, docs/evidence/gh291t5-row-insert-merge-probe-20261022.json): a new row INSIDE a merge's span (the boundary
  // cuts it) extends that merge by one row -- the owner keeps its content, the new row's cell in that column is a continuation; at
  // the merge's top or bottom edge (nothing cut) the new row lands outside and the merge is untouched. The explicit caller mode
  // allows exactly the cutting case; the default refuses it, as before.
  if (op.extendMerge === true) return spans.some(([top, bottom]) => top <= a && bottom >= b) ? null : 'FAIL_CLOSED_UNSUPPORTED_SHAPE:extend-merge-requested-but-the-insert-cuts-no-vertical-merge';
  if (spans.some(([top, bottom]) => top <= a && bottom >= b)) return 'FAIL_CLOSED_UNSUPPORTED_SHAPE:row-insert-cuts-a-vertical-merge';
  if (spans.some(([top, bottom]) => top <= ri && ri <= bottom)) return 'FAIL_CLOSED_UNSUPPORTED_SHAPE:row-insert-target-row-inside-a-vertical-merge';
  return null;
}

/** GH #434 (owner decision A): a new row matches either the plain-blank shape (no cellTexts
 * requested) or EXACTLY the requested `cellTexts` (a falsy entry keeps that cell blank). */
const matchesNewRow = (row, cellTexts) => (Array.isArray(cellTexts) ? row.length === cellTexts.length && row.every((c, i) => c.text === (cellTexts[i] || '')) : isEmptyRow(row));

/** The local terminal claim of THIS operation, in a located state. */
function localClaim(loc, op) {
  const kind = INTENTS[op.intent];
  if (kind.action === 'remove') return loc.ri === null;
  if (loc.ri === null) return false;
  const n = loc.table.rows[loc.ri].length;
  const nb = loc.table.rows[kind.before ? loc.ri - 1 : loc.ri + 1];
  return !!nb && nb.length === n && matchesNewRow(nb, op.cellTexts);
}

// ---- classify / resolve -------------------------------------------------------------------------

/** GH #479 U10.6: a write on a table with a pending change located in the table's block (or any unlocated one) is refused BEFORE dispatch, named -- see pendingRevisionTargetGate. */
function classify(primary, op) {
  const result = classifyCore(primary, op);
  if (result.state !== 'APPLY' || !isExemptTable(op)) return result;
  let ti = null;
  try { ti = ((p, o) => { const l = locate(p, o); return l.ok ? l.ti : null; })(primary, op); } catch (e) { ti = null; }
  return pendingRevisionTargetGate(primary, op, tableHostsOf(primary, ti)) || result;
}

function classifyCore(primary, op) {
  if (op.rowGroup && op.rowGroup.ungroupable) return { state: 'FAIL_CLOSED', evidence: { reason: 'row-operations-without-table-anchor-cannot-be-grouped' } };
  const loc = locate(primary, op);
  if (!loc.ok) return { state: 'FAIL_CLOSED', evidence: { reason: loc.reason, candidates: loc.candidates } };
  const kind = INTENTS[op.intent];
  // GH #434 v3 (the review's own LIVE finding): position-mode delete has NO idempotent retry --
  // unlike text mode, it cannot tell "this exact row was already deleted" apart from "some OTHER
  // row was deleted, or never existed, and the count coincidentally reads terminal". At DISPATCH
  // TIME (this call), loc.ri === null is ALWAYS FAIL_CLOSED, never satisfied via the terminal row
  // count -- a successful delete followed by a repeat of the SAME task is fail-closed too, named,
  // not SATISFIED; the caller re-reads the table before retrying. This check is scoped to classify()
  // alone: verifyPreservation's own locate() call on the AFTER-read legitimately sees loc.ri===null
  // once the delete has happened, and that case must stay untouched (locatePositionForDelete's own
  // ok:true-with-ri:null path, unchanged).
  if (op.mode === 'position' && kind.action === 'remove' && loc.ri === null) {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-precondition-mismatch', rows: loc.rows, terminalRowCount: op.terminalRowCount } };
  }
  // GH #434 (owner decision A): cellTexts' width can only be checked once the target row's actual
  // width is known (plan() is pure) -- a mismatch is fail-closed, named, BEFORE any dispatch.
  if (Array.isArray(op.cellTexts) && loc.ri !== null) {
    const width = loc.table.rows[loc.ri].length;
    if (op.cellTexts.length !== width) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-row-cellTexts-width-mismatch', expected: width, got: op.cellTexts.length } };
  }
  const later = op.rowGroup && op.rowGroup.later.length > 0;
  const groupFinal = op.rowGroup ? op.rowGroup.finalRowCount : op.terminalRowCount;
  const before = kind.action === 'add' ? op.terminalRowCount - 1 : op.terminalRowCount + 1;
  const claim = localClaim(loc, op);
  const terminalCount = loc.rows === op.terminalRowCount || (later && loc.rows === groupFinal);
  const evidence = { rows: loc.rows, terminalRowCount: op.terminalRowCount, groupFinalRowCount: groupFinal, targetRow: loc.ri };
  const satisfied = () => (op.recovery === UNRESOLVED
    ? { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable', ...evidence } }
    : { state: 'SATISFIED', evidence: { ...evidence, proof: kind.action === 'add' ? 'fresh-live-empty-row-on-the-declared-side-and-terminal-row-count' : 'fresh-live-target-absent-in-the-anchor-table-and-terminal-row-count' } });
  const applicable = kind.action === 'add' ? loc.ri !== null : loc.ri !== null;
  if (loc.rows === before && applicable) {
    // the count alone cannot tell this operation's START from the group's FINAL state: the later
    // group operations' own claims decide -- all hold -> the task is at its final state (then this
    // operation's claim must hold too); any fails -> this is the start, APPLY
    if (later && loc.rows === groupFinal) {
      if (claim) return satisfied();
      const laterAll = op.rowGroup.laterOps.every(o => { const l = locate(primary, o); return l.ok && localClaim(l, o); });
      if (laterAll) return { state: 'FAIL_CLOSED', evidence: { reason: 'group-final-state-without-this-operation-claim', ...evidence } };
    }
    return { state: 'APPLY', evidence: { ...evidence, targetRowTexts: rowTexts(loc.table.rows[loc.ri]) } };
  }
  if (terminalCount && claim) return satisfied();
  if (kind.action === 'add' && loc.ri === null) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-row-target-not-found', ...evidence } };
  if (kind.action === 'remove' && loc.ri !== null) return { state: 'FAIL_CLOSED', evidence: { reason: 'delete-target-present-but-row-count-not-terminal-plus-one', ...evidence } };
  return { state: 'FAIL_CLOSED', evidence: { reason: 'table-row-terminal-unprovable', ...evidence } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  const loc = op ? locate(primary, op) : { ok: false, reason: 'no-operation' };
  if (!loc.ok || loc.ri === null) return { ok: false, target: null, selector, ambiguity: loc.ok ? 'NOT_FOUND' : loc.reason.toUpperCase().replace(/[-:]/g, '_') };
  if (op.mode === 'position') return { ok: true, target: { kind: 'table_row_position', tableAnchor: op.tableAnchor, row: op.row, column: op.column, currentText: op.currentText, at: `${loc.ti}:${loc.ri}` }, selector, ambiguity: null };
  // GH #479 U11.3b: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read the adapter gate relies on.
  return { ok: true, target: { kind: 'table_row', text: op.targetText, tableAnchor: op.tableAnchor, at: `${loc.ti}:${loc.ri}`, ...(TRACKED_INTENTS.includes(op.intent) && isTrackModeOn(primary) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (op.mode === 'position') {
    return target && target.kind === 'table_row_position' && target.row === op.row && target.column === op.column && target.tableAnchor === op.tableAnchor
      ? { ok: true } : { ok: false, dispatched: false, detail: 'table-row-position-target-unresolved' };
  }
  return target && target.kind === 'table_row' && target.text === op.targetText && target.tableAnchor === op.tableAnchor ? { ok: true } : { ok: false, dispatched: false, detail: 'table-row-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  if (op.mode === 'position') {
    const meta = Object.freeze({ family: 'table', action: 'row-position', tableAnchor: target.tableAnchor, row: target.row, column: target.column, currentText: target.currentText });
    return { kind: 'callCommand', body: commandBodyPosition(meta), meta };
  }
  const kind = INTENTS[op.intent];
  const meta = Object.freeze({ family: 'table', action: 'row', rowAction: kind.action, before: kind.before, targetText: target.text, tableAnchor: target.tableAnchor, cellTexts: Array.isArray(op.cellTexts) ? op.cellTexts : null });
  // GH #479 U11.3b: under track mode ON the family's OWN, unchanged command body runs inside the document-global track bracket (track-on-bracket.cjs); the meta is the same plus the
  // `tracked` mark and the session-identity gate every tracked write carries.
  if (target.__trackedWrite === true && TRACKED_INTENTS.includes(op.intent)) {
    return { kind: 'callCommand', body: trackedBracketBody(commandBody(meta), { receiptOnUndefined: true, writeFailureReason: 'table-row-tracked-write-threw' }), meta: Object.freeze({ ...meta, tracked: true, sessionAuthor: true }) };
  }
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand (row probes 3-4): the table by its anchor cell (or every table), the target cell
 * by its FULL normalized text, unique in scope -- never Search; then the public ApiTable.AddRow /
 * RemoveRow. The return value is not TRUSTED for the family's own classify/verify decision
 * (RemoveRow answers false on success, probe 3; the fresh read decides) -- but it is NAMED at
 * every exit, never silently swallowed, so a LIVE run that fails to change anything can be
 * diagnosed from this return value alone (GH #434 v3: the review's own LIVE run saw `cellTexts`
 * leave a table unchanged with no further information -- the previous body caught every throw in
 * a bare `catch (_) {}` and returned `undefined` either way).
 *
 * GH #434 (owner decision A): an insert with `cellTexts` fills the NEW row's cells after AddRow
 * (which always creates it empty) -- the new row's own index is known structurally (directly
 * before/after the target row's OWN index, found by scanning for the target cell BEFORE AddRow
 * shifts anything), so this never re-searches by text. A blank entry (falsy) keeps the default
 * empty cell untouched. Every step from AddRow onward (locating the new row, each cell, its
 * content, its default paragraph, AddText) is its own try/catch, named by stage and cell index --
 * a throw anywhere in that chain tells the caller exactly where, rather than looking identical to
 * "nothing to do".
 *
 * GH #434 v4 (LIVE finding, the review's own measurement): the target row's OWN index must be
 * CAPTURED at the SAME scan that finds the target cell -- `row.GetCell(c)` returns a NEW wrapper
 * object every call (measured directly: `t.GetRow(2).GetCell(0) === t.GetRow(2).GetCell(0)` is
 * FALSE), so a second scan that re-finds the row by comparing `row.GetCell(c) === hits[0].cell`
 * never matches on the real engine and always reports `target-row-not-found` -- this broke every
 * row insert (with or without `cellTexts`), not only the `cellTexts` path, because the offline
 * fake preserves object identity and never caught it. The offline regression gate for this shape:
 * test/static/gh434-docx-table-row-position-vm.test.cjs (modeled on GH #308's own identity-walk
 * RED CONTROL, the same class of bug).
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const textOpts = { Numbering: false };
  const norm = s => String(s || '').replace(/\\s+/g, ' ').trim();
  const doc = Api.GetDocument();
  const cellsOf = t => { const out = []; for (let r = 0; r < t.GetRowsCount(); r += 1) { const row = t.GetRow(r); for (let c = 0; c < row.GetCellsCount(); c += 1) out.push(row.GetCell(c)); } return out; };
  const textOf = cell => norm(cell.GetContent().GetText(textOpts));
  let tables = doc.GetAllTables() || [];
  if (m.tableAnchor !== null) {
    tables = tables.filter(t => cellsOf(t).some(cell => textOf(cell) === m.tableAnchor));
    if (tables.length !== 1) return { ok: false, stage: 'table-identity', count: tables.length };
  }
  const hits = [];
  for (const t of tables) {
    for (let r = 0; r < t.GetRowsCount(); r += 1) {
      const row = t.GetRow(r);
      for (let c = 0; c < row.GetCellsCount(); c += 1) {
        const cell = row.GetCell(c);
        if (textOf(cell) === m.targetText) hits.push({ t, cell, r });
      }
    }
  }
  if (hits.length !== 1) return { ok: false, stage: 'target-identity', count: hits.length };
  if (m.rowAction === 'add') {
    const t = hits[0].t;
    const ri = hits[0].r;
    let addOk; try { addOk = t.AddRow(hits[0].cell, m.before === true); } catch (e) { return { ok: false, stage: 'addrow-threw', error: String(e) }; }
    if (!Array.isArray(m.cellTexts) || !m.cellTexts.length) return { ok: true, addOk: String(addOk) };
    const newRi = m.before === true ? ri : ri + 1;
    const rowsAfterAdd = t.GetRowsCount();
    if (newRi >= rowsAfterAdd) return { ok: false, stage: 'new-row-index-out-of-range', newRi, rowsAfterAdd };
    let newRow; try { newRow = t.GetRow(newRi); } catch (e) { return { ok: false, stage: 'getrow-threw', error: String(e) }; }
    const cellCount = newRow.GetCellsCount();
    for (let c = 0; c < cellCount && c < m.cellTexts.length; c += 1) {
      const txt = m.cellTexts[c];
      if (!txt) continue;
      let cell; try { cell = newRow.GetCell(c); } catch (e) { return { ok: false, stage: 'getcell-threw', cellIndex: c, error: String(e) }; }
      let content; try { content = cell.GetContent(); } catch (e) { return { ok: false, stage: 'getcontent-threw', cellIndex: c, error: String(e) }; }
      let para; try { para = content.GetElement(0); } catch (e) { return { ok: false, stage: 'getelement-threw', cellIndex: c, error: String(e) }; }
      if (!para) return { ok: false, stage: 'no-default-paragraph', cellIndex: c, elementsCount: typeof content.GetElementsCount === 'function' ? content.GetElementsCount() : null };
      try { para.AddText(txt); } catch (e) { return { ok: false, stage: 'addtext-threw', cellIndex: c, error: String(e) }; }
    }
    return { ok: true, addOk: String(addOk), newRi, cellCount };
  }
  let removeOk; try { removeOk = hits[0].t.RemoveRow(hits[0].cell); } catch (e) { return { ok: false, stage: 'removerow-threw', error: String(e) }; }
  return { ok: true, removeOk: String(removeOk) };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`;
}

/**
 * GH #434 (owner decision A): the position-addressed delete -- the table by its REQUIRED
 * tableAnchor, then a DIRECT grid lookup (`t.GetRow(m.row).GetCell(m.column)`, never a text
 * search), re-checking the SAME currentText precondition the dispatch-time read already proved.
 */
function commandBodyPosition(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const textOpts = { Numbering: false };
  const norm = s => String(s || '').replace(/\\s+/g, ' ').trim();
  const doc = Api.GetDocument();
  const cellsOf = t => { const out = []; for (let r = 0; r < t.GetRowsCount(); r += 1) { const row = t.GetRow(r); for (let c = 0; c < row.GetCellsCount(); c += 1) out.push(row.GetCell(c)); } return out; };
  const textOf = cell => norm(cell.GetContent().GetText(textOpts));
  const tables = (doc.GetAllTables() || []).filter(t => cellsOf(t).some(cell => textOf(cell) === m.tableAnchor));
  if (tables.length !== 1) return;
  const t = tables[0];
  if (m.row >= t.GetRowsCount()) return;
  const row = t.GetRow(m.row);
  if (m.column >= row.GetCellsCount()) return;
  const cell = row.GetCell(m.column);
  if (textOf(cell) !== m.currentText) return;
  t.RemoveRow(cell);
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** The expected row sequence after the operation, as indices into the BEFORE rows (null = the new row). */
function expectedSequence(op, beforeRows, ri) {
  const idx = beforeRows.map((_, i) => i);
  const kind = INTENTS[op.intent];
  if (kind.action === 'remove') return idx.filter(i => i !== ri);
  const at = kind.before ? ri : ri + 1;
  return [...idx.slice(0, at), null, ...idx.slice(at)];
}

/** L1: rows +-1; the new row on the declared side (empty, target shape); the original rows' texts in order; delete: target gone. */
/** GH #479 U11.3b: the tracked write's revision proof -- the before-state's OWN track flag decides (re-read, never a dispatch-side flag); every new revision must sit in the target table's block. */
function trackedProof(op, before, after) {
  if (!TRACKED_INTENTS.includes(op.intent) || !isTrackModeOn(before && before.primary)) return null;
  const a = locate(after && after.primary, op);
  const hosts = a.ok ? tableHostsOf(after.primary, a.ti) : [];
  return newRevisionsBoundToTargets(before, after, [], { allowBlocks: hosts, level: 'TABLE_ROW_TRACKED' });
}

function verifyPrimitive(op, before, after) {
  const r = verifyPrimitiveCore(op, before, after);
  const t = trackedProof(op, before, after);
  return t ? { ok: r.ok && t.ok, evidence: { ...r.evidence, tracked: true, rowsOk: r.ok, ...t.evidence } } : r;
}

function verifyPrimitiveCore(op, before, after) {
  const b = locate(before && before.primary, op);
  if (!b.ok || b.ri === null) return { ok: false, evidence: { reason: b.ok ? 'before-target-not-found' : `before-${b.reason}` } };
  const a = locate(after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const seq = expectedSequence(op, b.table.rows, b.ri);
  const rowsOk = a.rows === seq.length && a.rows === op.terminalRowCount;
  const mismatches = [];
  if (rowsOk) seq.forEach((src, i) => {
    const got = a.table.rows[i];
    if (src === null) { if (!(got.length === b.table.rows[b.ri].length && matchesNewRow(got, op.cellTexts))) mismatches.push({ row: i, expected: Array.isArray(op.cellTexts) ? op.cellTexts : 'new empty row of the target shape', actual: rowTexts(got) }); }
    else if (JSON.stringify(rowTexts(got)) !== JSON.stringify(rowTexts(b.table.rows[src]))) mismatches.push({ row: i, expected: rowTexts(b.table.rows[src]), actual: rowTexts(got) });
  });
  // (the target's presence / absence is IMPLIED: every row sits at its place with its own texts, and
  // the target text was unique in the table before -- sabotaged separately, no state reaches it)
  const ok = rowsOk && mismatches.length === 0;
  return { ok, evidence: { rowsBefore: b.rows, rowsAfter: a.rows, terminalRowCount: op.terminalRowCount, targetRowBefore: b.ri, targetRowAfter: a.ri, mismatches: mismatches.slice(0, 10) } };
}

/**
 * L3, PRIMITIVE_INTEGRAL: every preserved row's cells unchanged (text, paragraphs, content shape,
 * first-paragraph properties) and their HTML spans; every OTHER table unchanged (cells and spans);
 * the text units outside the tables unchanged in order.
 */
function verifyPreservationCore(op, before, after) {
  const b = locate(before && before.primary, op);
  if (!b.ok || b.ri === null) return { ok: false, evidence: { reason: b.ok ? 'before-target-not-found' : `before-${b.reason}` } };
  const a = locate(after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const seq = expectedSequence(op, b.table.rows, b.ri);
  if (a.rows !== seq.length || a.html.rows.length !== seq.length) return { ok: false, evidence: { reason: 'row-count-not-as-expected' } };
  const span = c => [c.span, c.rowspan || 1];
  // GH #291 T-06: a deleted continuation row shortens every merge that covers it -- the owner's expected rowspan is one less
  const kind = INTENTS[op.intent];
  const removed = kind.action === 'remove' ? b.ri : null;
  // GH #291 T-05: an insert that cuts a merge (only reachable with extendMerge) lengthens it -- that owner's expected rowspan is one more
  const [ca, cb] = kind.before ? [b.ri - 1, b.ri] : [b.ri, b.ri + 1];
  const cuts = (src, rs) => kind.action === 'add' && src <= ca && src + rs - 1 >= cb;
  const expectedSpan = (c, src) => { const rs = c.rowspan || 1; return [c.span, rs - (removed !== null && src < removed && removed <= src + rs - 1 ? 1 : 0) + (cuts(src, rs) ? 1 : 0)]; };
  const changedRows = [];
  seq.forEach((src, i) => {
    if (src === null) return;
    const cells = JSON.stringify(a.table.rows[i].map(cellKey)) === JSON.stringify(b.table.rows[src].map(cellKey));
    const spans = JSON.stringify(a.html.rows[i].map(span)) === JSON.stringify(b.html.rows[src].map(c => expectedSpan(c, src)));
    if (!cells || !spans) changedRows.push({ row: i, from: src, cells, spans });
  });
  const others = r => r.tables.map((t, ti) => (ti === (r === b.read ? b.ti : a.ti) ? null : JSON.stringify([t.rows.map(row => row.map(cellKey)), r.html[ti].rows.map(row => row.map(span))]))).filter(x => x !== null);
  const otherTables = JSON.stringify(others(a.read)) === JSON.stringify(others(b.read));
  const units = p => textUnits(p).map(u => norm(u.text));
  const outside = JSON.stringify(units(after.primary)) === JSON.stringify(units(before.primary));
  const ok = changedRows.length === 0 && otherTables && outside;
  return { ok, evidence: { changedRows: changedRows.slice(0, 10), otherTablesUnchanged: otherTables, textUnitsOutsideTablesUnchanged: outside, expectationSource: 'derived-from-fresh-pre-mutation-observation' } };
}

/** L2: the group's final projected row count, and this operation's local terminal claim. */
function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  // GH #479 U11.3b: a tracked write ADDS revisions, so the untracked "pending set exactly unchanged" proof cannot hold; its tracked counterpart is "every before-state revision is still there"
  // (lostRevisions === 0, inside newRevisionsBoundToTargets) on top of the unchanged row/cell core.
  const t = trackedProof(op, before, after);
  if (t) return { ok: core.ok && t.ok, evidence: { ...core.evidence, tracked: true, priorRevisionsKept: t.evidence.lostRevisions === 0, ...t.evidence } };
  return isExemptTable(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

function wholeTaskChecks(op, finalObservation) {
  const loc = locate(finalObservation.primary, op);
  const groupFinal = op.rowGroup && !op.rowGroup.ungroupable ? op.rowGroup.finalRowCount : op.terminalRowCount;
  const label = op.mode === 'position' ? `row ${op.row} of table anchor "${op.tableAnchor}"` : `"${op.targetText}"`;
  return [{ name: `${op.id}: ${op.intent} ${label} -- table rows ${groupFinal} (the task's final projection) and the operation's terminal claim`, ok: loc.ok && loc.rows === groupFinal && localClaim(loc, op) }];
}

// refs: none -- a row is not a text unit a later step can name
function producedText() {
  return null;
}

module.exports = { plan, annotateTask, classify, resolve, preDispatchCheck, lower, commandBody, commandBodyPosition, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, locate, INTENTS };
