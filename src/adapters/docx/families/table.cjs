'use strict';

const { isExemptTable, withPendingRevisionPreservation, pendingRevisionTargetGate, tableHostsOf } = require('./doc-level-revision-exemption.cjs');
const { isTrackModeOn, trackedBracketBody, newRevisionsBoundToTargets, trackedTextShape } = require('./track-on-bracket.cjs');

const { norm, textUnits } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');

/**
 * DOCX `table-cell` family (M4 Wave 4a): replace_table_cell (P1, PRIMITIVE_INTEGRAL).
 *
 * Source oracle (joskapista44/euro-mcp f8c6d6cf, read-only):
 *   target      docx-agent-preflight.cjs:66-73 / docx-agent-w012-live-lowering.cjs:28-33
 *               (exactly one cell in all tables whose normalized text is the selector text)
 *   lower       docx-session-tables.cjs:9-13, :32-33 (Search + Select, then frame.evaluate
 *               selectCell + asc_GetSelectedText + asc_AddText) -- the backdoor the owner brief forbids
 *   retry       docx-agent-idempotency.cjs:165-173 (old 0 + new 1 -> SATISFIED; old>1 or new>1 ->
 *               ambiguous; 0/0 -> terminal-unprovable)
 *   L1/L3       docx-tables.cjs:107-200 (set_cell_text; table shape :163; every unaffected cell :185)
 *   L2          docx-agent-whole-verify.cjs:75 (old 0, new 1)
 *
 * Measured live before migrating (test/live/docx-table-probe*.live.cjs, 2026-09-24):
 *   - the public read works inside callCommand: GetAllTables / GetRowsCount / GetRow /
 *     GetCellsCount / GetCell / GetContent().GetText (the text ends in '\t' or '\r\n'; a merged
 *     cell joins its paragraphs with '\r\n'); the HTML projection renders a merged cell colspan=2;
 *   - the rewrite family's Search-range replacement is a SILENT NO-OP inside a cell (probe 1);
 *   - the cell's OWN content API replaces the whole cell text (probe 2, all four candidates
 *     `stage: done`, the fresh re-read equal to the in-session read): keep the first paragraph,
 *     remove every other element, replace the first paragraph's runs with ONE run carrying the old
 *     first paragraph's effective text properties. Bold/italic survived on a formatted cell; a
 *     two-paragraph merged cell became one paragraph and kept colspan=2.
 *   Font family/size survival was not readable from probe 2's HTML; here L3 asserts it through the
 *   driver's table read, so the LIVE acceptance measures it.
 *
 * Where the target differs from the source, stated:
 *   identity    the driver's PUBLIC table read is the cell authority (not the HTML projection,
 *               which joins a merged cell's paragraphs without a separator); its shape must agree
 *               with the HTML tables, else FAIL_CLOSED. The cell resolves from TABLE identity +
 *               CELL identity (owner, W4a closure point 2): an optional tableAnchor (the full text
 *               of a cell) names ONE table, the cell text must be unique in that scope; text
 *               outside the tables, or in another table named away by the anchor, is never an
 *               ambiguity. The command resolves the SAME scope and identity -- Search is not used
 *               (it matches substrings, probe 1).
 *   write       only a cell whose elements are all paragraphs made only of runs (a nested table,
 *               a hyperlink, a note reference or a bookmark marker -> FAIL_CLOSED before dispatch,
 *               and the command re-checks it): replacing the whole cell text must not silently
 *               destroy structure. The whole cell text is replaced; a multi-paragraph cell becomes
 *               one paragraph (the first paragraph's paragraph properties and text properties stay).
 *   retry       counted in the selector's table scope, cells only: SATISFIED needs old 0 and new
 *               exactly once (the source counted paragraphs too); with task.recovery naming this operation -> FAIL_CLOSED
 *               preservation-baseline-unavailable (the P1 baseline is gone once the text changed).
 *               old 1 + new 1 -> FAIL_CLOSED before dispatch (the source applied, then L2 failed).
 *   L3          every other cell (every table): text, paragraph count, content shape, first-
 *               paragraph properties unchanged; the target keeps every first-paragraph property the
 *               read names (bold, italic, underline, strike, fontFamily, fontSize, style, alignment --
 *               W4a run 2 read all but fontFamily; since W4c the family is read per non-empty run,
 *               column probe 1, and a MIXED family is not claimed); table shapes, HTML colspan and
 *               rowspan unchanged; the text units outside the tables unchanged IN ORDER.
 *   selector    { text }, { tableCell: { text } }, or both with the same text (the source's form);
 *               no ref, no row/column hints.
 *   text        non-empty, no tab or line break, different from the old text.
 *   chained     two steps on the same cell in one task are not supported: the first step's L2
 *               (old 0, new 1) fails closed after the second.
 */

const CELL_KEYS = ['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'style', 'alignment'];

/**
 * The cell's semantic identity: TABLE identity + CELL identity (owner, W4a closure point 2).
 *   { text } | { tableCell: { text } } | the source's canonical { tableCell: { text }, text }
 *   (test_docx_agent_table_cell_terminal_live.cjs; the combined form only when both name the SAME text)
 *   tableCell.tableAnchor -- the full text of a cell that names exactly ONE table; without it, the
 *   cell text must be unique across all tables (two tables holding it -> FAIL_CLOSED, never a guess).
 * Returns { text, tableAnchor } or null.
 */
function cellSelector(sel) {
  if (!sel || typeof sel !== 'object') return null;
  const keys = Object.keys(sel).sort().join(',');
  const tc = sel.tableCell && typeof sel.tableCell === 'object' ? sel.tableCell : null;
  const tcKeys = tc ? Object.keys(tc).sort().join(',') : '';
  const cell = tc && typeof tc.text === 'string' && (tcKeys === 'text' || (tcKeys === 'tableAnchor,text' && typeof tc.tableAnchor === 'string'))
    ? { text: tc.text, tableAnchor: tcKeys === 'text' ? null : tc.tableAnchor } : null;
  if (keys === 'text' && typeof sel.text === 'string') return { text: sel.text, tableAnchor: null };
  if (keys === 'tableCell' && cell) return cell;
  if (keys === 'tableCell,text' && cell && typeof sel.text === 'string' && norm(sel.text) === norm(cell.text)) return cell;
  return null;
}

/**
 * GH #434 (P1, owner decision A: row/column cell addressing with the cell's CURRENT text as a
 * precondition). The SECOND, position-addressed
 * selector shape: { tableCell: { tableAnchor, row, column, currentText } } -- ALL FOUR fields
 * required (position addressing is always table-scoped: unlike the text-form, there is no
 * "search every table" mode, since a bare row/column pair means nothing without a table).
 *   tableAnchor  a DIFFERENT cell's full text naming exactly one table (the EXISTING tableAnchor
 *                rule -- scopeOf() below, unchanged).
 *   row/column   the SAME base read_tables' own `rows`/`cells` arrays use (0-based: both are
 *                built by iterating `table.rows[r][c]` directly off the driver's own read -- the
 *                tool-facing schema/description states this base explicitly).
 *   currentText  the cell's CURRENT normalized text (read_tables' own `text`; "" for a blank/
 *                empty cell) -- the precondition. A mismatch at classify time is FAIL_CLOSED,
 *                named (`table-cell-precondition-mismatch`), 0 dispatch -- this is the mechanism
 *                that also catches a SHIFTED table (e.g. a row inserted earlier moved what used to
 *                sit at this position): the live text at (row, column) no longer equals what the
 *                caller observed, so the precondition does not hold and the write never happens.
 * Returns { tableAnchor, row, column, currentText } (all normalized/validated) or null.
 */
function cellPositionSelector(sel) {
  if (!sel || typeof sel !== 'object') return null;
  if (Object.keys(sel).sort().join(',') !== 'tableCell') return null;
  const tc = sel.tableCell;
  if (!tc || typeof tc !== 'object') return null;
  if (Object.keys(tc).sort().join(',') !== 'column,currentText,row,tableAnchor') return null;
  if (typeof tc.tableAnchor !== 'string' || !norm(tc.tableAnchor)) return null;
  if (!Number.isInteger(tc.row) || tc.row < 0) return null;
  if (!Number.isInteger(tc.column) || tc.column < 0) return null;
  if (typeof tc.currentText !== 'string') return null;
  return { tableAnchor: norm(tc.tableAnchor), row: tc.row, column: tc.column, currentText: norm(tc.currentText) };
}

function planPosition(step, index, pos) {
  if (typeof step.text !== 'string' || !norm(step.text)) return { ok: false, detail: `step ${index}: replace_table_cell requires a non-empty text` };
  if (/[\t\r\n]/.test(step.text)) return { ok: false, detail: `step ${index}: replace_table_cell text must not contain a tab or line break` };
  if (norm(step.text) === pos.currentText) return { ok: false, detail: `step ${index}: replace_table_cell text equals the cell's currentText` };
  if (norm(pos.tableAnchor) === norm(step.text)) return { ok: false, detail: `step ${index}: a tableAnchor must be a non-empty cell text other than the new cell text (it must survive the replacement)` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector: step.selector, mode: 'position',
      tableAnchor: pos.tableAnchor, row: pos.row, column: pos.column, currentText: pos.currentText,
      text: step.text, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

function plan(step, index) {
  if (step.intent !== 'replace_table_cell') return { ok: false, detail: `step ${index}: ${step.intent} is not a table-cell intent` };
  const pos = cellPositionSelector(step.selector);
  if (pos) return planPosition(step, index, pos);
  const sel = cellSelector(step.selector);
  const old = sel && sel.text;
  if (!sel || !norm(old)) return { ok: false, detail: `step ${index}: a replace_table_cell selector is { text }, { tableCell: { text [, tableAnchor] } }, { tableCell: { tableAnchor, row, column, currentText } }, or the combined { tableCell: { text }, text } form` };
  if (sel.tableAnchor !== null && (!norm(sel.tableAnchor) || norm(sel.tableAnchor) === norm(old) || norm(sel.tableAnchor) === norm(step.text))) {
    return { ok: false, detail: `step ${index}: a tableAnchor must be a non-empty cell text other than the old and the new cell text (it must survive the replacement)` };
  }
  if (typeof step.text !== 'string' || !norm(step.text)) return { ok: false, detail: `step ${index}: replace_table_cell requires a non-empty text` };
  if (/[\t\r\n]/.test(step.text)) return { ok: false, detail: `step ${index}: replace_table_cell text must not contain a tab or line break` };
  if (norm(step.text) === norm(old)) return { ok: false, detail: `step ${index}: replace_table_cell text equals the cell text` };
  return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, selector: step.selector, mode: 'text', oldText: norm(old), tableAnchor: sel.tableAnchor === null ? null : norm(sel.tableAnchor), text: step.text, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
}

// ---- the observation ----------------------------------------------------------------------------

/**
 * The driver's table read, accepted only when its shape (tables, rows, cells per row) equals the
 * HTML projection's -- two independent reads of the same tables; a disagreement means one of them
 * does not see what the other does (e.g. a nested table), and nothing is claimed.
 */
function tableRead(primary) {
  const d = primary && primary.document;
  const tables = d ? d.tables : null;
  if (!Array.isArray(tables)) return { ok: false, reason: 'tables-unreadable' };
  const html = ((primary && primary.blocks) || []).filter(b => b.kind === 'table');
  // a VERTICAL merge (row probe 4, measured): the projection renders rowspan on the top cell and
  // OMITS the continuation cell, while the driver read keeps it as an empty cell -- the two reads
  // no longer describe the same grid for THAT table, and a row delete on the top row lost the
  // merged content (row probe 3). This function refuses the moment ANY table in the document has
  // one -- DOCUMENT-WIDE, not scoped to the table actually being acted on. W06-3 (point 2,
  // LIVE-measured READ_DIVERGENCE: a merge-free table's two reads agree regardless of what
  // another table carries) found this too wide for `replace_table_cell` and the column family,
  // which now use `tableReadWithVerticalMerges` (below) instead -- PER-TABLE reconciled, with
  // their own callers (`cellState`/`classify`, table-column.cjs's `locate`) refusing a merge only
  // in the TARGET table. `tableRead` itself is unchanged and still exported; nothing in this file
  // calls it anymore as of W06-3, but a future caller wanting the document-wide behaviour can.
  if (html.some(t => (t.rows || []).some(r => r.some(c => c.rowspan > 1)))) return { ok: false, reason: 'FAIL_CLOSED_UNSUPPORTED_SHAPE:vertical-merge' };
  const shape = ts => JSON.stringify(ts.map(t => (t.rows || []).map(r => r.length)));
  if (shape(tables) !== shape(html)) return { ok: false, reason: 'table-read-shape-mismatch' };
  const cells = [];
  tables.forEach((t, ti) => t.rows.forEach((row, ri) => row.forEach((cell, ci) => cells.push({ at: `${ti}:${ri}:${ci}`, cell }))));
  return { ok: true, tables, html, cells };
}

/**
 * M5 (owner decision after Talk 28963, internal tracker): the table read for the ROW family on tables
 * WITH a vertical merge. The projection renders rowspan on the owner and OMITS the continuation cell;
 * the driver read keeps it as an (empty) cell. The two reads are RECONCILED row by row instead of being
 * refused: driver cells(r) == projected cells(r) + the owners from rows above whose rowspan covers r.
 * Any row that does not reconcile -> 'vertical-merge-grid-unreconciled' (fail closed: an uncertain grid
 * is never guessed). Per table, `vspans` lists every vertical merge as [top, bottom] row indices.
 */
function tableReadWithVerticalMerges(primary) {
  const d = primary && primary.document;
  const tables = d ? d.tables : null;
  if (!Array.isArray(tables)) return { ok: false, reason: 'tables-unreadable' };
  const html = ((primary && primary.blocks) || []).filter(b => b.kind === 'table');
  if (tables.length !== html.length) return { ok: false, reason: 'table-read-shape-mismatch' };
  const vspans = [];
  for (let ti = 0; ti < tables.length; ti += 1) {
    const hrows = html[ti].rows || [];
    if (hrows.length !== tables[ti].rows.length) return { ok: false, reason: 'table-read-shape-mismatch' };
    const spans = [];
    // GH #434: the THIRD element (the owner row's own column index) is an ADDITIVE extension --
    // every existing consumer (table-row.cjs's verticalMergeGuard, table-format.cjs) destructures
    // only [top, bottom] or [top], so a longer tuple is backward-compatible. Captured at the OWNER
    // row (the only row where rowspan > 1 is ever set), which is NEVER gap-filtered in the HTML
    // projection (only the CONTINUATION rows below it are) -- so this column index is safely
    // aligned with the driver's own grid column at that exact row, the alignment the new
    // position-addressed `tableCell` selector (row/column/currentText) needs to refuse a position
    // landing on a vertical-merge CONTINUATION cell (GH #434, owner decision A).
    hrows.forEach((row, r) => row.forEach((c, ci) => { if (c.rowspan > 1) spans.push([r, r + c.rowspan - 1, ci]); }));
    for (let r = 0; r < hrows.length; r += 1) {
      const covered = spans.filter(([top, bottom]) => top < r && r <= bottom).length;
      if (tables[ti].rows[r].length !== hrows[r].length + covered) return { ok: false, reason: spans.length ? 'vertical-merge-grid-unreconciled' : 'table-read-shape-mismatch', table: ti, row: r };
    }
    if (spans.some(([, bottom]) => bottom >= hrows.length)) return { ok: false, reason: 'vertical-merge-grid-unreconciled', table: ti };
    vspans.push(spans);
  }
  const cells = [];
  tables.forEach((t, ti) => t.rows.forEach((row, ri) => row.forEach((cell, ci) => cells.push({ at: `${ti}:${ri}:${ci}`, cell }))));
  return { ok: true, tables, html, cells, vspans };
}

/**
 * The table scope of the selector: with a tableAnchor, the ONE table that has a cell with exactly
 * that text (none / several -> not ok); without, every table. Text outside the tables, and cells of
 * other tables when a tableAnchor names the table, are never an ambiguity (owner, W4a closure 2).
 */
function scopeOf(read, tableAnchor) {
  if (tableAnchor === null || tableAnchor === undefined) return { ok: true, prefix: null, cells: read.cells };
  const tis = [...new Set(read.cells.filter(c => c.cell.text === tableAnchor).map(c => tableOf(c.at)))];
  if (tis.length !== 1) return { ok: false, reason: tis.length ? 'table-anchor-ambiguous' : 'table-anchor-not-found', tables: tis.length };
  return { ok: true, prefix: tis[0], cells: read.cells.filter(c => tableOf(c.at) === tis[0]) };
}

/**
 * GH #291 N3 (LIVE, docs/evidence/gh291-n3-nested-cell-probe-20261022.json): the cells of a nested table -- one level down, bound
 * to its holding cell (cell.nestedTables) -- are cells too: `at` = `<holder at>><nested table>:<row>:<cell>`, their table is the
 * nested table itself (an anchor of the HOLDING table does not reach them: measured, the command finds no such cell there).
 * The write's own command reaches them through GetAllTables(); the holding cell's read text runs on into the nested text.
 * GH #291 N3x (LIVE, docs/evidence/gh291-nested-remaining-probe-20261023.json): TWO levels down the same -- only that cell changes,
 * and every holding cell above it (`holders`, nearest first) reads the new text in place of the old. Deeper is not measured: such a
 * cell is not in this list (its write ends `table-cell-terminal-unprovable`).
 */
const NESTED_DEPTH_MEASURED = 2;
const tableOf = at => { const i = at.lastIndexOf('>'); const head = at.slice(i + 1).split(':')[0]; return i < 0 ? head : `${at.slice(0, i)}>${head}`; };
function withNestedCells(read) {
  const nested = [];
  const walk = (at, cell, holders) => {
    if (holders.length >= NESTED_DEPTH_MEASURED || !Array.isArray(cell.nestedTables)) return;
    cell.nestedTables.forEach((nt, n) => nt.rows.forEach((row, r) => row.forEach((c, k) => {
      const here = { at: `${at}>${n}:${r}:${k}`, cell: c, holder: at, holders: [at, ...holders] };
      nested.push(here);
      walk(here.at, c, here.holders);
    })));
  };
  for (const { at, cell } of read.cells) walk(at, cell, []);
  return { ...read, cells: [...read.cells, ...nested] };
}
const occurrences = (hay, needle) => { let n = 0; for (let i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + 1)) n += 1; return n; };

function cellState(primary, op) {
  // W06-3 (point 2): per-table reconciled, not the document-wide blanket -- `classify`
  // below refuses a vertical merge only in the SPECIFIC table the resolved target lives in.
  const read0 = tableReadWithVerticalMerges(primary);
  if (!read0.ok) return read0;
  const read = withNestedCells(read0);
  const scope = scopeOf(read, op.tableAnchor);
  if (!scope.ok) return scope;
  const old = scope.cells.filter(c => c.cell.text === op.oldText);
  const neu = scope.cells.filter(c => c.cell.text === norm(op.text));
  return { ok: true, read, scope, old: { cells: old }, neu: { cells: neu }, oldTotal: old.length, newTotal: neu.length };
}

/**
 * GH #434: the position-addressed read -- ONE cell, found by TABLE identity (tableAnchor, required)
 * + GRID POSITION (row, column), never by text search. Scoped to the TOP-LEVEL table grid only (no
 * nested-table addressing -- out of scope for this card). A position whose row is out of range, or
 * whose column is out of range for that row, is `table-cell-position-out-of-range` (this also
 * covers a SHIFTED table transparently: an inserted/deleted row moves what used to sit at a given
 * row index, and an out-of-range or wrong-content read is the visible symptom). A position that
 * lands on a VERTICAL-MERGE CONTINUATION cell (the phantom cell the driver's own grid keeps, that
 * the HTML projection omits -- never an independently addressable cell) is refused, named,
 * `table-cell-position-in-merge` -- using the per-table `vspans` this file's own
 * `tableReadWithVerticalMerges` already computes, now carrying the owner's column too.
 */
function positionCellState(primary, op) {
  const read = tableReadWithVerticalMerges(primary);
  if (!read.ok) return read;
  const scope = scopeOf(read, op.tableAnchor);
  if (!scope.ok) return scope;
  const ti = scope.prefix;
  const table = read.tables[ti];
  if (op.row >= table.rows.length) return { ok: false, reason: 'table-cell-position-out-of-range' };
  const row = table.rows[op.row];
  if (op.column >= row.length) return { ok: false, reason: 'table-cell-position-out-of-range' };
  const spans = read.vspans[ti] || [];
  if (spans.some(([top, bottom, col]) => col === op.column && top < op.row && op.row <= bottom)) {
    return { ok: false, reason: 'table-cell-position-in-merge' };
  }
  return { ok: true, read, ti, at: `${ti}:${op.row}:${op.column}`, cell: row[op.column] };
}

// ---- classify / resolve -------------------------------------------------------------------------

/**
 * GH #434: classify for the position-addressed selector. Order matters (the card's own
 * instruction): the IDEMPOTENT retry check runs BEFORE the precondition check, so a cell that
 * already holds the new text is SATISFIED -- by then `currentText` no longer matches (it described
 * the state BEFORE the write), and checking the precondition first would wrongly fail-close an
 * already-applied write on its own retry.
 */
function classifyPosition(primary, op) {
  const s = positionCellState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason } };
  const live = norm(s.cell.text);
  const newText = norm(op.text);
  if (live === newText) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable', at: s.at } };
    return { state: 'SATISFIED', evidence: { text: op.text, at: s.at, proof: 'fresh-live-cell-already-holds-the-new-text' } };
  }
  if (live !== op.currentText) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-precondition-mismatch', at: s.at, expected: op.currentText, actual: live } };
  if (!s.cell.simple) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-not-plain-paragraphs-of-runs', at: s.at } };
  if (!Array.isArray(s.cell.inline)) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-inline-content-unreadable', at: s.at } };
  if (s.cell.inline.length) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:table-cell-replacement-would-drop-inline:${s.cell.inline.join(',')}`, at: s.at } };
  return { state: 'APPLY', evidence: { from: op.currentText, at: s.at, baseline: s.cell.format } };
}

/** GH #479 U10.6: a write on a table with a pending change located in the table's block (or any unlocated one) is refused BEFORE dispatch, named -- see pendingRevisionTargetGate. */
function classify(primary, op) {
  const result = classifyCore(primary, op);
  if (result.state !== 'APPLY' || !isExemptTable(op)) return result;
  let ti = null;
  try { ti = ((p, o) => { if (o.mode === 'position') { const s = positionCellState(p, o); return s.ok ? Number(s.ti) : null; } const s = cellState(p, o); return s.ok && s.old.cells.length ? Number(String(s.old.cells[0].at).split(':')[0]) : null; })(primary, op); } catch (e) { ti = null; }
  return pendingRevisionTargetGate(primary, op, tableHostsOf(primary, ti)) || result;
}

function classifyCore(primary, op) {
  if (op.mode === 'position') return classifyPosition(primary, op);
  const s = cellState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason } };
  const counts = { oldCount: s.oldTotal, newCount: s.newTotal };
  if (s.oldTotal > 1 || s.newTotal > 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-ambiguous', ...counts } };
  if (s.oldTotal === 1) {
    if (s.newTotal === 1) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-conflicting-old-and-new-state', ...counts } };
    const target = s.old.cells[0];
    // GH #291 N3 / N3x: a nested cell -- every holding cell's read text carries the old text; L3 expects exactly that one occurrence replaced
    if (target.holder !== undefined) {
      const proven = target.holders.every(h => { const holder = s.read.cells.find(c => c.at === h); return !!holder && occurrences(holder.cell.text, op.oldText) === 1; });
      if (!proven) return { state: 'FAIL_CLOSED', evidence: { reason: 'nested-table-holder-text-unprovable', at: target.at } };
    }
    // GH #291 T-02 / T-03: a vertical merge in the target table no longer refuses. LIVE-measured
    // (docs/evidence/gh291-vmerge-table-probe-20261021.json): this command on a cell in the owner's row, the
    // continuation's row, below the merge, and on the vMerge OWNER itself changes only that cell; the saved
    // vMerge restart/continue and gridSpan stay. A continuation cell (empty text) is never a target (plan
    // requires a non-empty old text); L3 still compares every cell and the HTML spans (rowspan included).
    if (!target.cell.simple) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-not-plain-paragraphs-of-runs', at: target.at } };
    // GH #289: a field (PAGE ...) or an image reads as runs with no text -- the whole-cell replacement would drop it silently
    if (!Array.isArray(target.cell.inline)) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-inline-content-unreadable', at: target.at } };
    if (target.cell.inline.length) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:table-cell-replacement-would-drop-inline:${target.cell.inline.join(',')}`, at: target.at } };
    return { state: 'APPLY', evidence: { from: op.oldText, at: target.at, baseline: target.cell.format } };
  }
  if (s.newTotal === 0) return { state: 'FAIL_CLOSED', evidence: { reason: 'table-cell-terminal-unprovable', ...counts } };
  if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable', at: s.neu.cells[0].at } };
  return { state: 'SATISFIED', evidence: { text: op.text, at: s.neu.cells[0].at, proof: 'fresh-live-old-text-absent-new-text-once-in-a-cell' } };
}

const UP = r => r.toUpperCase().replace(/-/g, '_');

/** GH #434: resolve for the position-addressed selector -- the table by its REQUIRED tableAnchor,
 * then straight grid lookup, the SAME bounds/merge checks `positionCellState` uses. */
function resolvePosition(primary, selector, pos) {
  const read = tableReadWithVerticalMerges(primary);
  if (!read.ok) return { ok: false, target: null, selector, ambiguity: UP(read.reason) };
  const scope = scopeOf(read, pos.tableAnchor);
  if (!scope.ok) return { ok: false, target: null, selector, ambiguity: UP(scope.reason), candidates: scope.tables };
  const ti = scope.prefix;
  const table = read.tables[ti];
  if (pos.row >= table.rows.length || pos.column >= (table.rows[pos.row] || []).length) {
    return { ok: false, target: null, selector, ambiguity: 'TABLE_CELL_POSITION_OUT_OF_RANGE' };
  }
  const spans = read.vspans[ti] || [];
  if (spans.some(([top, bottom, col]) => col === pos.column && top < pos.row && pos.row <= bottom)) {
    return { ok: false, target: null, selector, ambiguity: 'TABLE_CELL_POSITION_IN_MERGE' };
  }
  // GH #479 U12.1c: tag the target so lower() (which has no `primary` of its own) picks the tracked write -- the SAME isTrackModeOn() read the adapter gate relies on.
  return { ok: true, target: { kind: 'table_cell_position', tableAnchor: pos.tableAnchor, row: pos.row, column: pos.column, currentText: pos.currentText, at: `${ti}:${pos.row}:${pos.column}`, ...(isTrackModeOn(primary) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function resolve(primary, selector) {
  const pos = cellPositionSelector(selector);
  if (pos) return resolvePosition(primary, selector, pos);
  // W06-3 (point 2): the per-table reconciled read, so a target in a merge-free table can
  // still be located even when another table in the document carries a vertical merge.
  const read0 = tableReadWithVerticalMerges(primary);
  if (!read0.ok) return { ok: false, target: null, selector, ambiguity: UP(read0.reason) };
  const read = withNestedCells(read0);
  const sel = cellSelector(selector);
  if (!sel) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const tableAnchor = sel.tableAnchor === null ? null : norm(sel.tableAnchor);
  const scope = scopeOf(read, tableAnchor);
  if (!scope.ok) return { ok: false, target: null, selector, ambiguity: UP(scope.reason), candidates: scope.tables };
  const text = norm(sel.text);
  const hits = scope.cells.filter(c => c.cell.text === text);
  if (hits.length !== 1) return { ok: false, target: null, selector, ambiguity: hits.length ? 'AMBIGUOUS' : 'NOT_FOUND', candidates: hits.length };
  return { ok: true, target: { kind: 'table_cell', text, tableAnchor, at: hits[0].at, ...(isTrackModeOn(primary) ? { __trackedWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (op.mode === 'position') {
    return target && target.kind === 'table_cell_position' && target.row === op.row && target.column === op.column && target.tableAnchor === op.tableAnchor
      ? { ok: true } : { ok: false, dispatched: false, detail: 'table-cell-position-target-unresolved' };
  }
  return target && target.kind === 'table_cell' && target.text === op.oldText && target.tableAnchor === op.tableAnchor ? { ok: true } : { ok: false, dispatched: false, detail: 'table-cell-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

/**
 * GH #479 U12.1c (track mode ON): the family's tracked body (CELL_TRACKED_REPLACE_JS, selected by `meta.tracked`) runs inside the family-neutral track bracket (track-on-bracket.cjs); the meta carries the
 * `tracked` mark and the session-identity gate every tracked write carries. The cell identity guards of the body are the untracked ones, byte for byte.
 */
function trackedLowering(bodyOf, meta) {
  const tracked = Object.freeze({ ...meta, tracked: true, sessionAuthor: true });
  return { kind: 'callCommand', body: trackedBracketBody(bodyOf(tracked), { receiptOnUndefined: true, writeFailureReason: 'table-cell-tracked-write-threw' }), meta: tracked };
}

function lower(op, target) {
  if (op.mode === 'position') {
    const meta = Object.freeze({ family: 'table', action: 'cell-position', tableAnchor: target.tableAnchor, row: target.row, column: target.column, currentText: target.currentText, text: op.text });
    if (target.__trackedWrite === true) return trackedLowering(commandBodyPosition, meta);
    return { kind: 'callCommand', body: commandBodyPosition(meta), meta };
  }
  const meta = Object.freeze({ family: 'table', action: 'cell', targetText: target.text, tableAnchor: target.tableAnchor, text: op.text });
  if (target.__trackedWrite === true) return trackedLowering(commandBody, meta);
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** The whole-cell-replace mutation (table probe 2's own content-API candidate), shared by the
 * text-addressed `commandBody` and the position-addressed `commandBodyPosition` below -- byte-
 * identical to what `commandBody` already does once `cell` names the target: keep the first
 * paragraph, remove every other element, replace its runs with ONE run carrying the old first
 * paragraph's effective text properties and (when its non-empty runs agree) font family. */
const CELL_WHOLE_REPLACE_JS = `
  const content = cell.GetContent();
  const n = content.GetElementsCount();
  if (n < 1) return;
  for (let i = 0; i < n; i += 1) {
    const e = content.GetElement(i);
    if (!e || e.GetClassType() !== 'paragraph') return;
    for (let j = 0; j < e.GetElementsCount(); j += 1) { const ch = e.GetElement(j); if (!ch || ch.GetClassType() !== 'run') return; }
  }
  const first = content.GetElement(0);
  const pr = first.GetRange().GetTextPr();
  const fams = new Set();
  for (let j = 0; j < first.GetElementsCount(); j += 1) {
    const ch = first.GetElement(j);
    if (String(ch.GetText(textOpts) || '') === '') continue;
    const rp = ch.GetRange().GetTextPr();
    const f = rp && typeof rp.GetFontFamily === 'function' ? rp.GetFontFamily() : undefined;
    fams.add(f ? String(f) : '');
  }
  const font = fams.size === 1 ? [...fams][0] : '';
  for (let i = n - 1; i > 0; i -= 1) content.RemoveElement(i);
  first.RemoveAllElements();
  const run = Api.CreateRun();
  run.AddText(m.text);
  if (pr) run.SetTextPr(pr);
  if (font) run.SetFontFamily(font);
  first.AddElement(run);
`;

/**
 * GH #479 U12.1c (track mode ON): the TRACKED variant of the whole-cell replacement. The untracked body above removes the old content STRUCTURALLY (RemoveElement / RemoveAllElements: no review record), so a
 * reject_all could not bring the old text back (U11.1b: NOT-REVERSIBLE). U12.1b measured the public-Builder technique this body implements as REVERSIBLE (reject == the state before, accept == the track-OFF write):
 * the old text of EVERY paragraph is deleted through the paragraph's own range Delete (a TRACKED deletion), and the new text goes in with the SAME insertion the untracked body uses -- ONE run carrying the first
 * paragraph's effective text properties (read BEFORE the deletion) and font family, appended to the first paragraph. Runs inside the track bracket (lower()); no internal engine call.
 */
const CELL_TRACKED_REPLACE_JS = `
  const content = cell.GetContent();
  const n = content.GetElementsCount();
  if (n < 1) return;
  for (let i = 0; i < n; i += 1) {
    const e = content.GetElement(i);
    if (!e || e.GetClassType() !== 'paragraph') return;
    for (let j = 0; j < e.GetElementsCount(); j += 1) { const ch = e.GetElement(j); if (!ch || ch.GetClassType() !== 'run') return; }
  }
  const first = content.GetElement(0);
  const pr = first.GetRange().GetTextPr();
  const fams = new Set();
  for (let j = 0; j < first.GetElementsCount(); j += 1) {
    const ch = first.GetElement(j);
    if (String(ch.GetText(textOpts) || '') === '') continue;
    const rp = ch.GetRange().GetTextPr();
    const f = rp && typeof rp.GetFontFamily === 'function' ? rp.GetFontFamily() : undefined;
    fams.add(f ? String(f) : '');
  }
  const font = fams.size === 1 ? [...fams][0] : '';
  for (let i = 0; i < n; i += 1) {
    const e = content.GetElement(i);
    const t = String(e.GetText(textOpts) || '');
    if (t.length === 0) continue;
    const range = e.GetRange(0, t.length);
    if (!range || range.Delete() !== true) return { ok: false, reason: 'table-cell-tracked-delete-failed', stage: 'DELETE', paragraph: i };
  }
  const run = Api.CreateRun();
  run.AddText(m.text);
  if (pr) run.SetTextPr(pr);
  if (font) run.SetFontFamily(font);
  first.AddElement(run);
`;

/**
 * GH #434: the position-addressed callCommand -- the table by its REQUIRED tableAnchor (never
 * "every table": a bare row/column means nothing without one), then a DIRECT grid lookup
 * (`t.GetRow(m.row).GetCell(m.column)`, never a text search), re-checking the SAME `currentText`
 * precondition the dispatch-time read already proved (the live document may have moved since --
 * the same defense-in-depth discipline every EXACT_PARAGRAPH_LOOKUP-based DOCX family already
 * uses). Any guard miss returns unchanged.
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
${meta.tracked === true ? CELL_TRACKED_REPLACE_JS : CELL_WHOLE_REPLACE_JS}
} catch (_) {}
`;
}

/**
 * One callCommand (table probe 2, the content-API candidate): the cell is found by its FULL
 * normalized text across every table; it must be the only one, and hold only paragraphs made only
 * of runs; then the first paragraph stays, every other element goes, and its runs become one run
 * with the old first paragraph's effective text properties, and the font family of its non-empty
 * runs when they agree (the paragraph range reads it undefined: a leading empty run in the default
 * font, W4c column probe 1). Any guard miss returns unchanged.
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
    if (tables.length !== 1) return;
  }
  const hits = [];
  for (const t of tables) for (const cand of cellsOf(t)) if (textOf(cand) === m.targetText) hits.push(cand);
  if (hits.length !== 1) return;
  const cell = hits[0];
${meta.tracked === true ? CELL_TRACKED_REPLACE_JS : CELL_WHOLE_REPLACE_JS}
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

// the shape of every table, the nested ones too (GH #291 N3): the cell positions
const shapeOf = read => JSON.stringify(read.cells.map(c => c.at));
const pick = f => CELL_KEYS.filter(k => f[k] !== undefined).map(k => [k, f[k]]);

/** GH #434 L1 (position mode): the target position holds exactly the new text, in one paragraph. */
function verifyPrimitivePosition(op, before, after) {
  const b = positionCellState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = positionCellState(after.primary, op);
  if (!a.ok) return { ok: false, evidence: { at: b.at, reason: `after-${a.reason}` } };
  const sameShape = shapeOf(a.read) === shapeOf(b.read);
  const ok = sameShape && a.at === b.at && a.cell.text === norm(op.text) && a.cell.paragraphs === 1;
  return { ok, evidence: { at: b.at, sameShape, cellText: a.cell.text, paragraphs: a.cell.paragraphs } };
}

/**
 * GH #434 L3 (position mode), PRIMITIVE_INTEGRAL: every OTHER cell unchanged (text, paragraphs,
 * content shape, first-paragraph properties); table shapes and HTML spans unchanged; the target
 * keeps every first-paragraph property the fresh pre-mutation read could name; text units outside
 * the tables unchanged. The SAME checks `verifyPreservation` (text mode) already makes, applied to
 * a position-identified target instead of a text-identified one -- no nested-cell holder rewrite
 * (position mode is top-level-grid only, GH #434's own scope).
 */
function verifyPreservationPosition(op, before, after) {
  const b = positionCellState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a0 = tableReadWithVerticalMerges(after.primary);
  if (!a0.ok) return { ok: false, evidence: { reason: `after-${a0.reason}` } };
  const sameShape = shapeOf(a0) === shapeOf(b.read);
  const spans = r => JSON.stringify(r.html.map(t => t.rows.map(row => row.map(c => [c.span, c.rowspan]))));
  const sameSpans = spans(a0) === spans(b.read);
  const afterAt = new Map(a0.cells.map(c => [c.at, c.cell]));
  const key = c => JSON.stringify([c.text, c.paragraphs, c.simple, pick(c.format)]);
  const changed = sameShape ? b.read.cells.filter(c => c.at !== b.at && (!afterAt.get(c.at) || key(afterAt.get(c.at)) !== key(c.cell))).map(c => c.at) : null;
  const target = afterAt.get(b.at);
  const wanted = pick(b.cell.format).filter(([k, v]) => !(k === 'fontFamily' && v === 'MIXED'));
  const targetProps = { expected: Object.fromEntries(wanted), ok: !!target && wanted.every(([k, v]) => JSON.stringify(target.format[k]) === JSON.stringify(v)) };
  const units = p => textUnits(p).map(u => norm(u.text));
  const sameUnits = JSON.stringify(units(after.primary)) === JSON.stringify(units(before.primary));
  const ok = sameShape && sameSpans && changed !== null && changed.length === 0 && targetProps.ok && sameUnits;
  return { ok, evidence: { at: b.at, sameShape, sameSpans, changedCells: changed, targetProperties: { ...targetProps, actual: target ? Object.fromEntries(pick(target.format)) : null }, textUnitsOutsideTablesUnchanged: sameUnits, expectationSource: 'derived-from-fresh-pre-mutation-observation' } };
}

/** GH #434 L2 (position mode): the position's final observed text is the new text. */
function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  // GH #479 U12.1c: a tracked write ADDS revisions, so the untracked "pending set exactly unchanged" proof cannot hold; its tracked counterpart is "every before-state revision is still there" (lostRevisions === 0,
  // inside newRevisionsBoundToTargets) and "every new revision sits in the target table's block", on top of the unchanged other-cells / target-properties core.
  const t = trackedProof(op, before, after);
  if (t) {
    const ok = core.ok && t.ok;
    // GH #479 U12.1d: the L3 failure carries its OWN diagnosis in the whitelisted `reason` + `detail` too (the two halves -- the unchanged-core proof and the revision proof -- were folded into one boolean).
    const ce = core.evidence || {};
    const reason = !core.ok ? 'table-cell-tracked-core-preservation-failed' : !t.ok ? (t.evidence.reason || (t.evidence.lostRevisions > 0 ? 'table-cell-tracked-prior-revision-lost' : t.evidence.newRevisions === 0 ? 'table-cell-tracked-no-new-revision' : t.evidence.unboundNewRevisions > 0 ? 'table-cell-tracked-revisions-unbound' : 'table-cell-tracked-revisions-unproven')) : null;
    const detail = `core=${core.ok};changedCells=${JSON.stringify(ce.changedCells === undefined ? null : ce.changedCells)};targetProps=${ce.targetProperties ? ce.targetProperties.ok : 'n/a'};sameUnits=${ce.textUnitsOutsideTablesUnchanged};coreReason=${ce.reason || 'none'};bound=${t.ok};newRevisions=${t.evidence.newRevisions};unbound=${t.evidence.unboundNewRevisions};lost=${t.evidence.lostRevisions}`;
    return { ok, evidence: { ...ce, tracked: true, priorRevisionsKept: t.evidence.lostRevisions === 0, ...t.evidence, ...(ok ? {} : { reason, detail }) } };
  }
  return isExemptTable(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

// ---- GH #479 U12.1c: the tracked write's own proof -------------------------------------------------------------------------------------------------------------------

/** The table index of the target cell in a fresh observation (text or position mode), or null. */
function tableIndexOf(primary, op) {
  try {
    if (op.mode === 'position') { const s = positionCellState(primary, op); return s.ok ? Number(s.ti) : null; }
    const s = cellState(primary, op);
    return s.ok && s.old.cells.length ? Number(String(s.old.cells[0].at).split(':')[0]) : null;
  } catch (_e) { return null; }
}
/** The revision proof of a tracked write: the before-state's OWN track flag decides (re-read, never a dispatch-side flag); every new revision must sit in the target table's block. null when the write was not tracked. */
function trackedProof(op, before, after) {
  if (!isTrackModeOn(before && before.primary)) return null;
  const ti = tableIndexOf(before.primary, op);
  const hosts = ti === null ? [] : tableHostsOf(after.primary, ti);
  return newRevisionsBoundToTargets(before, after, [], { allowBlocks: hosts, level: 'TABLE_CELL_TRACKED' });
}
/** L1 of a tracked write: the target cell (same place, same table shape) reads the new text -- final only, or the deleted old text followed by it -- and the new revisions are proven (never an untracked silent write). */
function verifyPrimitiveTracked(op, before, after) {
  const oldText = op.mode === 'position' ? op.currentText : op.oldText;
  let at; let bCell; let aCell; let sameShape;
  if (op.mode === 'position') {
    const b = positionCellState(before && before.primary, op);
    if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
    const a = positionCellState(after.primary, op);
    if (!a.ok) return { ok: false, evidence: { at: b.at, reason: `after-${a.reason}` } };
    at = b.at; bCell = b.cell; aCell = a.cell; sameShape = shapeOf(a.read) === shapeOf(b.read);
  } else {
    const b = cellState(before && before.primary, op);
    if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
    if (b.old.cells.length !== 1) return { ok: false, evidence: { reason: 'before-target-cell-not-unique', candidates: b.old.cells.length } };
    at = b.old.cells[0].at; bCell = b.old.cells[0].cell;
    const a = cellState(after.primary, op);
    if (!a.ok) return { ok: false, evidence: { at, reason: `after-${a.reason}` } };
    aCell = (a.read.cells.find(c => c.at === at) || {}).cell || null; sameShape = shapeOf(a.read) === shapeOf(b.read);
  }
  const textShape = aCell ? trackedTextShape(aCell.text, oldText, op.text) : null;
  // the paragraph count is NAMED, not guessed: one paragraph (the engine merged them) or as many as before (the paragraph marks stayed) -- the LIVE harness measures which
  const paragraphsOk = !!aCell && (aCell.paragraphs === 1 || aCell.paragraphs === bCell.paragraphs);
  const proof = trackedProof(op, before, after);
  const revisionsOk = !!proof && proof.ok === true;
  const ok = sameShape && !!aCell && textShape !== null && paragraphsOk && revisionsOk;
  const pev = proof ? proof.evidence : { reason: 'tracked-proof-unavailable' };
  // GH #479 U12.1d (LIVE finding, prod /7, a two-paragraph cell): on the DISPATCHED_OUTCOME_UNKNOWN branch the receipt keeps ONLY the whitelisted scalar fields of the L1 evidence (write-tools.cjs failureOf: `reason`,
  // `detail`, ...), so a failing tracked L1 told nobody WHICH proof failed. The four proofs are carried SEPARATELY, and on a failure ALSO as `reason` (the FIRST failing proof) + `detail` (the compact diagnosis).
  const failReason = !aCell ? 'table-cell-tracked-cell-missing' : !sameShape ? 'table-cell-tracked-shape-changed' : textShape === null ? 'table-cell-tracked-text-not-matched'
    : !paragraphsOk ? 'table-cell-tracked-paragraph-count' : !revisionsOk ? (pev.reason || (pev.lostRevisions > 0 ? 'table-cell-tracked-prior-revision-lost' : pev.newRevisions === 0 ? 'table-cell-tracked-no-new-revision' : pev.unboundNewRevisions > 0 ? 'table-cell-tracked-revisions-unbound' : 'table-cell-tracked-revisions-unproven')) : null;
  const clip = x => String(x).replace(/\s+/g, ' ').slice(0, 120);
  const diag = `shape=${sameShape};textShape=${textShape};cellText=${aCell ? clip(aCell.text) : 'none'};oldText=${clip(oldText)};newText=${clip(op.text)};paragraphs=${aCell ? aCell.paragraphs : 'none'}/${bCell.paragraphs};revisionsBound=${revisionsOk};newRevisions=${pev.newRevisions};unbound=${pev.unboundNewRevisions};lost=${pev.lostRevisions};types=${(pev.types || []).join('|')}${Array.isArray(pev.unboundDetail) ? `;unboundDetail=${JSON.stringify(pev.unboundDetail).slice(0, 300)}` : ''}`;
  return { ok, evidence: { at, sameShape, cellText: aCell ? aCell.text : null, textShape, paragraphs: aCell ? aCell.paragraphs : null, paragraphsBefore: bCell.paragraphs, paragraphsOk, textMatched: textShape !== null, bound: revisionsOk, tracked: true, ...pev, ...(failReason ? { reason: failReason, detail: diag } : {}) } };
}

function wholeTaskChecksPosition(op, finalObservation) {
  const s = positionCellState(finalObservation.primary, op);
  return [{ name: `${op.id}: table cell at row ${op.row}, column ${op.column} -> "${norm(op.text)}"`, ok: s.ok && norm(s.cell.text) === norm(op.text) }];
}

/** L1: the target cell (same place, same table shape) holds exactly the new text in one paragraph; old 0, new 1. */
function verifyPrimitive(op, before, after) {
  if (isTrackModeOn(before && before.primary)) return verifyPrimitiveTracked(op, before, after);
  if (op.mode === 'position') return verifyPrimitivePosition(op, before, after);
  const b = cellState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (b.old.cells.length !== 1) return { ok: false, evidence: { reason: 'before-target-cell-not-unique', candidates: b.old.cells.length } };
  const at = b.old.cells[0].at;
  const a = cellState(after.primary, op);
  if (!a.ok) return { ok: false, evidence: { at, reason: `after-${a.reason}` } };
  const cell = (a.read.cells.find(c => c.at === at) || {}).cell || null;
  const sameShape = shapeOf(a.read) === shapeOf(b.read);
  const ok = sameShape && !!cell && cell.text === norm(op.text) && cell.paragraphs === 1 && a.oldTotal === 0 && a.newTotal === 1;
  return { ok, evidence: { at, sameShape, cellText: cell ? cell.text : null, paragraphs: cell ? cell.paragraphs : null, oldCount: a.oldTotal, newCount: a.newTotal } };
}

/**
 * L3, PRIMITIVE_INTEGRAL (source docx-tables.cjs:163/185): table shapes and HTML spans unchanged;
 * every OTHER cell unchanged (text, paragraph count, content shape, first-paragraph properties);
 * the target keeps every first-paragraph property the fresh pre-mutation read could name (a
 * property the read returns undefined for -- mixed runs -- is not claimed); every text unit
 * outside the tables unchanged.
 */
function verifyPreservationCore(op, before, after) {
  if (op.mode === 'position') return verifyPreservationPosition(op, before, after);
  const b = cellState(before && before.primary, op);
  if (!b.ok || b.old.cells.length !== 1) return { ok: false, evidence: { reason: b.ok ? 'before-target-cell-not-unique' : `before-${b.reason}` } };
  // W06-3 (point 2): the SAME per-table reconciled read as cellState/classify -- an
  // unrelated table's vertical merge must not make verification itself unreadable for an
  // operation classify() just allowed to dispatch (the `html`/`cells` shape this function reads
  // afterward is byte-identical between `tableRead` and `tableReadWithVerticalMerges`, see
  // tableReadWithVerticalMerges's own doc comment -- only the OK/refusal check differs).
  const a0 = tableReadWithVerticalMerges(after.primary);
  if (!a0.ok) return { ok: false, evidence: { reason: `after-${a0.reason}` } };
  const a = withNestedCells(a0);
  const at = b.old.cells[0].at;
  // GH #291 N3 / N3x: every holding cell of a nested target reads the new text in place of the old (classify proved it occurs once)
  const holders = b.old.cells[0].holders || [];
  const expectedOf = c => (holders.includes(c.at) ? { ...c.cell, text: c.cell.text.replace(op.oldText, norm(op.text)) } : c.cell);
  const sameShape = shapeOf(a) === shapeOf(b.read);
  const spans = r => JSON.stringify(r.html.map(t => t.rows.map(row => row.map(c => [c.span, c.rowspan]))));
  const sameSpans = spans(a) === spans(b.read);
  const afterAt = new Map(a.cells.map(c => [c.at, c.cell]));
  const key = c => JSON.stringify([c.text, c.paragraphs, c.simple, pick(c.format)]);
  const changed = sameShape ? b.read.cells.filter(c => c.at !== at && (!afterAt.get(c.at) || key(afterAt.get(c.at)) !== key(expectedOf(c)))).map(c => c.at) : null;
  const target = afterAt.get(at);
  // a MIXED font family (runs that disagree, W4c column probe 1) is not one family: never claimed
  const wanted = pick(b.old.cells[0].cell.format).filter(([k, v]) => !(k === 'fontFamily' && v === 'MIXED'));
  const targetProps = { expected: Object.fromEntries(wanted), ok: !!target && wanted.every(([k, v]) => JSON.stringify(target.format[k]) === JSON.stringify(v)) };
  const units = p => textUnits(p).map(u => norm(u.text));
  const sameUnits = JSON.stringify(units(after.primary)) === JSON.stringify(units(before.primary));
  const ok = sameShape && sameSpans && changed !== null && changed.length === 0 && targetProps.ok && sameUnits;
  return { ok, evidence: { at, sameShape, sameSpans, changedCells: changed, targetProperties: { ...targetProps, actual: target ? Object.fromEntries(pick(target.format)) : null }, textUnitsOutsideTablesUnchanged: sameUnits, expectationSource: 'derived-from-fresh-pre-mutation-observation' } };
}

/** L2 (source docx-agent-whole-verify.cjs:75, stricter): old text absent, new text exactly once, in a cell. */
function wholeTaskChecks(op, finalObservation) {
  // GH #479 U12.1c: under track mode ON the final read may still carry the pending-deleted old text next to the new one, so "old 0" is not claimable; the check is "exactly ONE cell reads the new text (final only, or
  // deleted-plus-final)" in the target's table scope.
  if (isTrackModeOn(finalObservation && finalObservation.primary)) {
    if (op.mode === 'position') {
      const p = positionCellState(finalObservation.primary, op);
      return [{ name: `${op.id}: table cell at row ${op.row}, column ${op.column} -> "${norm(op.text)}" (tracked)`, ok: p.ok && trackedTextShape(p.cell.text, op.currentText, op.text) !== null }];
    }
    const t = cellState(finalObservation.primary, op);
    const hits = t.ok ? t.scope.cells.filter(c => trackedTextShape(c.cell.text, op.oldText, op.text) !== null) : [];
    return [{ name: `${op.id}: table cell "${op.oldText}" -> "${norm(op.text)}" (tracked: exactly one cell reads the new text in its table)`, ok: t.ok && hits.length === 1 }];
  }
  if (op.mode === 'position') return wholeTaskChecksPosition(op, finalObservation);
  const s = cellState(finalObservation.primary, op);
  return [{ name: `${op.id}: table cell "${op.oldText}" -> "${norm(op.text)}" (in its table: old 0, new exactly once)`, ok: s.ok && s.oldTotal === 0 && s.newTotal === 1 }];
}

// refs: none (intent inventory) -- the cell text is not a text unit a later step can name
function producedText() {
  return null;
}

module.exports = { plan, classify, resolve, preDispatchCheck, lower, commandBody, commandBodyPosition, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, tableRead, cellState, cellSelector, cellPositionSelector, positionCellState, scopeOf, CELL_KEYS, tableReadWithVerticalMerges };
