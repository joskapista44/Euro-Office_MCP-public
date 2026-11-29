'use strict';

const { norm } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');
const { cellSelector } = require('./table.cjs');
const { tableFormatState, bodyKey, otherTablesKey } = require('./table-format.cjs');

/**
 * DOCX `table-dimensions` family (GH #450 U2, a NEW capability like table-format / table-cell-format): set_table_dimensions -- the row heights, the column widths and the layout of ONE
 * table, in PHYSICAL units (twips), through the PUBLIC API only. The table-level look stays format_table's, the cell-level look format_table_cell's.
 *
 * LIVE evidence this rests on (prod DS word /7, disposable copies): GH #450 U1 / U1b (test/live/docx-gh450-table-dimensions-technique-probe.live.cjs).
 *   - cell.SetWidth('twips', n) stores <w:tcW w:type="dxa" w:w="n"> on that cell only; on a MERGED (gridSpan) cell an explicit width lands (the merge itself does NOT sum the covered
 *     columns); the stored width survives a fresh reopen.
 *   - the table layout setter stores <w:tblLayout w:type="fixed"> (the writer tries SetTableLayout, then SetLayout -- the first that exists).
 *   - row height: SetHeight('atLeast', n) stores <w:trHeight w:val="n"> with the hRule ATTRIBUTE OMITTED -- the OOXML default for atLeast. The public SetHeight('exact', ..) stores nothing
 *     (the documented rule set is auto | atLeast).
 * NOT PROMISED, said plainly (named, never silently dropped):
 *   - rule 'exact' (GH #450 U2 (a)): the public SetHeight('exact', ..) stores nothing, so this is now dispatched through the word /11 Bridge (docx.table.row.exactHeight.write/v1) instead,
 *     provisional on that Bridge candidate being proven on a runtime (table-exact-height-write-runtime-not-proven, named, until then).
 *   - GH #450 U2 (b): the public per-cell SetWidth('twips', ..) writes the cell's own tcW but does NOT reconcile the stored <w:tblGrid>/<w:gridCol> (U1 measured that it stays at the
 *     table's creation grid) -- under a FIXED layout a renderer follows the grid, so a tcW-only write could leave the rendered column widths unaffected. Once the word /11 Bridge
 *     (docx.table.grid.sync.write/v1) is proven on a runtime, a columnWidths request ALSO calls it, AFTER the public per-cell writes, to reconcile the grid -- a BEST-EFFORT upgrade,
 *     never a gate: on a runtime where it is not yet proven, columnWidths means exactly what it meant before this unit (tcW only, the grid left as read), never FAIL_CLOSED for it.
 *   - the in-session READ of a row height, of a cell width, of the grid and of the layout (the readers in docx-driver.cjs go through the public ToJSON() and fail CLOSED as UNOBSERVABLE
 *     on a shape they do not recognise); the 'autofit' layout value (the docs name it; U1 measured only 'fixed').
 *
 * SCOPE, NAMED: the table WIDTH (tblW) is format_table's `width`; a table whose rows do not all span the same number of grid columns (gridBefore / gridAfter), a VERTICALLY merged table (for
 * columnWidths) and a table whose row cells do not line up with the read projection are refused, named; percent / auto widths are NOT written here (twips only); the READ side
 * (read_tables dimension fields) and the rendered PDF geometry are separate units.
 *
 * Cell identity: the SAME as every table family -- `table` names ONE of the target table's cells by its normalized text (optionally with a tableAnchor); the write targets the TABLE.
 * The column widths are the LOGICAL grid columns: a cell that spans k columns (gridSpan, read from the same projection every table family uses) gets the SUM of the covered widths; every
 * row's cells are written.
 */

const FIELDS = Object.freeze(['rowHeights', 'columnWidths', 'layout', 'rowFlags']);
// GH #466 U1-G8: `rowFlags` [{ row, cantSplit }] -- the row's w:trPr/w:cantSplit. No live read (the in-session table ToJSON does not carry it) and no public setter (LIVE probe: NO_SETTER on the public row object) -> it is written through the
// word /13 Bridge (docx.table.row.cantSplit.write/v1) and judged ONLY from the SAVED package (families/table-props-stored.cjs, run by docx-write-tools.cjs): STORED-ONLY, the SAME discipline format_table's alignment uses.
const STORED_ONLY_FIELDS = Object.freeze(['rowFlags']);
// storedRowFlagsHold: INTERNAL, never in the request schema (the validator refuses it from a caller) -- set ONLY by docx-write-tools.cjs resolveStoredRowFlagsSteps() when the BEFORE package already stores every requested rowFlag
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'table', ...FIELDS, 'storedRowFlagsHold']);
// GH #450 U2 (a): 'exact' joins 'atLeast' -- the word /11 Bridge (docx.table.row.exactHeight.write/v1,
// no public-API path, GH #450 U1/U1b LIVE prod DS /7) now covers what the public SetHeight('exact', ..)
// cannot store. Dispatched through the SAME single callCommand as 'atLeast', provisional on the Bridge
// candidate being proven on a runtime (DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_ENTRIES; refuses
// table-exact-height-write-runtime-not-proven, named, until then).
const ROW_RULES = Object.freeze(['atLeast', 'exact']);
const LAYOUTS = Object.freeze(['fixed', 'autofit']);
const MAX_TWIPS = 31680;
const MAX_ITEMS = 1000;
const TOL_TWIPS = 1; // the engine stores millimetres: a twips value survives the round trip to +-1

const isPosIntMax = v => Number.isInteger(v) && v > 0 && v <= MAX_TWIPS;
const isUnobservable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;
const near = (a, b) => typeof a === 'number' && Number.isFinite(a) && Math.abs(a - b) <= TOL_TWIPS;

function validateRowHeights(list, index) {
  const where = `step ${index}: set_table_dimensions rowHeights`;
  if (!Array.isArray(list) || list.length === 0) return { ok: false, detail: `${where} must be a non-empty array of { row, height, rule }` };
  if (list.length > MAX_ITEMS) return { ok: false, detail: `${where} names too many rows (max ${MAX_ITEMS})` };
  const seen = new Set();
  const out = [];
  for (let i = 0; i < list.length; i += 1) {
    const e = list[i];
    if (!e || typeof e !== 'object' || Array.isArray(e)) return { ok: false, detail: `${where}[${i}] must be an object` };
    if (Object.keys(e).sort().join(',') !== 'height,row,rule') return { ok: false, detail: `${where}[${i}] requires exactly row, height and rule` };
    if (!Number.isInteger(e.row) || e.row < 0) return { ok: false, detail: `${where}[${i}].row must be a non-negative integer (0-based, the index read_tables returns)` };
    if (!isPosIntMax(e.height)) return { ok: false, detail: `${where}[${i}].height must be a positive integer (twips, at most ${MAX_TWIPS})` };
    if (!ROW_RULES.includes(e.rule)) return { ok: false, detail: `${where}[${i}].rule must be one of ${ROW_RULES.join(', ')}` };
    if (seen.has(e.row)) return { ok: false, detail: `${where}[${i}].row ${e.row} is named twice` };
    seen.add(e.row);
    out.push({ row: e.row, height: e.height, rule: e.rule });
  }
  return { ok: true, value: out.sort((a, b) => a.row - b.row) };
}

function validateRowFlags(list, index) {
  const where = `step ${index}: set_table_dimensions rowFlags`;
  if (!Array.isArray(list) || list.length === 0) return { ok: false, detail: `${where} must be a non-empty array of { row, cantSplit }` };
  if (list.length > MAX_ITEMS) return { ok: false, detail: `${where} names too many rows (max ${MAX_ITEMS})` };
  const seen = new Set();
  const out = [];
  for (let i = 0; i < list.length; i += 1) {
    const e = list[i];
    if (!e || typeof e !== 'object' || Array.isArray(e)) return { ok: false, detail: `${where}[${i}] must be an object` };
    if (Object.keys(e).sort().join(',') !== 'cantSplit,row') return { ok: false, detail: `${where}[${i}] requires exactly row and cantSplit` };
    if (!Number.isInteger(e.row) || e.row < 0) return { ok: false, detail: `${where}[${i}].row must be a non-negative integer (0-based, the index read_tables returns)` };
    if (typeof e.cantSplit !== 'boolean') return { ok: false, detail: `${where}[${i}].cantSplit must be a boolean` };
    if (seen.has(e.row)) return { ok: false, detail: `${where}[${i}].row ${e.row} is named twice` };
    seen.add(e.row);
    out.push({ row: e.row, cantSplit: e.cantSplit });
  }
  return { ok: true, value: out.sort((a, b) => a.row - b.row) };
}

function validateColumnWidths(list, index) {
  const where = `step ${index}: set_table_dimensions columnWidths`;
  if (!Array.isArray(list) || list.length === 0) return { ok: false, detail: `${where} must be a non-empty array of widths (twips), one per table column` };
  if (list.length > MAX_ITEMS) return { ok: false, detail: `${where} names too many columns (max ${MAX_ITEMS})` };
  for (let i = 0; i < list.length; i += 1) {
    if (!isPosIntMax(list[i])) return { ok: false, detail: `${where}[${i}] must be a positive integer (twips, at most ${MAX_TWIPS})` };
  }
  return { ok: true, value: list.slice() };
}

function validateLayout(v, index) {
  return LAYOUTS.includes(v) ? { ok: true, value: v } : { ok: false, detail: `step ${index}: set_table_dimensions layout must be one of ${LAYOUTS.join(', ')}` };
}

function plan(step, index) {
  if (step.intent !== 'set_table_dimensions') return { ok: false, detail: `step ${index}: ${step.intent} is not a set-table-dimensions intent` };
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (set_table_dimensions).${key}` };
  }
  // table.cjs's own cellSelector, quoted verbatim: `table` names ONE of the target table's cells; the write never targets that cell, only the table it is in
  const sel = cellSelector(step.table);
  if (!sel || !norm(sel.text)) return { ok: false, detail: `step ${index}: set_table_dimensions requires table: { tableCell: { text [, tableAnchor] } } (a bare { text } is accepted by the planner but not by the published schema)` };
  if (!FIELDS.some(f => step[f] !== undefined)) return { ok: false, detail: `step ${index}: set_table_dimensions requires at least one of ${FIELDS.join(', ')}` };
  const fields = {};
  if (step.rowHeights !== undefined) { const v = validateRowHeights(step.rowHeights, index); if (!v.ok) return v; fields.rowHeights = v.value; }
  if (step.columnWidths !== undefined) { const v = validateColumnWidths(step.columnWidths, index); if (!v.ok) return v; fields.columnWidths = v.value; }
  if (step.layout !== undefined) { const v = validateLayout(step.layout, index); if (!v.ok) return v; fields.layout = v.value; }
  if (step.rowFlags !== undefined) { const v = validateRowFlags(step.rowFlags, index); if (!v.ok) return v; fields.rowFlags = v.value; }
  if (step.storedRowFlagsHold !== undefined && (step.storedRowFlagsHold !== true || step.rowFlags === undefined)) return { ok: false, detail: `step ${index}: storedRowFlagsHold is internal and only valid beside rowFlags` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector: Object.freeze({ table: step.table }),
      anchorText: norm(sel.text), tableAnchor: sel.tableAnchor === null ? null : norm(sel.tableAnchor),
      fields: Object.freeze(fields), preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(step.storedRowFlagsHold === true ? { storedHolds: true } : {}),
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation ----------------------------------------------------------------------------

/** The grid columns every row spans (the sum of its cell spans); a row set that disagrees (gridBefore / gridAfter shapes) is refused, named -- it is not measured. */
function columnCount(spans) {
  let n = null;
  for (const row of spans) {
    const sum = row.reduce((a, c) => a + c, 0);
    if (n === null) n = sum;
    else if (n !== sum) return { ok: false, reason: 'table-dimensions-irregular-grid' };
  }
  return n === null || n < 1 ? { ok: false, reason: 'table-dimensions-empty-table' } : { ok: true, columns: n };
}

/** The widths each cell of one row must carry for `widths`: the SUM of the covered logical columns (a merged cell spans several). */
function expectedCellWidths(rowSpans, widths) {
  const out = [];
  let col = 0;
  for (const span of rowSpans) {
    let sum = 0;
    for (let k = 0; k < span; k += 1) sum += widths[col + k];
    out.push(sum);
    col += span;
  }
  return out;
}

/** The per-row cell spans of the target table, from the SAME html projection every table family reads; null + a named reason when the shape is not the plain rectangular one this family writes. */
function spansOf(base, dim) {
  const sp = base.grid && base.grid.spans;
  const vsp = base.grid && base.grid.vspans;
  if (!Array.isArray(sp) || sp.length !== dim.rows.length) return { ok: false, reason: 'table-dimensions-shape-mismatch' };
  if ((Array.isArray(vsp) && vsp.length) || sp.some(r => !Array.isArray(r) || r.some(c => !Array.isArray(c) || c[1] !== 1))) return { ok: false, reason: 'table-dimensions-vertical-merge-unsupported' };
  const spans = sp.map(r => r.map(c => c[0]));
  if (spans.some((r, i) => r.some(c => !Number.isInteger(c) || c < 1) || r.length !== dim.rows[i].cells.length)) return { ok: false, reason: 'table-dimensions-shape-mismatch' };
  return { ok: true, spans };
}

function rowHeightMatches(obs, want) {
  return !!obs && typeof obs === 'object' && obs.rule === want.rule && near(obs.twips, want.height);
}
function columnWidthsMatch(dim, spans, widths) {
  for (let r = 0; r < dim.rows.length; r += 1) {
    const want = expectedCellWidths(spans[r], widths);
    for (let i = 0; i < dim.rows[r].cells.length; i += 1) {
      const w = dim.rows[r].cells[i].width;
      if (isUnobservable(w) || !w || w.type !== 'dxa' || !near(w.w, want[i])) return false;
    }
  }
  return true;
}
/** GH #450 U2 (b): the stored column grid (dim.grid, twips) matches the requested widths, one entry per logical column -- the SAME tolerance every other mm<->twips sub-read uses. */
function gridMatches(dim, widths) {
  const g = dim.grid;
  if (!Array.isArray(g) || g.length !== widths.length) return false;
  for (let i = 0; i < widths.length; i += 1) { if (!near(g[i], widths[i])) return false; }
  return true;
}
function layoutMatches(dim, want) {
  if (isUnobservable(dim.layout)) return false;
  // an ABSENT tblLayout is the OOXML default, autofit
  return want === 'autofit' ? (dim.layout === null || dim.layout === 'autofit') : dim.layout === 'fixed';
}

/** Which REQUESTED axes read as UNOBSERVABLE (a missing/throwing read, never a guessed value) -- the requested sub-reads only, never the whole table. */
/**
 * GH #450 U2 (b): `gridSyncProven` is whether THIS runtime can sync the grid at all (the word /11
 * Bridge gate). An unproven runtime makes columnWidths mean exactly what it meant before this
 * unit -- tcW only -- so an unread grid does not block it there; it only joins the check once the
 * runtime can actually act on it.
 *
 * GH488 U5 (LIVE finding, item 3): an unobservable GRID must NOT by itself make
 * columnWidths unobservable (FAIL_CLOSED) on a proven runtime either -- that contradicts this
 * family's own stated rule, "a BEST-EFFORT upgrade, never a gate" (the file header above). An
 * unobservable grid still makes `gridMatches()` fail inside dimensionsState()'s `matches`
 * computation, so `done` correctly stays false when the grid cannot confirm the write -- it just
 * must not escalate to the harder "cannot even observe this axis" refusal tcW governs alone.
 */
function unobservableAxes(dim, fields) {
  const out = [];
  if (fields.rowHeights && fields.rowHeights.some(h => isUnobservable(dim.rows[h.row] && dim.rows[h.row].height))) out.push('rowHeights');
  if (fields.columnWidths && dim.rows.some(r => r.cells.some(c => isUnobservable(c.width)))) out.push('columnWidths');
  if (fields.layout !== undefined && isUnobservable(dim.layout)) out.push('layout');
  return out;
}

/**
 * Resolves WHICH table `op` names (table-format.cjs's own tableFormatState, the SAME cell-identity mechanism every table family uses), then reads that table's `dimensions`
 * from the inventory. A table-level format that cannot be read (tableFormatState) refuses here too -- the preservation proof needs it.
 */
function dimensionsState(primary, op) {
  const base = tableFormatState(primary, { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: {} });
  if (!base.ok) return base;
  const d = primary && primary.document;
  const t = Array.isArray(d && d.tables) ? d.tables[base.tableIndex] : null;
  const dim = t && t.dimensions;
  if (dim === null || dim === undefined) return { ok: false, reason: 'FAIL_CLOSED_UNSUPPORTED_SHAPE:table-dimensions-unread' };
  if (typeof dim === 'string') return { ok: false, reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:table-dimensions-unobservable:${dim}` };
  if (typeof dim !== 'object' || !Array.isArray(dim.rows)) return { ok: false, reason: 'FAIL_CLOSED_UNSUPPORTED_SHAPE:table-dimensions-malformed' };
  const names = Object.keys(op.fields);
  const f = op.fields;
  if (f.rowHeights && f.rowHeights.some(h => h.row >= dim.rows.length)) return { ok: false, reason: 'table-row-not-found' };
  if (f.rowFlags && f.rowFlags.some(h => h.row >= dim.rows.length)) return { ok: false, reason: 'table-row-not-found' };
  let spans = null;
  let columns = null;
  if (f.columnWidths) {
    const sp = spansOf(base, dim);
    if (!sp.ok) return sp;
    const cols = columnCount(sp.spans);
    if (!cols.ok) return cols;
    if (f.columnWidths.length !== cols.columns) return { ok: false, reason: 'table-column-count-mismatch', columns: cols.columns, requested: f.columnWidths.length };
    spans = sp.spans; columns = cols.columns;
  }
  // GH #450 U2 (b): once the word /11 grid-sync Bridge is proven on THIS runtime, a columnWidths
  // request also promises the stored grid; on an unproven runtime it means exactly what it meant
  // before this unit (tcW only) -- a best-effort upgrade, never a regression on an axis that
  // already worked.
  const gridSyncProven = !!(primary && primary.internalGate && primary.internalGate.tableGridSyncBridge === true);
  const matches = [];
  if (f.rowHeights) matches.push(f.rowHeights.every(h => rowHeightMatches(dim.rows[h.row].height, h)));
  if (f.columnWidths) matches.push(columnWidthsMatch(dim, spans, f.columnWidths) && (!gridSyncProven || gridMatches(dim, f.columnWidths)));
  if (f.layout !== undefined) matches.push(layoutMatches(dim, f.layout));
  const unobservable = unobservableAxes(dim, f);
  // GH #466 U1-G8: the stored-only `rowFlags` never decide `done` (no live read) -- a request that names them is NEVER satisfied-before-dispatch: the Bridge write is idempotent (alreadySet) and the saved package is the proof.
  const liveDone = matches.length > 0 && matches.every(Boolean);
  const storedOnlyAsked = names.some(n => STORED_ONLY_FIELDS.includes(n));
  const liveFields = names.filter(n => !STORED_ONLY_FIELDS.includes(n));
  return { ok: true, tableIndex: base.tableIndex, format: base.format, grid: base.grid, dimensions: dim, spans, columns, fields: names, done: liveDone && !storedOnlyAsked, liveDone, storedOnlyAsked, liveFields, unobservable, gridSyncProven };
}

// ---- classify / resolve -------------------------------------------------------------------------

function classifyCore(primary, op) {
  const s = dimensionsState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason } };
  // GH #466 U1-G8 retry: a rowFlags-ONLY step whose requested flags the BEFORE package already STORES (op.storedHolds, set by the write tool from the saved package, never by a caller) is SATISFIED before any
  // dispatch -- the existing SATISFIED path (no write, no save barrier). Anything else (another field, no hold) falls through to the ordinary state read.
  if (op.storedHolds === true && hasRowFlags(op) && Object.keys(op.fields).length === 1) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { table: s.tableIndex, fields: op.fields, proof: 'stored-before-package-holds-every-requested-rowFlag' } };
  }
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { table: s.tableIndex, fields: op.fields, proof: 'fresh-live-table-matches-every-requested-dimension' } };
  }
  if (s.unobservable.length) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:table-dimensions-field-unobservable:${s.unobservable.join(',')}` } };
  return { state: 'APPLY', evidence: { table: s.tableIndex, fields: op.fields } };
}

const hasExactRow = op => Array.isArray(op.fields.rowHeights) && op.fields.rowHeights.some(h => h.rule === 'exact');
const WRITE_GATE_REASON = 'table-exact-height-write-runtime-not-proven';
const hasRowFlags = op => Array.isArray(op.fields.rowFlags) && op.fields.rowFlags.length > 0;
const ROW_CANTSPLIT_GATE_REASON = 'table-row-cantsplit-write-runtime-not-proven';
const rowCantSplitProven = primary => !!(primary && primary.internalGate && primary.internalGate.tableRowCantSplitWriteBridge === true);

/**
 * Pending tracked changes: set_table_dimensions is NOT on the GH #479 exemption lists (those lists are LIVE-measured per intent, a GH #479 probe unit each), so the adapter's
 * blanket refusal (document-has-pending-revisions) applies -- the safe default. Joining the lists needs its own probe.
 *
 * GH #450 U2 (a): the runtime gate for an 'exact' rowHeights entry is checked FIRST, before any
 * target-matching or state-read -- the SAME gate-order fix image-alt-text-write.cjs's own classify()
 * already uses, so a not-yet-proven runtime refuses named rather than falling through to a
 * table-not-found-shaped FAIL_CLOSED that would misname the real reason. GH #450 U2 (b) has NO
 * matching gate here: a columnWidths request never refuses for the grid-sync Bridge -- on an
 * unproven runtime dimensionsState() simply does not require the grid to match (see its own
 * comment), so columnWidths falls through to the ordinary state-read exactly as before this unit.
 */
function classify(primary, op) {
  if (hasRowFlags(op) && !rowCantSplitProven(primary)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: ROW_CANTSPLIT_GATE_REASON } };
  }
  if (hasExactRow(op) && !(primary && primary.internalGate && primary.internalGate.tableExactHeightWriteBridge === true)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: WRITE_GATE_REASON } };
  }
  return classifyCore(primary, op);
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'set_table_dimensions') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (hasRowFlags(op) && !rowCantSplitProven(primary)) return { ok: false, target: null, selector, ambiguity: 'TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_NOT_PROVEN' };
  if (hasExactRow(op) && !(primary && primary.internalGate && primary.internalGate.tableExactHeightWriteBridge === true)) {
    return { ok: false, target: null, selector, ambiguity: 'TABLE_EXACT_HEIGHT_WRITE_RUNTIME_NOT_PROVEN' };
  }
  const s = dimensionsState(primary, op);
  const up = r => r.toUpperCase().replace(/[-:]/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  if (!s.done && s.unobservable.length) return { ok: false, target: null, selector, ambiguity: `TABLE_DIMENSIONS_FIELD_UNOBSERVABLE:${s.unobservable.join(',').toUpperCase()}` };
  // GH #450 U2 (b): gridSyncProven travels into the target so lower() knows, without re-reading
  // primary itself, whether THIS resolve() already proved the grid-sync Bridge -- it decides
  // whether the command also calls it.
  return { ok: true, target: { kind: 'table_dimensions', tableIndex: s.tableIndex, anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields, spans: s.spans, gridSyncProven: s.gridSyncProven }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'table_dimensions' && target.anchorText === op.anchorText && target.tableAnchor === op.tableAnchor;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'table-dimensions-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const f = target.fields;
  const fields = {};
  if (f.rowHeights) fields.rowHeights = f.rowHeights.map(h => ({ row: h.row, height: h.height, rule: h.rule }));
  if (f.columnWidths) fields.columnWidths = f.columnWidths.slice();
  if (f.layout !== undefined) fields.layout = f.layout;
  if (f.rowFlags) fields.rowFlags = f.rowFlags.map(h => ({ row: h.row, cantSplit: h.cantSplit }));
  // GH #450 U2 (a): any 'exact' rowHeights entry routes the SAME single command through the word
  // /11 Bridge too -- the prelude (bridgeTableExactHeightWrite) is injected only when this flag is
  // set, so an all-'atLeast' step stays byte-identical to before this unit.
  const needsExactHeightBridge = fields.rowHeights ? fields.rowHeights.some(h => h.rule === 'exact') : false;
  // GH #450 U2 (b): a columnWidths field ALSO routes through the word /11 grid-sync Bridge, after
  // the public per-cell writes -- but ONLY when THIS resolve() already proved the gate
  // (target.gridSyncProven, carried from dimensionsState()); on an unproven runtime the field
  // stays tcW-only, byte-identical to before this unit. A rowHeights/layout-only step never sets
  // the flag either way.
  const needsGridSyncBridge = !!fields.columnWidths && target.gridSyncProven === true;
  const meta = Object.freeze({ family: 'tableDimensions', action: 'tableDimensions', tableAnchor: target.tableAnchor, anchorText: target.anchorText, fields, spans: f.columnWidths ? target.spans : null,
    ...(needsExactHeightBridge ? { bridgeTableExactHeightWrite: true } : {}),
    ...(needsGridSyncBridge ? { bridgeTableGridSyncWrite: true } : {}),
    // GH #466 U1-G8: a rowFlags field routes the SAME single command through the word /13 row cantSplit Bridge; an all-live step stays byte-identical to before this unit.
    ...(fields.rowFlags ? { bridgeTableRowCantSplitWrite: true } : {}) });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand re-resolving the table by cell text from scratch (never a stale target): EXACTLY one table holds a cell with that text (across the optionally anchored
 * tables), else nothing is written. EVERY setter, every row index and the cell layout are checked BEFORE any write (atomic-or-nothing: a missing setter or a row whose cell count does
 * not match the planned spans aborts the whole command, never a partial write -- the discipline format_table's own command has). PUBLIC API only.
 *   widths : every cell of every row, cell.SetWidth('twips', the SUM of the columns it spans -- the spans come from the plan, read off the same projection every table family uses),
 *            THEN -- ONLY when meta.bridgeTableGridSyncWrite is true, i.e. lower() already proved
 *            the word /11 grid-sync Bridge on this runtime -- that Bridge (docx.table.grid.sync.write/v1,
 *            GH #450 U2 (b)) once, with the SAME widths, to reconcile the stored column grid
 *            (never before the per-cell writes: syncing the grid alone, with no matching tcW,
 *            would desync the two the other way). On an unproven runtime this call is skipped
 *            entirely -- byte-identical to before this unit, never a regression on tcW alone;
 *   heights: 'atLeast' through the PUBLIC row.SetHeight('atLeast', twips); 'exact' through the word
 *            /11 Bridge (docx.table.row.exactHeight.write/v1, GH #450 U2 (a)) -- the SAME single
 *            command dispatches both rule kinds, one call per row;
 *   layout : the first existing of SetTableLayout / SetLayout.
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
  const hits = tables.filter(t => cellsOf(t).some(cell => textOf(cell) === m.anchorText));
  if (hits.length !== 1) return;
  const table = hits[0];
  const f = m.fields;
  // ---- validate EVERYTHING first -- nothing is written until ALL pass ----
  const rowCount = table.GetRowsCount();
  const spans = m.spans;
  if (f.columnWidths) {
    if (!Array.isArray(spans) || spans.length !== rowCount) return;
    for (let r = 0; r < rowCount; r += 1) {
      const row = table.GetRow(r);
      if (!Array.isArray(spans[r]) || row.GetCellsCount() !== spans[r].length) return;
      for (let c = 0; c < spans[r].length; c += 1) {
        if (typeof row.GetCell(c).SetWidth !== 'function') return;
      }
      if (spans[r].reduce((a, x) => a + x, 0) !== f.columnWidths.length) return;
    }
    if (m.bridgeTableGridSyncWrite === true && typeof __eoGh450TableGridSyncWrite !== 'function') return;
  }
  if (f.rowHeights) {
    for (const h of f.rowHeights) {
      if (!Number.isInteger(h.row) || h.row < 0 || h.row >= rowCount) return;
      const row = table.GetRow(h.row);
      if (h.rule === 'atLeast') { if (typeof row.SetHeight !== 'function') return; }
      else if (h.rule === 'exact') { if (typeof __eoGh450TableExactHeightWrite !== 'function') return; }
      else return;
    }
  }
  if (f.rowFlags) {
    if (typeof __eoGh466TableRowCantSplitWrite !== 'function') return;
    for (const h of f.rowFlags) { if (!Number.isInteger(h.row) || h.row < 0 || h.row >= rowCount || typeof h.cantSplit !== 'boolean') return; }
  }
  let layoutSetter = null;
  if (f.layout !== undefined) {
    for (const name of ['SetTableLayout', 'SetLayout']) if (typeof table[name] === 'function') { layoutSetter = name; break; }
    if (!layoutSetter) return;
  }
  // ---- every precondition held -- write ----
  const tableIndex = tables.indexOf(table);
  if (f.columnWidths) {
    for (let r = 0; r < rowCount; r += 1) {
      const row = table.GetRow(r);
      let col = 0;
      for (let c = 0; c < row.GetCellsCount(); c += 1) {
        let sum = 0;
        for (let k = 0; k < spans[r][c]; k += 1) sum += f.columnWidths[col + k];
        row.GetCell(c).SetWidth('twips', sum);
        col += spans[r][c];
      }
    }
    if (m.bridgeTableGridSyncWrite === true) __eoGh450TableGridSyncWrite({ table: tableIndex, columnWidthsTwips: f.columnWidths });
  }
  if (f.rowHeights) {
    for (const h of f.rowHeights) {
      if (h.rule === 'atLeast') { const row = table.GetRow(h.row); row.SetHeight('atLeast', h.height); }
      else { __eoGh450TableExactHeightWrite({ table: tableIndex, row: h.row, heightTwips: h.height }); }
    }
  }
  if (layoutSetter) table[layoutSetter](f.layout);
  if (f.rowFlags) for (const h of f.rowFlags) __eoGh466TableRowCantSplitWrite({ table: tableIndex, row: h.row, cantSplit: h.cantSplit });
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/**
 * GH488 U8 (zero LIVE finding): on the real /11, set_table_dimensions columnWidths
 * rounds (G2, tabledim ROUND2-4) report VERIFY_CANNOT_PROVE_TERMINAL_STATE even though the
 * STORED file is correct -- the SAME "in-session read lags the write" class as G1's bridge
 * readback, but on the PRODUCT's own in-session dimensions reader this time, not the bridge.
 * Named per-field expected-vs-observed, so a LIVE window shows WHICH axis/cell disagreed and by
 * what, instead of the caller reconstructing the comparison by hand from the raw dimensionsAfter
 * dump (executor.cjs's GH #474 evidence-lifting convention, applied here).
 */
function columnWidthsDiagnosticOf(a, widths) {
  const rows = a.dimensions.rows.map((row, r) => {
    const want = expectedCellWidths(a.spans[r], widths);
    return row.cells.map((c, i) => ({ expected: want[i], observed: c.width, matches: !isUnobservable(c.width) && !!c.width && c.width.type === 'dxa' && near(c.width.w, want[i]) }));
  });
  const grid = a.gridSyncProven ? { expected: widths, observed: a.dimensions.grid, matches: gridMatches(a.dimensions, widths) } : null;
  return { rows, grid };
}
function rowHeightsDiagnosticOf(a, rowHeights) {
  return rowHeights.map(h => ({ row: h.row, expected: { rule: h.rule, height: h.height }, observed: a.dimensions.rows[h.row].height, matches: rowHeightMatches(a.dimensions.rows[h.row].height, h) }));
}
function layoutDiagnosticOf(a, layout) {
  return { expected: layout, observed: a.dimensions.layout, matches: layoutMatches(a.dimensions, layout) };
}
function fieldDiagnosticsOf(fields, a) {
  const out = {};
  if (fields.columnWidths) out.columnWidths = columnWidthsDiagnosticOf(a, fields.columnWidths);
  if (fields.rowHeights) out.rowHeights = rowHeightsDiagnosticOf(a, fields.rowHeights);
  if (fields.layout !== undefined) out.layout = layoutDiagnosticOf(a, fields.layout);
  return out;
}

/** L1: every requested dimension now reads back on the target table (the SAME extraction as classify), and did not before. */
function verifyPrimitive(op, before, after) {
  const b = dimensionsState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = dimensionsState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  // GH #466 U1-G8: a request of ONLY stored-only fields has nothing the live read can prove -- the saved-package verify decides; a mixed request judges its live fields.
  const ok = a.liveFields.length === 0 ? true : (a.storedOnlyAsked ? a.liveDone : (!b.done && a.done));
  const evidence = { table: a.tableIndex, fields: op.fields, dimensionsAfter: a.dimensions, ...(a.storedOnlyAsked ? { storedOnly: a.liveFields.length === 0 } : {}) };
  if (!ok) evidence.fieldDiagnostics = fieldDiagnosticsOf(op.fields, a);
  return { ok, evidence };
}

const keyOf = v => JSON.stringify(v === undefined ? null : v);

/**
 * L3, PRIMITIVE_INTEGRAL: the body (bodyKey, tables excluded) is unchanged; every OTHER table (rows, table-level format AND dimensions) is unchanged; in the target table the
 * table-level FORMAT (incl. the table width), every cell's text / cell-level format / paragraph count / span grid and every dimension axis the step did NOT request are
 * unchanged -- a step naming one row's height leaves every other row's height, all widths, the stored column grid and the layout as read before. The widths of the target table are
 * compared per axis: an unrequested columnWidths axis keeps every cell width AND the stored grid (GH #450 U2 (b): the grid-sync Bridge is this axis's own side effect, never an
 * unrequested one's); an unrequested rowHeights axis keeps every height; an unrequested layout keeps the layout; and the UNNAMED rows of a rowHeights step keep their height.
 */
function verifyPreservationCore(op, before, after) {
  const b = dimensionsState(before && before.primary, op);
  const a = dimensionsState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const bd = b.dimensions;
  const ad = a.dimensions;
  const changedOwnFields = [];
  const named = new Set((op.fields.rowHeights || []).map(h => h.row));
  if (bd.rows.length !== ad.rows.length) changedOwnFields.push('rows');
  else {
    if (!op.fields.rowHeights) { if (keyOf(bd.rows.map(r => r.height)) !== keyOf(ad.rows.map(r => r.height))) changedOwnFields.push('rowHeights'); }
    else if (bd.rows.some((r, i) => !named.has(i) && keyOf(r.height) !== keyOf(ad.rows[i].height))) changedOwnFields.push('rowHeights.unnamed');
    if (!op.fields.columnWidths) {
      if (keyOf(bd.rows.map(r => r.cells.map(c => c.width))) !== keyOf(ad.rows.map(r => r.cells.map(c => c.width)))) changedOwnFields.push('cellWidths');
      // GH #450 U2 (b): an unrequested columnWidths axis keeps the grid too -- a step that never asked for it must not leave the grid-sync Bridge's side effect behind.
      if (keyOf(bd.grid) !== keyOf(ad.grid)) changedOwnFields.push('grid');
    }
    if (bd.rows.some((r, i) => r.cells.length !== ad.rows[i].cells.length)) changedOwnFields.push('cellCount');
  }
  if (op.fields.layout === undefined && keyOf(bd.layout) !== keyOf(ad.layout)) changedOwnFields.push('layout');
  const sameTableLevel = keyOf(b.format) === keyOf(a.format);
  const sameGrid = keyOf(b.grid) === keyOf(a.grid);
  const bdoc = before.primary && before.primary.document;
  const adoc = after.primary && after.primary.document;
  const bTables = Array.isArray(bdoc && bdoc.tables) ? bdoc.tables : [];
  const aTables = Array.isArray(adoc && adoc.tables) ? adoc.tables : [];
  const dimsKey = (tables, except) => keyOf(tables.map((t, i) => (i === except ? null : t.dimensions)));
  const sameOtherTables = bTables.length === aTables.length && otherTablesKey(bTables, b.tableIndex) === otherTablesKey(aTables, a.tableIndex) && dimsKey(bTables, b.tableIndex) === dimsKey(aTables, a.tableIndex);
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = changedOwnFields.length === 0 && sameTableLevel && sameGrid && sameOtherTables && sameBody;
  return { ok, evidence: { changedOwnFields, tableLevelUnchanged: sameTableLevel, targetGridUnchanged: sameGrid, otherTablesUnchanged: sameOtherTables, bodyUnchanged: sameBody } };
}

/** L2: the final table holds exactly the requested dimensions. */
function wholeTaskChecks(op, finalObservation) {
  const s = dimensionsState(finalObservation.primary, op);
  return [{ name: `${op.id}: table dimensions match ${Object.keys(op.fields).join('+')}`, ok: s.ok && (s.liveFields.length === 0 ? true : s.liveDone) }];
}

// refs: none -- a dimension value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

function verifyPreservation(op, before, after) {
  return verifyPreservationCore(op, before, after);
}

module.exports = {
  FIELDS, STORED_ONLY_FIELDS, ROW_RULES, LAYOUTS, TOL_TWIPS, WRITE_GATE_REASON, ROW_CANTSPLIT_GATE_REASON,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  dimensionsState, columnCount, expectedCellWidths, hasExactRow,
};
