'use strict';

const { norm } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');
const { tableReadWithVerticalMerges, cellSelector, scopeOf } = require('./table.cjs');
const { tableFormatState, bodyKey, otherTablesKey } = require('./table-format.cjs');

/**
 * DOCX `table-cell-format` family (GH #451 U2, a NEW capability like table-format / page-setup): format_table_cell -- the CELL-level border (colour / width / style),
 * shading and inner margin of ONE table cell. The TABLE level stays format_table's.
 *
 * LIVE evidence this rests on (prod DS /10): GH #451 U1 (docx-gh451-table-cell-format-technique-probe.live.cjs): four borders + shading + four margins land on the
 * target cell only, the neighbour cells and the table-level tblPr are untouched, also on a table-style table; GH #451 U1b (docx-gh451-u1b-cell-tcpr-merge-and-json-
 * probe.live.cjs): a later cell.SetCellPr / SetShd MERGES with the earlier tcPr (it never erases it), so this command writes ONLY the requested fields, and
 * cell.ToJSON() ROOT is the cell property object { type:'tableCellPr', shd, tcBorders, tcMar } (tcBorders renames left/right to start/end, tcMar keeps them) -- the
 * in-session read the driver (docx-driver.cjs cellFormatOf) and the inventory (cellFormat) carry for classify / verify.
 *
 * The mechanism: borders / margins through Api.CreateTableCellPr() + pr.SetCellBorder<Edge>(type, size, space, r, g, b) / pr.SetCellMargin<Edge>(twips) + ONE
 * cell.SetCellPr(pr); shading through cell.SetShd('clear', r, g, b) (a direct cell call). The 'none' border style takes size/colour 0 (measured: stored sz 0, value none).
 *
 * SCOPE, NAMED (what is NOT measured): a cell of a NESTED table, margins on a SUBSET of the edges are accepted (the calls MERGE, U1b) and proven LIVE by the U2 harness round, 
 * borders on edges other than the four cell edges (insideH / insideV are table-level), and the RENDERED precedence of the cell level over a table style (the stored
 * tcPr is proven; the render needs the DOCX->PDF path, GH #460).
 *
 * Cell identity: the SAME as every table family -- the cell's own normalized text, optionally with a tableAnchor (another cell naming exactly one table). 0 or 2+ hits
 * are a named refusal (table-cell-not-found / table-cell-ambiguous).
 */

const BORDER_EDGES = Object.freeze(['top', 'right', 'bottom', 'left']);
const MARGIN_EDGES = Object.freeze(['top', 'right', 'bottom', 'left']);
// GH #466 U1-G8: `verticalAlign` (top | center | bottom -> <w:tcPr><w:vAlign>) -- no live read (the cell's ToJSON tcPr does not carry it), so STORED-ONLY like format_table's alignment: classify always APPLYs it, L1 / L2 skip it, the saved package
// is the proof (table-props-stored.cjs storedTablePropsVerify, run by docx-write-tools.cjs). LIVE (prod DS, GH #466 U1-G7 probe): cell.SetVerticalAlign top / center / bottom each store exactly that value.
const FIELDS = Object.freeze(['borders', 'shading', 'margins', 'verticalAlign']);
const STORED_ONLY_FIELDS = Object.freeze(['verticalAlign']);
const VALIGN_VALUES = Object.freeze(['top', 'center', 'bottom']);
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', ...FIELDS]);
const COLOR_RE = /^#[0-9A-Fa-f]{6}$/;

const isPosInt = v => Number.isInteger(v) && v > 0;
const isNonNegInt = v => Number.isInteger(v) && v >= 0;
const isUnobservable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;

/** #RRGGBB -> raw { r, g, b } NUMBERS (never an Api.CreateRGBColor object -- the measured calls take raw numbers). */
function parseColor(hex) {
  const n = parseInt(hex.slice(1), 16);
  return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255 };
}

function validateBorders(borders, index) {
  const where = `step ${index}: format_table_cell borders`;
  if (!borders || typeof borders !== 'object' || Array.isArray(borders)) return { ok: false, detail: `${where} must be an object` };
  const edges = Object.keys(borders);
  if (!edges.length) return { ok: false, detail: `${where} must name at least one edge` };
  const out = {};
  for (const e of edges) {
    if (!BORDER_EDGES.includes(e)) return { ok: false, detail: `field-unsupported: step ${index} (format_table_cell).borders.${e}` };
    const v = borders[e];
    if (!v || typeof v !== 'object' || Array.isArray(v)) return { ok: false, detail: `${where}.${e} must be an object` };
    const keys = Object.keys(v).sort().join(',');
    if (v.style === 'none') {
      // 'none' is measured and forbids size/colour: the write stores sz 0 whatever was requested, so they are refused, not accepted-and-dropped
      if (keys !== 'style') return { ok: false, detail: `${where}.${e} with style 'none' must not also set size or color` };
      out[e] = { style: 'none' };
      continue;
    }
    if (keys !== 'color,size,style') return { ok: false, detail: `${where}.${e} requires all of style, size, color` };
    if (v.style !== 'single') return { ok: false, detail: `${where}.${e}.style must be 'single' or 'none' (the only measured values)` };
    if (!isPosInt(v.size)) return { ok: false, detail: `${where}.${e}.size must be a positive integer (eighths of a point)` };
    if (typeof v.color !== 'string' || !COLOR_RE.test(v.color)) return { ok: false, detail: `${where}.${e}.color must be #RRGGBB` };
    out[e] = { style: 'single', size: v.size, ...parseColor(v.color) };
  }
  return { ok: true, value: out };
}

function validateShading(color, index) {
  return typeof color === 'string' && COLOR_RE.test(color) ? { ok: true, value: parseColor(color) } : { ok: false, detail: `step ${index}: format_table_cell shading must be #RRGGBB` };
}

function validateMargins(m, index) {
  // one to four edges, like borders: the calls MERGE (GH #451 U1b), so naming a subset leaves the other edges as they were (LIVE-proven by the U2 harness round 'partial margins')
  if (!m || typeof m !== 'object' || Array.isArray(m) || !Object.keys(m).length) {
    return { ok: false, detail: `step ${index}: format_table_cell margins must be an object naming at least one of ${MARGIN_EDGES.join(', ')}` };
  }
  const out = {};
  for (const e of Object.keys(m)) {
    if (!MARGIN_EDGES.includes(e)) return { ok: false, detail: `field-unsupported: step ${index} (format_table_cell).margins.${e}` };
    if (!isNonNegInt(m[e])) return { ok: false, detail: `step ${index}: format_table_cell margins.${e} must be a non-negative integer (twips)` };
    out[e] = m[e];
  }
  return { ok: true, value: out };
}

function validateVerticalAlign(v, index) {
  return VALIGN_VALUES.includes(v) ? { ok: true, value: v } : { ok: false, detail: `step ${index}: format_table_cell verticalAlign must be one of ${VALIGN_VALUES.join(', ')}` };
}

function plan(step, index) {
  if (step.intent !== 'format_table_cell') return { ok: false, detail: `step ${index}: ${step.intent} is not a format-table-cell intent` };
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (format_table_cell).${key}` };
  }
  // the cell is named by the shared { tableCell: { text [, tableAnchor] } } form ONLY (a bare { text } is not accepted here: one way to say it)
  const raw = step.selector;
  const sel = raw && typeof raw === 'object' && Object.keys(raw).join(',') === 'tableCell' ? cellSelector(raw) : null;
  if (!sel || !norm(sel.text)) return { ok: false, detail: `step ${index}: format_table_cell requires selector: { tableCell: { text [, tableAnchor] } }` };
  if (!FIELDS.some(f => step[f] !== undefined)) return { ok: false, detail: `step ${index}: format_table_cell requires at least one of ${FIELDS.join(', ')}` };
  const fields = {};
  if (step.borders !== undefined) { const v = validateBorders(step.borders, index); if (!v.ok) return v; fields.borders = v.value; }
  if (step.shading !== undefined) { const v = validateShading(step.shading, index); if (!v.ok) return v; fields.shading = v.value; }
  if (step.margins !== undefined) { const v = validateMargins(step.margins, index); if (!v.ok) return v; fields.margins = v.value; }
  if (step.verticalAlign !== undefined) { const v = validateVerticalAlign(step.verticalAlign, index); if (!v.ok) return v; fields.verticalAlign = v.value; }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector: Object.freeze({ tableCell: raw.tableCell }),
      anchorText: norm(sel.text), tableAnchor: sel.tableAnchor === null ? null : norm(sel.tableAnchor),
      fields: Object.freeze(fields), preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation ----------------------------------------------------------------------------

function borderMatches(cf, want) {
  for (const edge of Object.keys(want)) {
    const req = want[edge];
    const obs = cf.borders[edge];
    if (isUnobservable(obs) || !obs) return false;
    if (req.style === 'none') { if (obs.value !== 'none') return false; continue; }
    if (obs.value !== req.style || obs.sz !== req.size || !obs.color || obs.color.auto !== false || obs.color.r !== req.r || obs.color.g !== req.g || obs.color.b !== req.b) return false;
  }
  return true;
}
function shadingMatches(cf, want) {
  const s = cf.shading;
  // val 'clear' is the FIXED sType constant; the fill colour is the compared value
  return !isUnobservable(s) && !!s && s.val === 'clear' && !!s.fill && s.fill.r === want.r && s.fill.g === want.g && s.fill.b === want.b;
}
function marginsMatch(cf, want) {
  for (const edge of Object.keys(want)) {
    const obs = cf.margins[edge];
    if (isUnobservable(obs) || !obs || obs.type !== 'dxa' || obs.w !== want[edge]) return false;
  }
  return true;
}
const MATCHERS = Object.freeze({ borders: borderMatches, shading: shadingMatches, margins: marginsMatch });

/** Which REQUESTED fields read as UNOBSERVABLE on this cell (sub-keys actually requested only -- an unreadable unrequested field never blocks). */
function unobservableFields(cf, fields) {
  const out = [];
  if (fields.borders && Object.keys(fields.borders).some(e => isUnobservable(cf.borders[e]))) out.push('borders');
  if (fields.shading !== undefined && isUnobservable(cf.shading)) out.push('shading');
  if (fields.margins && Object.keys(fields.margins).some(e => isUnobservable(cf.margins[e]))) out.push('margins');
  return out;
}

/**
 * Resolves WHICH cell `op` names (table.cjs's own tableReadWithVerticalMerges / scopeOf, the SAME cell-identity mechanism every table family uses), then reads that
 * cell's own `cellFormat`. A cell of a NESTED table is out of scope (not measured): named.
 */
function cellState(primary, op) {
  const read = tableReadWithVerticalMerges(primary);
  if (!read.ok) return read;
  const scope = scopeOf(read, op.tableAnchor);
  if (!scope.ok) return scope;
  const hits = scope.cells.filter(c => c.cell.text === op.anchorText);
  if (hits.length !== 1) return { ok: false, reason: hits.length ? 'table-cell-ambiguous' : 'table-cell-not-found', cells: hits.length };
  const hit = hits[0];
  if (String(hit.at).indexOf('>') >= 0) return { ok: false, reason: 'table-cell-format-nested-unsupported' };
  const cf = hit.cell.cellFormat;
  if (cf === null || cf === undefined) return { ok: false, reason: 'FAIL_CLOSED_UNSUPPORTED_SHAPE:table-cell-format-unread' };
  if (typeof cf === 'string') return { ok: false, reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:table-cell-format-unobservable:${cf}` };
  const tableIndex = parseInt(String(hit.at).split(':')[0], 10);
  const names = Object.keys(op.fields);
  // GH #466 U1-G8: the stored-only field has no live read -- it never decides `done`
  const liveNames = names.filter(f => !STORED_ONLY_FIELDS.includes(f));
  const liveDone = liveNames.length > 0 && liveNames.every(f => MATCHERS[f](cf, op.fields[f]));
  // a request that names the stored-only field is NEVER satisfied-before-dispatch (see table-format.cjs tableFormatState)
  const storedOnlyAsked = liveNames.length !== names.length;
  const done = liveDone && !storedOnlyAsked;
  const unobservable = unobservableFields(cf, op.fields);
  return { ok: true, at: hit.at, tableIndex, cellFormat: cf, done, liveDone, storedOnlyAsked, fields: names, liveFields: liveNames, unobservable };
}

// ---- classify / resolve -------------------------------------------------------------------------

function classifyCore(primary, op) {
  const s = cellState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason } };
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { cell: s.at, fields: op.fields, proof: 'fresh-live-cell-matches-every-requested-field' } };
  }
  if (s.unobservable.length) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:table-cell-format-field-unobservable:${s.unobservable.join(',')}` } };
  return { state: 'APPLY', evidence: { cell: s.at, fields: op.fields } };
}

/**
 * Pending tracked changes: format_table_cell is NOT on the GH #479 exemption lists (those lists are LIVE-measured per intent, a GH #479 probe unit each), so the adapter's
 * blanket refusal (document-has-pending-revisions) applies -- the safe default. Joining the lists needs its own probe.
 */
function classify(primary, op) {
  return classifyCore(primary, op);
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'format_table_cell') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = cellState(primary, op);
  const up = r => r.toUpperCase().replace(/[-:]/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  if (!s.done && s.unobservable.length) return { ok: false, target: null, selector, ambiguity: `TABLE_CELL_FORMAT_FIELD_UNOBSERVABLE:${s.unobservable.join(',').toUpperCase()}` };
  return { ok: true, target: { kind: 'table_cell_format', at: s.at, anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: op.fields }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'table_cell_format' && target.anchorText === op.anchorText && target.tableAnchor === op.tableAnchor;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'table-cell-format-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function loweredFields(fields) {
  const out = {};
  if (fields.borders) {
    out.borders = {};
    for (const [edge, v] of Object.entries(fields.borders)) out.borders[edge] = v.style === 'none' ? { style: 'none' } : { style: v.style, size: v.size, r: v.r, g: v.g, b: v.b };
  }
  if (fields.shading) out.shading = { r: fields.shading.r, g: fields.shading.g, b: fields.shading.b };
  if (fields.margins) out.margins = { ...fields.margins };
  if (fields.verticalAlign !== undefined) out.verticalAlign = fields.verticalAlign;
  return out;
}

function lower(op, target) {
  const meta = Object.freeze({ family: 'tableCellFormat', action: 'tableCellFormat', tableAnchor: target.tableAnchor, anchorText: target.anchorText, fields: loweredFields(target.fields) });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand, public API only, re-resolving the cell by its text from scratch (never a stale target): EXACTLY one cell with that text across the (optionally
 * anchored) tables, else nothing is written. EVERY setter the requested fields need is checked to exist BEFORE any write (atomic-or-nothing: a missing setter aborts the
 * whole command, never a partial write -- the discipline format_table's own command has). Borders and margins go into ONE ApiTableCellPr and ONE cell.SetCellPr
 * (U1b: it MERGES with the cell's existing tcPr); shading is the direct cell.SetShd. A field that is not requested is never touched.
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
  for (const t of tables) for (const cell of cellsOf(t)) if (textOf(cell) === m.anchorText) hits.push(cell);
  if (hits.length !== 1) return;
  const cell = hits[0];
  const EDGES = { top: 'Top', right: 'Right', bottom: 'Bottom', left: 'Left' };
  const needPr = !!(m.fields.borders || m.fields.margins);
  // ---- validate EVERY needed setter first -- nothing is written until ALL pass ----
  let pr = null;
  if (needPr) {
    if (typeof Api.CreateTableCellPr !== 'function' || typeof cell.SetCellPr !== 'function') return;
    pr = Api.CreateTableCellPr();
    if (!pr) return;
    if (m.fields.borders) for (const edge of Object.keys(m.fields.borders)) if (typeof pr['SetCellBorder' + EDGES[edge]] !== 'function') return;
    if (m.fields.margins) for (const edge of Object.keys(m.fields.margins)) if (typeof pr['SetCellMargin' + EDGES[edge]] !== 'function') return;
  }
  if (m.fields.shading && typeof cell.SetShd !== 'function') return;
  if (m.fields.verticalAlign !== undefined && typeof cell.SetVerticalAlign !== 'function') return;
  // ---- margins on a SUBSET of the edges: a new cell property object's partial tcMar REPLACES the cell's whole tcMar (GH #451 U2 LIVE: top 90 alone dropped right/bottom/left,
  // while borders / shading / tcMar do MERGE among each other). So the unnamed edges are read from the cell's CURRENT tcMar (cell.ToJSON(), the measured root shape) and written
  // back with the requested ones; a current edge that cannot be read as { type:'dxa', w:int } -- or an unreadable cell -- writes NOTHING (the step then fails verification, named).
  const marginWrite = {};
  if (m.fields.margins) {
    const named = Object.keys(m.fields.margins);
    for (const edge of named) marginWrite[edge] = m.fields.margins[edge];
    if (named.length < 4) {
      let cur = null;
      try { const raw = typeof cell.ToJSON === 'function' ? cell.ToJSON() : null; cur = typeof raw === 'string' ? JSON.parse(raw) : raw; } catch (e) { return; }
      if (!cur || typeof cur !== 'object') return;
      const mar = cur.tcMar && typeof cur.tcMar === 'object' ? cur.tcMar : {};
      for (const edge of ['top', 'right', 'bottom', 'left']) {
        if (named.includes(edge)) continue;
        const x = mar[edge];
        if (x === undefined || x === null) continue;
        if (typeof x !== 'object' || x.type !== 'dxa' || !Number.isInteger(x.w) || typeof pr['SetCellMargin' + EDGES[edge]] !== 'function') return;
        marginWrite[edge] = x.w;
      }
    }
  }
  // ---- every precondition held -- write the requested fields only ----
  if (needPr) {
    if (m.fields.borders) {
      for (const edge of Object.keys(m.fields.borders)) {
        const req = m.fields.borders[edge];
        if (req.style === 'none') pr['SetCellBorder' + EDGES[edge]]('none', 0, 0, 0, 0, 0);
        else pr['SetCellBorder' + EDGES[edge]]('single', req.size, 0, req.r, req.g, req.b);
      }
    }
    for (const edge of Object.keys(marginWrite)) pr['SetCellMargin' + EDGES[edge]](marginWrite[edge]);
    cell.SetCellPr(pr);
  }
  if (m.fields.shading) cell.SetShd('clear', m.fields.shading.r, m.fields.shading.g, m.fields.shading.b);
  if (m.fields.verticalAlign !== undefined) cell.SetVerticalAlign(m.fields.verticalAlign);
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: every requested field now reads back on the target cell (the SAME extraction as classify), and did not before. */
function verifyPrimitive(op, before, after) {
  const b = cellState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = cellState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  // GH #466 U1-G8: a request of ONLY the stored-only field has nothing the live read can prove -- the saved-package verify decides
  return { ok: a.liveFields.length === 0 ? true : (a.storedOnlyAsked ? a.liveDone : (!b.done && a.done)), evidence: { cell: a.at, fields: op.fields, cellFormatAfter: a.cellFormat, storedOnly: a.liveFields.length === 0 } };
}

/**
 * L3, PRIMITIVE_INTEGRAL: the body (bodyKey, tables excluded) is unchanged; every OTHER table's rows (text AND cell format) and table-level format are unchanged; in the
 * target table, every OTHER cell's format is unchanged, the TABLE-level format is unchanged, and the target cell's own NON-requested fields are unchanged (a shading-only step
 * must leave its borders / margins exactly as read before); the target table's grid (cell texts, paragraph counts, spans) is unchanged.
 */
function verifyPreservationCore(op, before, after) {
  const b = cellState(before && before.primary, op);
  const a = cellState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const requested = new Set(Object.keys(op.fields));
  const changedOwnFields = FIELDS.filter(f => !STORED_ONLY_FIELDS.includes(f)).filter(f => !requested.has(f)).filter(f => JSON.stringify(b.cellFormat[f]) !== JSON.stringify(a.cellFormat[f]));
  // margins on a subset of the edges: the UNNAMED edges are not requested either, and must read the same after (the tcMar replace trap, see commandBody)
  if (op.fields.margins) for (const e of MARGIN_EDGES) if (!(e in op.fields.margins) && JSON.stringify(b.cellFormat.margins[e]) !== JSON.stringify(a.cellFormat.margins[e])) changedOwnFields.push(`margins.${e}`);
  const rb = tableReadWithVerticalMerges(before.primary);
  const ra = tableReadWithVerticalMerges(after.primary);
  if (!rb.ok || !ra.ok) return { ok: false, evidence: { reason: 'table-read-failed' } };
  const fmtKey = cells => cells.filter(c => c.at !== b.at).map(c => [c.at, JSON.stringify(c.cell.cellFormat)]);
  const sameOtherCells = JSON.stringify(fmtKey(rb.cells.filter(c => String(c.at).split(':')[0] === String(b.tableIndex)))) === JSON.stringify(fmtKey(ra.cells.filter(c => String(c.at).split(':')[0] === String(a.tableIndex))));
  // the table-level format + the target table's grid, through table-format's own state read (reused, not re-derived)
  const probe = { anchorText: op.anchorText, tableAnchor: op.tableAnchor, fields: {} };
  const tb = tableFormatState(before.primary, probe);
  const ta = tableFormatState(after.primary, probe);
  if (!tb.ok || !ta.ok) return { ok: false, evidence: { reason: !tb.ok ? `before-${tb.reason}` : `after-${ta.reason}` } };
  const sameTableLevel = JSON.stringify(tb.format) === JSON.stringify(ta.format);
  const sameGrid = JSON.stringify(tb.grid) === JSON.stringify(ta.grid);
  const bd = before.primary && before.primary.document;
  const ad = after.primary && after.primary.document;
  const bTables = Array.isArray(bd && bd.tables) ? bd.tables : [];
  const aTables = Array.isArray(ad && ad.tables) ? ad.tables : [];
  const sameOtherTables = bTables.length === aTables.length && otherTablesKey(bTables, tb.tableIndex) === otherTablesKey(aTables, ta.tableIndex);
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = changedOwnFields.length === 0 && sameOtherCells && sameTableLevel && sameGrid && sameOtherTables && sameBody;
  return { ok, evidence: { changedOwnFields, otherCellsUnchanged: sameOtherCells, tableLevelUnchanged: sameTableLevel, targetGridUnchanged: sameGrid, otherTablesUnchanged: sameOtherTables, bodyUnchanged: sameBody } };
}

/** L2: the final cell holds exactly the requested fields. */
function wholeTaskChecks(op, finalObservation) {
  const s = cellState(finalObservation.primary, op);
  return [{ name: `${op.id}: table cell format matches ${Object.keys(op.fields).join('+')}`, ok: s.ok && (s.liveFields.length === 0 || s.liveDone) }];
}

// refs: none -- a cell format value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

function verifyPreservation(op, before, after) {
  return verifyPreservationCore(op, before, after);
}

module.exports = {
  FIELDS, BORDER_EDGES, MARGIN_EDGES,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  cellState,
};
