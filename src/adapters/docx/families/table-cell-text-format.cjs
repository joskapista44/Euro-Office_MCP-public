'use strict';

const { norm } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');
const { tableReadWithVerticalMerges, cellSelector, scopeOf } = require('./table.cjs');
const { tableFormatState, bodyKey, otherTablesKey } = require('./table-format.cjs');
const { normalizeWanted } = require('./formatting.cjs');
const { PARAGRAPH_KEYS } = require('./paragraph-props-stored.cjs');

/**
 * DOCX `table-cell-text-format` family (GH #417 U1, a NEW capability next to table-cell-format): format_table_cell_text -- the CHARACTER formatting (bold / italic / underline / strike /
 * font family / font size) of the TEXT inside ONE table cell: every paragraph of the cell, or ONE `contains` span inside it. The cell's OWN properties (border / shading / margin) stay
 * format_table_cell's (GH #451); the table-style resolution is not this unit's.
 *
 * Why a NEW intent and not format_text with a tableCell selector (decision, owner of the card accepted it, GH #417 U1 probe): format_text is the body-paragraph family -- its resolver, its
 * classify / verify and its track-mode branches all read the inventory's body paragraph run list (`runs`), which a table cell does not carry; one new selector shape would have touched every
 * one of those paths. Here the cell is named by the SAME `{ tableCell: { text [, tableAnchor] } }` cell identity format_table_cell uses (table.cjs cellSelector / scopeOf, unchanged).
 *
 * LIVE evidence this rests on (prod DS, GH #417 U1 technique probe, test/live/docx-gh417-u1-cell-text-format-technique-probe.live.cjs): `paragraph.GetRange().SetBold / SetItalic / SetUnderline /
 * SetStrikeout / SetFontFamily / SetFontSize` on EVERY paragraph of a cell (also a two-paragraph cell and a merged cell) lands in the stored runs; `paragraph.Search(text, true)` inside a cell
 * paragraph + range.Set* formats ONLY the match (the stored `before ` / ` after` runs stay plain); no other cell, tblPr or outside paragraph is touched.
 *
 * WHAT THE PRODUCT CAN PROVE (GH #417 U4: the SPAN branch is RELEASED -- the cell read is now RUN-level): the driver's cell read carries, besides the per-paragraph character formats
 * (paraFormats[i].format), the per-RUN list of every paragraph (paraFormats[i].runs = [{ text, format }], the run's own run.GetRange().GetTextPr() getters; docx-driver.cjs paragraphRuns).
 *   WHOLE  (no `contains`): every requested property is read back on EVERY paragraph of the cell (L1), so a no-op is a FAILED step, and a retry on an already-formatted cell is SATISFIED.
 *   SPAN   (`contains`): the span is located in the host paragraph's RUN text (exactly once, and the runs' text must equal the paragraph text). L1 proves, from the fresh live read, that EVERY character
 *          of the span now reads every requested property, that EVERY character OUTSIDE the span (host paragraph) keeps its whole run format as before, that the span's characters keep every
 *          NOT requested property as before, and that the cell text / paragraph structure is unchanged. A retry on a cell whose span already holds the format is SATISFIED (provable now).
 *          Anything the read cannot see -- a paragraph with a non-run child (hyperlink / field), more than 60 children, a run list that does not spell the paragraph text, a read that threw --
 *          is the NAMED `span-runs-unobservable-<why>`: classify FAIL_CLOSED before any write, a verify that cannot read FAILS (never a pass on an unproven span).
 * ALIGNMENT (GH #417 U5): left / center / right / justify, a PARAGRAPH property of EVERY paragraph of the cell (WHOLE only -- with `contains` it is a named plan refusal, a span is a run range). Written on the paragraph's own
 *   ParaPr (paragraph.GetParaPr().SetJc; justify as 'both'), read back from the cell read's paragraph format (the raw GetJc() is normalised: both = justify, start / end, the numeric codes); L1 = every paragraph holds it,
 *   a retry on an aligned cell is SATISFIED. GetJc() reads the EFFECTIVE alignment (own, paragraph style or table style: LIVE-measured, GH #417 U5 round 2), so a cell that already SHOWS the alignment -- also a jc-less plain cell asked for left -- is SATISFIED with no write, by design. It can ride in ONE step with the character properties (ONE SetTextPr per paragraph range + the ParaPr).
 * Everything else is unchanged by construction AND by the L3 check: every other cell (text, paragraph formats, cell properties), the target cell's own cell properties and text, the table-level
 * format and grid, every other table and the body.
 */

// GH #466 U1-G6: + the format_text PARAGRAPH spacing / indent fields (points, spaceBefore | spaceAfter | lineSpacing | lineSpacingRule + lineHeight | indentLeft | indentRight | indentFirstLine) -- the SAME names, units, ranges and
// pairing rules as format_text (validated by formatting.cjs's own normalizeWanted, no second validator), written on EVERY paragraph's own ParaPr like `alignment` (LIVE, prod DS, GH #466 U1-G6 probe: the public paraPr setters take on a
// table-cell paragraph and store exactly), read back from the cell read's paragraph format (the SAME paragraphFormat reader as the body) and judged again from the SAVED package (paragraph-props-stored.cjs).
const KEYS = Object.freeze(['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'alignment', ...PARAGRAPH_KEYS]);
// GH #417 U5: `alignment` is a PARAGRAPH property (every paragraph of the cell; ApiParagraph.GetParaPr().SetJc -- justify is written 'both', the established write of the format_text / header-footer families)
const ALIGNMENTS = Object.freeze(['left', 'center', 'right', 'justify']);
const BOOL_KEYS = Object.freeze(['bold', 'italic', 'underline', 'strike']);
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', 'format', 'contains']);
const MAX_SPAN_PARAGRAPH_CHARS = 20000;
/**
 * Every guard of commandBody that fires BEFORE its first mutating engine call returns its name (a string) -- the SAME mechanism text.cjs's REWRITE_NO_WRITE_REASONS and the content-control value family use: the
 * driver lifts the name into the dispatch evidence (`reason`) and a dispatch that never wrote is CERTAIN not to have written. Before GH #417 U4 round 2 these were silent `return`s, so a span that matched
 * nothing was visible only in the stored file (LIVE: span-end). An exception inside the body is NOT in this list (it may follow a write).
 */
// GH #417 U4 round 8: the list is a PLAIN frozen array of EXACT names (round 7's Array subclass with a prefix-matching includes() is gone -- a type whose includes() means something else than every other array's is a
// silent trap). A measured value does NOT ride in the reason: a guard that has one returns { reason, detail } (the driver lifts `reason` for the list check and carries `detail` as dispatch `reasonDetail`).
const NO_WRITE_REASONS = Object.freeze(['table-anchor-not-single', 'cell-not-single', 'no-paragraph', 'span-search-unavailable', 'span-range-count-mismatch', 'span-range-not-located', 'span-range-ambiguous', 'span-range-search-too-wide', 'range-missing', 'setter-missing']);

function validateFormat(format, index) {
  const where = `step ${index}: format_table_cell_text format`;
  if (!format || typeof format !== 'object' || Array.isArray(format)) return { ok: false, detail: `${where} must be an object` };
  const names = Object.keys(format);
  if (!names.length) return { ok: false, detail: `${where} must name at least one of ${KEYS.join(', ')}` };
  const out = {};
  const paraRaw = {};
  for (const k of names) {
    if (PARAGRAPH_KEYS.includes(k)) { if (!KEYS.includes(k)) return { ok: false, detail: `field-unsupported: step ${index} (format_table_cell_text).format.${k}` }; paraRaw[k] = format[k]; continue; }
    if (!KEYS.includes(k)) return { ok: false, detail: `field-unsupported: step ${index} (format_table_cell_text).format.${k}` };
    const v = format[k];
    if (k === 'alignment') { if (typeof v !== 'string' || !ALIGNMENTS.includes(v)) return { ok: false, detail: `${where}.alignment must be one of ${ALIGNMENTS.join(', ')}` }; out[k] = v; }
    else if (BOOL_KEYS.includes(k)) { if (typeof v !== 'boolean') return { ok: false, detail: `${where}.${k} must be true or false` }; out[k] = v; }
    else if (k === 'fontFamily') { if (typeof v !== 'string' || !v.trim() || v.length > 64) return { ok: false, detail: `${where}.fontFamily must be a non-empty string (at most 64 characters)` }; out[k] = v; }
    else { if (typeof v !== 'number' || !Number.isFinite(v) || v < 1 || v > 400 || Math.round(v * 2) !== v * 2) return { ok: false, detail: `${where}.fontSize must be a number of points between 1 and 400 in steps of 0.5` }; out[k] = v; }
  }
  if (Object.keys(paraRaw).length) {
    const w = normalizeWanted(paraRaw);
    if (!w.ok) return { ok: false, detail: `${where}: ${w.detail}` };
    for (const k of Object.keys(w.wanted)) out[k] = w.wanted[k];
  }
  return { ok: true, value: out };
}

function plan(step, index) {
  if (step.intent !== 'format_table_cell_text') return { ok: false, detail: `step ${index}: ${step.intent} is not a format-table-cell-text intent` };
  for (const key of Object.keys(step)) if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (format_table_cell_text).${key}` };
  const raw = step.selector;
  const sel = raw && typeof raw === 'object' && Object.keys(raw).join(',') === 'tableCell' ? cellSelector(raw) : null;
  if (!sel || !norm(sel.text)) return { ok: false, detail: `step ${index}: format_table_cell_text requires selector: { tableCell: { text [, tableAnchor] } }` };
  const f = validateFormat(step.format, index);
  if (!f.ok) return f;
  let contains = null;
  // GH #417 U5: alignment is a PARAGRAPH property -- a `contains` span is a RUN range, so the two cannot be combined: named, before any read or write
  if (step.contains !== undefined && PARAGRAPH_KEYS.some(k => f.value[k] !== undefined)) return { ok: false, detail: `paragraph-field-with-contains-unsupported: step ${index} (format_table_cell_text): ${PARAGRAPH_KEYS.filter(k => f.value[k] !== undefined).join(', ')} is a paragraph property and applies to every paragraph of the cell -- it cannot be combined with contains (a span is a run range)` };
  if (step.contains !== undefined && f.value.alignment !== undefined) return { ok: false, detail: `alignment-with-contains-unsupported: step ${index} (format_table_cell_text): alignment is a paragraph property and applies to every paragraph of the cell -- it cannot be combined with contains (a span is a run range); name the alignment in a step without contains` };
  if (step.contains !== undefined) {
    if (typeof step.contains !== 'string' || !step.contains.length) return { ok: false, detail: `step ${index}: format_table_cell_text contains must be a non-empty string` };
    if (/[\t\r\n]/.test(step.contains)) return { ok: false, detail: `step ${index}: format_table_cell_text contains must not contain a tab or line break` };
    contains = step.contains;
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector: Object.freeze({ tableCell: raw.tableCell }),
      anchorText: norm(sel.text), tableAnchor: sel.tableAnchor === null ? null : norm(sel.tableAnchor),
      format: Object.freeze(f.value), contains, preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation ----------------------------------------------------------------------------

const countIn = (hay, needle) => { let n = 0; let i = 0; while ((i = hay.indexOf(needle, i)) !== -1) { n += 1; i += needle.length; } return n; };
const paraOf = cell => (Array.isArray(cell.paraFormats) ? cell.paraFormats : null);

/** GH #417 U5: the cell read carries the paragraph's raw GetJc() (String()); the stored / task names differ ('both' = justify, start / end = left / right, the numeric codes 0 right / 1 left / 2 center / 3 justify) -- ONE normalisation, null for anything else */
function normAlignment(v) {
  const t = String(v).trim().toLowerCase();
  const named = { left: 'left', start: 'left', right: 'right', end: 'right', center: 'center', centre: 'center', justify: 'justify', both: 'justify' };
  if (Object.prototype.hasOwnProperty.call(named, t)) return named[t];
  const coded = { 0: 'right', 1: 'left', 2: 'center', 3: 'justify' };
  return /^[0-3]$/.test(t) ? coded[t] : null;
}

/** does ONE observed paragraph format hold every requested property (a missing / unreadable property is NOT a match) */
function paragraphHolds(fmt, wanted) {
  if (!fmt || typeof fmt !== 'object') return false;
  for (const k of Object.keys(wanted)) {
    if (PARAGRAPH_KEYS.includes(k)) continue; // GH #466 U1-G6: stored-only (no live read of spacing / indent on a cell paragraph) -- judged from the saved package
    const v = fmt[k];
    if (v === undefined || v === null || (typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0)) return false;
    if (k === 'alignment') { if (normAlignment(v) !== wanted[k]) return false; }
    else if (k === 'fontFamily') { if (String(v).toLowerCase() !== String(wanted[k]).toLowerCase()) return false; }
    else if (v !== wanted[k]) return false;
  }
  return true;
}

/**
 * The SPAN proof from the host paragraph's RUN list (GH #417 U4): { ok, reason } | { ok: true, host, start, end, inside, outside, holds, runs }. The span is located in the RUN text (which must spell the
 * paragraph text); `inside` = per span character the NOT requested properties (JSON), `outside` = per other character its WHOLE run format (JSON) -- the L1 compares both before / after;
 * `holds` = every span character reads every requested property. A list that is not a list (the named UNOBSERVABLE string), a non-spelling run text or an over-long paragraph is NOT guessed.
 */
function spanState(paras, op) {
  const hosts = [];
  paras.forEach((p, i) => { if (countIn(String(p.text), op.contains) === 1) hosts.push(i); });
  if (hosts.length !== 1) return { ok: false, reason: 'span-host-not-single' };
  const host = hosts[0]; const p = paras[host];
  if (!Array.isArray(p.runs)) return { ok: false, reason: `span-runs-unobservable-${String(p.runs === undefined ? 'no-run-list' : p.runs).replace(/^UNOBSERVABLE:/, '').replace(/[^A-Za-z0-9-]+/g, '-').slice(0, 60)}` };
  const runsText = p.runs.map(r => String(r.text)).join('');
  if (norm(runsText) !== norm(p.text)) return { ok: false, reason: 'span-runs-unobservable-run-text-differs-from-paragraph-text' };
  if (runsText.length > MAX_SPAN_PARAGRAPH_CHARS) return { ok: false, reason: 'span-runs-unobservable-paragraph-too-long' };
  if (countIn(runsText, op.contains) !== 1) return { ok: false, reason: 'span-host-not-single' };
  const start = runsText.indexOf(op.contains); const end = start + op.contains.length;
  const wantedKeys = Object.keys(op.format);
  const inside = []; const outside = []; let holds = true; let at = 0;
  for (const r of p.runs) {
    const f = r && r.format && typeof r.format === 'object' ? r.format : {};
    for (let k = 0; k < String(r.text).length; k += 1, at += 1) {
      if (at >= start && at < end) {
        if (!paragraphHolds(f, op.format)) holds = false;
        const rest = {}; for (const key of Object.keys(f).sort()) if (!wantedKeys.includes(key)) rest[key] = f[key];
        inside.push(JSON.stringify(rest));
      } else outside.push(JSON.stringify(Object.fromEntries(Object.keys(f).sort().map(key => [key, f[key]]))));
    }
  }
  return { ok: true, host, start, end, inside, outside, holds, runs: p.runs };
}

/** Resolves WHICH cell op names (the shared cell identity), reads its paragraphs, and (SPAN) counts the `contains` occurrences across them. A nested-table cell is out of scope (named). */
function cellState(primary, op) {
  const read = tableReadWithVerticalMerges(primary);
  if (!read.ok) return read;
  const scope = scopeOf(read, op.tableAnchor);
  if (!scope.ok) return scope;
  const hits = scope.cells.filter(c => c.cell.text === op.anchorText);
  if (hits.length !== 1) return { ok: false, reason: hits.length ? 'table-cell-ambiguous' : 'table-cell-not-found', cells: hits.length };
  const hit = hits[0];
  if (String(hit.at).indexOf('>') >= 0) return { ok: false, reason: 'table-cell-text-format-nested-unsupported' };
  const paras = paraOf(hit.cell);
  if (!paras || paras.length === 0) return { ok: false, reason: 'FAIL_CLOSED_UNSUPPORTED_SHAPE:table-cell-paragraph-formats-unread' };
  const tableIndex = parseInt(String(hit.at).split(':')[0], 10);
  const occurrences = op.contains === null ? null : paras.reduce((n, p) => n + countIn(String(p.text), op.contains), 0);
  if (op.contains !== null && occurrences !== 1) return { ok: false, reason: occurrences === 0 ? 'table-cell-text-not-found' : 'table-cell-text-ambiguous', occurrences };
  let span = null;
  if (op.contains !== null) { span = spanState(paras, op); if (!span.ok) return { ok: false, reason: span.reason }; }
  // GH #466 U1-G6: the paragraph fields have NO live read (LIVE round 1: stored, but the live L1 could not read them back -> DISPATCHED_OUTCOME_UNKNOWN) -- `liveDone` judges the live-readable keys, `done` (the classify gate) is
  // never true for a request that names one: the idempotent write is repeated and the saved package judges it (paragraph-props-stored.cjs)
  const liveDone = op.contains === null ? paras.every(p => paragraphHolds(p.format, op.format)) : span.holds;
  const storedOnlyAsked = PARAGRAPH_KEYS.some(k => Object.prototype.hasOwnProperty.call(op.format, k));
  const done = liveDone && !storedOnlyAsked;
  return { ok: true, at: hit.at, tableIndex, paras, occurrences, done, liveDone, storedOnlyAsked, span, cell: hit.cell };
}

// ---- classify / resolve -------------------------------------------------------------------------

function classify(primary, op) {
  const s = cellState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, ...(s.occurrences !== undefined ? { occurrences: s.occurrences } : {}) } };
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { cell: s.at, format: op.format, proof: op.contains === null ? 'fresh-live-cell-paragraphs-match-every-requested-property' : 'fresh-live-cell-runs-cover-the-span-with-every-requested-property', ...(op.contains !== null ? { contains: op.contains } : {}) } };
  }
  return { state: 'APPLY', evidence: { cell: s.at, format: op.format, ...(op.contains !== null ? { contains: op.contains, spanProof: 'run-level-live-read' } : {}) } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'format_table_cell_text') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = cellState(primary, op);
  const up = r => r.toUpperCase().replace(/[-:]/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  return { ok: true, target: { kind: 'table_cell_text_format', at: s.at, anchorText: op.anchorText, tableAnchor: op.tableAnchor, contains: op.contains, occurrences: s.occurrences, format: op.format }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'table_cell_text_format' && target.anchorText === op.anchorText && target.tableAnchor === op.tableAnchor && target.contains === op.contains;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'table-cell-text-format-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'tableCellTextFormat', action: 'tableCellTextFormat', tableAnchor: target.tableAnchor, anchorText: target.anchorText, contains: target.contains, occurrences: target.occurrences, format: { ...target.format } });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand, public API only, re-resolving the cell by its text from scratch (never a stale target): EXACTLY one cell with that text across the (optionally anchored) tables, else
 * nothing is written. EVERY setter the requested properties need (ApiTextPr.Set*, Api.CreateTextPr, range.SetTextPr) is checked to exist BEFORE any write (atomic-or-nothing); the write is ONE SetTextPr per range (round 9). WHOLE = paragraph.GetRange() on every paragraph element of
 * the cell content; SPAN = the `contains` occurrences counted over ALL the cell's paragraphs through paragraph.Search (the count only) -- written ONLY when that live count is exactly the planned one (1), on
 * a paragraph.GetRange range LOCATED at run time (offset -1 / 0 / 1 / 2 from the text index; only an EXACT-text candidate counts -- GH #417 U4 rounds 5 / 8: a Search range carries only its FIRST setter; the GH #388 drift guard, one level down). A property that is not requested is never touched.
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
    if (tables.length !== 1) return 'table-anchor-not-single';
  }
  const hits = [];
  for (const t of tables) for (const cell of cellsOf(t)) if (textOf(cell) === m.anchorText) hits.push(cell);
  if (hits.length !== 1) return 'cell-not-single';
  const content = hits[0].GetContent();
  const paragraphs = [];
  for (let i = 0; i < content.GetElementsCount(); i += 1) { const p = content.GetElement(i); if (p && typeof p.GetClassType === 'function' && p.GetClassType() === 'paragraph') paragraphs.push(p); }
  if (!paragraphs.length) return 'no-paragraph';
  let ranges;
  if (m.contains === null) {
    ranges = paragraphs.map(p => p.GetRange());
  } else {
    ranges = [];
    // GH #417 U4 round 5 (LIVE, the own-copy write matrix of round 4): on a range that paragraph.Search returned, only the FIRST setter takes effect (a second one on the same range object, or after a fresh
    // Search, does nothing) -- the cause of the span-end failure, which writes fontSize FIRST and strike second. A range taken with paragraph.GetRange(start, end) carries EVERY setter. The span is therefore
    // WRITTEN through GetRange; Search stays only as the occurrence COUNT (exactly the planned one). Calibrated live: the paragraph's GetRange is 1-based with an end that reads back exclusive, i.e. a text index
    // AT (0-based, paragraph.GetText) is GetRange(at + 1, at + length + 1) -- and the range text is checked to be EXACTLY the span BEFORE anything is written (no tolerance for a shifted or padded range).
    const located = []; let searchHits = 0;
    for (const p of paragraphs) {
      if (typeof p.Search !== 'function') return 'span-search-unavailable';
      searchHits += (p.Search(m.contains, true) || []).length;
      const paraText = String(p.GetText(textOpts) || '');
      let from = 0; let at;
      while ((at = paraText.indexOf(m.contains, from)) !== -1) { located.push({ p, at }); from = at + m.contains.length; }
    }
    if (searchHits !== m.occurrences || located.length !== m.occurrences) return 'span-range-count-mismatch';
    for (const L of located) {
      if (typeof L.p.GetRange !== 'function') return 'range-missing';
      // GH #417 U4 round 10 (LIVE, round 9: the span across a run boundary -- candidates -1:" BOLDMID pl" | 0:"BOLDMID pla" | 1:"BOLDMID plai" | 2:"OLDMID plain"): the paragraph's GetRange positions are CURSOR
      // positions, and a run start is ONE position that carries no character. A span that crosses a run boundary therefore needs a different START and END offset (the end loses a position per boundary it
      // crosses). The range is LOCATED at run time on TWO dimensions: start offset ks in -1 .. R + 2 from the text index (round 11: the start window is run-count dependent too), END offset de in 0 .. R from the same-length end (R = the paragraph's element count
      // + 2); ONLY a candidate whose text is EXACTLY the span counts. Several exact candidates that differ only in empty boundary positions are ONE occurrence: the union range (smallest start .. largest end)
      // is read back and must be exactly the span too (the banana / ana overlap is two occurrences -> its union is longer -> span-range-ambiguous). The write goes on the union range.
      let R = 2; try { if (typeof L.p.GetElementsCount === 'function') R += Number(L.p.GetElementsCount()) || 0; } catch (e) {}
      // GH #417 U4 round 11 (LIVE, round 10): the START window is run-count dependent too -- a span that begins after SEVERAL run starts sits at a larger start offset, so ks runs -1 .. R + 2, the same
      // exact-text + union + ambiguous rules on both dimensions. The candidate count grows with R squared: it is COUNTED before any GetRange call and, above 200, the search is not run at all -- a NAMED no-write
      // reason (span-range-search-too-wide), never an unbounded loop.
      const KS = []; for (let ks = -1; ks <= R + 2; ks += 1) if (L.at + ks >= 0) KS.push(ks);
      const cands = KS.length * (R + 1);
      if (cands > 200) return { reason: 'span-range-search-too-wide', detail: 'at=' + L.at + ' R=' + R + ' cands=' + cands + ' limit=200' };
      const tried = []; const exact = [];
      for (const ks of KS) {
        const from = L.at + ks;
        const row = [];
        for (let de = 0; de <= R; de += 1) {
          let rr = null; const to = L.at + m.contains.length + ks + de;
          try { rr = L.p.GetRange(from, to); } catch (e) { row.push('threw'); continue; }
          if (!rr) { row.push('null'); continue; }
          const tx = String(rr.GetText(textOpts) || '');
          row.push(JSON.stringify(tx).slice(0, 18));
          if (tx === m.contains) exact.push({ from, to, ks, de });
        }
        tried.push(ks + ':' + row.join(','));
      }
      if (exact.length === 0) return { reason: 'span-range-not-located', detail: 'at=' + L.at + ' R=' + R + ' cands=' + cands + ' tried=' + tried.join('|') };
      const lo = Math.min(...exact.map(x => x.from)); const hi = Math.max(...exact.map(x => x.to));
      let union = null; try { union = L.p.GetRange(lo, hi); } catch (e) {}
      if (!union || String(union.GetText(textOpts) || '') !== m.contains) return { reason: 'span-range-ambiguous', detail: 'at=' + L.at + ' exact=' + exact.map(x => x.ks + '/' + x.de).join(',') + ' union=' + (union ? JSON.stringify(String(union.GetText(textOpts) || '')).slice(0, 40) : 'null') };
      ranges.push(union);
    }
  }
  // ---- validate EVERYTHING the write needs first -- nothing is written until ALL pass ----
  // GH #417 U4 round 9 (LIVE, round 8): the properties are written with ONE ApiTextPr per range -- Api.CreateTextPr() + the requested setters + range.SetTextPr(tp). Setting them one by one on a range
  // drops every setter after the first (SPAN-end, span-mid-two); ONE SetTextPr carries all six, in the stored file too. ApiTextPr.SetFontSize takes HALF-POINTS (the requested point size * 2); the range
  // setter took points -- the same call with 16 stored sz 16 (8 pt) instead of 32.
  const TEXTPR = { bold: 'SetBold', italic: 'SetItalic', underline: 'SetUnderline', strike: 'SetStrikeout', fontFamily: 'SetFontFamily', fontSize: 'SetFontSize' };
  // GH #417 U5: alignment is NOT a character property -- it is the paragraph's ParaPr (paragraph.GetParaPr().SetJc, justify written 'both'); the character keys (everything else) keep the ONE-SetTextPr write.
  const PARA_KEYS = ${JSON.stringify(PARAGRAPH_KEYS)};
  const TEXT_KEYS = Object.keys(m.format).filter(k => k !== 'alignment' && !PARA_KEYS.includes(k));
  // GH #466 U1-G6: the format_text paragraph fields -- the SAME public ParaPr calls as the body path (formatting.cjs commandBody): points * 20 twips, line * 240 for the 'auto' multiple, lineHeight * 20 for exact / atLeast
  const paraWrites = [];
  if ('spaceBefore' in m.format) paraWrites.push(['SetSpacingBefore', [m.format.spaceBefore * 20, false]]);
  if ('spaceAfter' in m.format) paraWrites.push(['SetSpacingAfter', [m.format.spaceAfter * 20, false]]);
  if ('lineSpacing' in m.format) paraWrites.push(['SetSpacingLine', [m.format.lineSpacing * 240, 'auto']]);
  if ('lineSpacingRule' in m.format) paraWrites.push(['SetSpacingLine', [Math.round(m.format.lineHeight * 20), m.format.lineSpacingRule]]);
  if ('indentLeft' in m.format) paraWrites.push(['SetIndLeft', [m.format.indentLeft * 20]]);
  if ('indentRight' in m.format) paraWrites.push(['SetIndRight', [m.format.indentRight * 20]]);
  if ('indentFirstLine' in m.format) paraWrites.push(['SetIndFirstLine', [m.format.indentFirstLine * 20]]);
  const wantAlign = Object.prototype.hasOwnProperty.call(m.format, 'alignment');
  const makeTextPr = () => { const tp = Api.CreateTextPr(); for (const k of TEXT_KEYS) tp[TEXTPR[k]](k === 'fontSize' ? 2 * m.format[k] : m.format[k]); return tp; };
  if (TEXT_KEYS.length) {
    if (typeof Api.CreateTextPr !== 'function') return 'setter-missing';
    const probeTp = Api.CreateTextPr();
    for (const k of TEXT_KEYS) if (!probeTp || typeof probeTp[TEXTPR[k]] !== 'function') return 'setter-missing';
  }
  for (const r of ranges) {
    if (!r) return 'range-missing';
    if (TEXT_KEYS.length && typeof r.SetTextPr !== 'function') return 'setter-missing';
  }
  if (wantAlign) for (const p of paragraphs) { const pp = typeof p.GetParaPr === 'function' ? p.GetParaPr() : null; if (!pp || typeof pp.SetJc !== 'function') return 'setter-missing'; }
  if (paraWrites.length) for (const p of paragraphs) { const pp = typeof p.GetParaPr === 'function' ? p.GetParaPr() : null; if (!pp) return 'setter-missing'; for (const w of paraWrites) if (typeof pp[w[0]] !== 'function') return 'setter-missing'; }
  // ---- every precondition held -- ONE SetTextPr per range, the requested properties only; the alignment on every paragraph's own ParaPr ----
  if (TEXT_KEYS.length) for (const r of ranges) r.SetTextPr(makeTextPr());
  if (wantAlign) for (const p of paragraphs) p.GetParaPr().SetJc(m.format.alignment === 'justify' ? 'both' : m.format.alignment);
  if (paraWrites.length) for (const p of paragraphs) { const pp = p.GetParaPr(); for (const w of paraWrites) pp[w[0]].apply(pp, w[1]); }
} catch (e) {
  // GH #417 U4 round 3: an exception is NAMED, not swallowed. It may follow a write (a setter that already ran), so it is NOT in NO_WRITE_REASONS -- the dispatch keeps its unconditional mutated flag -- but the
  // message reaches the dispatch evidence instead of an anonymous VERIFY_CANNOT_PROVE_TERMINAL_STATE.
  return 'exception:' + String((e && e.message) || e).slice(0, 120);
}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: WHOLE -- every paragraph of the target cell now reads every requested property, and did not before; SPAN -- the cell text / paragraph structure unchanged, EVERY span character now reads every requested property (and did not before), every character OUTSIDE the span keeps its whole run format, the span's NOT requested properties are unchanged (run-level live read). */
function verifyPrimitive(op, before, after) {
  const b = cellState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = cellState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const sameStructure = b.paras.length === a.paras.length && b.paras.every((p, i) => norm(p.text) === norm(a.paras[i].text));
  if (!sameStructure) return { ok: false, evidence: { reason: 'cell-text-or-paragraphs-changed' } };
  // GH #417 U4 round 6: `unchanged` -- the target cell's own character state (SPAN: the run lists of every paragraph, WHOLE: the paragraph formats), read fresh in AFTER, equals BEFORE. This is the SECOND
  // fact core's named-no-write certainty (uncertainty.cjs classifyDispatchAttempt) requires next to the dispatch's lifted reason: without it a named guard (span-range-text-mismatch ...) never reached the
  // receipt -- it fell through to an anonymous VERIFY_CANNOT_PROVE_TERMINAL_STATE (LIVE, round 5). Generic and independent of `ok`.
  const unchanged = op.contains !== null
    ? JSON.stringify(b.paras.map(p => p.runs)) === JSON.stringify(a.paras.map(p => p.runs))
    : JSON.stringify(b.paras.map(p => p.format)) === JSON.stringify(a.paras.map(p => p.format));
  if (op.contains !== null) {
    const sameOutside = JSON.stringify(b.span.outside) === JSON.stringify(a.span.outside);
    const sameInsideRest = JSON.stringify(b.span.inside) === JSON.stringify(a.span.inside);
    return { ok: !b.done && a.done && sameOutside && sameInsideRest, evidence: { cell: a.at, contains: op.contains, spanProof: 'run-level-live-read', spanHolds: a.done, spanHeldBefore: b.done, outsideUnchanged: sameOutside, spanOtherPropertiesUnchanged: sameInsideRest, unchanged, hostRunsAfter: a.span.runs.map(r => ({ text: r.text, format: r.format })) } };
  }
  return { ok: a.storedOnlyAsked ? a.liveDone : (!b.done && a.done), evidence: { cell: a.at, format: op.format, paragraphFormatsAfter: a.paras.map(p => p.format), unchanged } };
}

/**
 * L3, PRIMITIVE_INTEGRAL: the body (tables excluded) is unchanged; every OTHER table's rows (text AND cell format) and table-level format are unchanged; in the target table every OTHER cell's text,
 * paragraph formats and cell properties are unchanged, the TABLE-level format is unchanged, the target cell's own cell properties (tcPr) and text are unchanged, and the grid is unchanged. A SPAN step
 * additionally leaves every paragraph of the target cell except the span's host paragraph with its own format as before.
 */
function verifyPreservation(op, before, after) {
  const b = cellState(before && before.primary, op);
  const a = cellState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const rb = tableReadWithVerticalMerges(before.primary);
  const ra = tableReadWithVerticalMerges(after.primary);
  if (!rb.ok || !ra.ok) return { ok: false, evidence: { reason: 'table-read-failed' } };
  const cellKey = c => [c.at, norm(c.cell.text), JSON.stringify(c.cell.paraFormats), JSON.stringify(c.cell.cellFormat)];
  const inTable = (cells, ti) => cells.filter(c => String(c.at).split(':')[0] === String(ti));
  const othersOf = (cells, ti, at) => inTable(cells, ti).filter(c => c.at !== at).map(cellKey);
  const sameOtherCells = JSON.stringify(othersOf(rb.cells, b.tableIndex, b.at)) === JSON.stringify(othersOf(ra.cells, a.tableIndex, a.at));
  const tcb = inTable(rb.cells, b.tableIndex).find(c => c.at === b.at); const tca = inTable(ra.cells, a.tableIndex).find(c => c.at === a.at);
  const targetOwnUnchanged = !!tcb && !!tca && JSON.stringify(tcb.cell.cellFormat) === JSON.stringify(tca.cell.cellFormat) && norm(tcb.cell.text) === norm(tca.cell.text);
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
  // SPAN: the paragraphs of the target cell that do NOT hold the span keep their own paragraph format
  let spanOthersUnchanged = true;
  if (op.contains !== null) spanOthersUnchanged = b.paras.every((p, i) => String(p.text).indexOf(op.contains) !== -1 || JSON.stringify(p.format) === JSON.stringify(a.paras[i].format));
  const ok = sameOtherCells && targetOwnUnchanged && sameTableLevel && sameGrid && sameOtherTables && sameBody && spanOthersUnchanged;
  return { ok, evidence: { otherCellsUnchanged: sameOtherCells, targetCellOwnUnchanged: targetOwnUnchanged, tableLevelUnchanged: sameTableLevel, targetGridUnchanged: sameGrid, otherTablesUnchanged: sameOtherTables, bodyUnchanged: sameBody, ...(op.contains !== null ? { spanHostSiblingsUnchanged: spanOthersUnchanged } : {}) } };
}

/** L2: the final cell holds every requested property on every paragraph (WHOLE) / on every span character (SPAN, run-level). */
function wholeTaskChecks(op, finalObservation) {
  const s = cellState(finalObservation.primary, op);
  if (!s.ok) return [{ name: `${op.id}: table cell text format`, ok: false }];
  return [{ name: `${op.id}: table cell text ${op.contains === null ? 'format matches ' : 'span runs match '}${Object.keys(op.format).join('+')}`, ok: s.liveDone }];
}

// refs: none -- a character format is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = {
  KEYS,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  cellState, spanState, paragraphHolds,
  NO_WRITE_REASONS, noWriteReasons: NO_WRITE_REASONS,
};
