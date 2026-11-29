'use strict';

const { parseRange, cellsOf, rangeText } = require('../a1.cjs');
const { cellAt } = require('../inventory.cjs');
const cells = require('./cells.cjs');
const { sheetNameProblem } = require('../sheet-name.cjs');

/**
 * XLSX `replace-text` family: replace_cell_text (GH #510) -- find / replace in the TEXT of the cells of one range, through the PUBLIC
 * ApiRange.Replace(oReplaceData). The LIVE measurement (prod, main 63dc7210 + probe 2c26b92c, docs/evidence/gh510-replace-live-20261127/):
 *   - the Replace works THROUGH THE WORKBOOK SEARCH, ASYNCHRONOUSLY: the callCommand returns first and the cells change LATER (invisible in the same
 *     callCommand, invisible in an immediately following read, complete 2 s later) -- so this family's L1 is read AFTER a named settle (meta.settle,
 *     polled by the driver until the EXPECTED values read back), never on the first read
 *   - *** it acts on the ACTIVE sheet with the range ADDRESS, whatever sheet the ApiRange belongs to *** -- so the dispatch activates the TARGET
 *     sheet first (ws.SetActive()); the core's L3 then proves every OTHER cell of the workbook unchanged (a sheet changed by mistake is a FAIL)
 *   - only string What + string Replacement are accepted (anything else throws); the replacement field is `Replacement` (ReplaceWith / Replace throw)
 *   - LookAt: only "xlWhole" = whole cell; every other value (incl. 'whole', 1, 'part') is ignored = part of the cell
 *   - LookIn is IGNORED (always Formulas); ReplaceAll defaults to true and `false` does NOTHING -- the dispatch always sends ReplaceAll: true
 *   - case-INSENSITIVE by default; MatchCase: true holds the case
 *   - *** it REWRITES FORMULAS (="foo"&"x" -> ="bar"&"x") AND NUMBERS (=1+2 -> =1+9, 123 -> 193) *** -- so a match in a formula or a non-text cell is a
 *     NAMED refusal before any write, never a silent rewrite
 *   - a range outside the match, a no-match range: untouched (B1 / C1 controls in every variant)
 * Refused before the write (named): a merged area in the range; a formula or non-text cell whose text / formula matches; a matching text cell for which
 * the engine's behaviour is NOT MEASURED -- an empty replacement, a find with a wildcard character (* ? ~), a replacement that contains the find.
 * SATISFIED: no text cell of the range still changes (the retry after a success, and a find that matches nothing -- evidence `noMatch`).
 * L1: every text cell reads its EXPECTED value (computed from the read before: the replace-all, non-overlapping, left to right, case per matchCase)
 * AND every other target cell reads as before. L3: the core's all-cells comparison (every other sheet included).
 * NOT MEASURED, stated: a number whose DISPLAYED text (number format) matches while its stored value does not -- the match test uses the stored value
 * and the formula text; the after-read proves it (an unexpected change in any non-text cell fails L1/L3, never APPLIED).
 */

const INTENTS = Object.freeze(['replace_cell_text']);
const MAX_CELLS = 1000;
const MAX_TEXT = 255;
const FIELDS = Object.freeze(['intent', 'id', 'sheet', 'range', 'find', 'replace', 'matchCase', 'wholeCell']);
const SETTLE_TIMEOUT_MS = 15000;
const SETTLE_POLL_MS = 250;
const WILDCARDS = /[*?~]/;

const escapeRe = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

function plan(step, index) {
  const at = `step ${index}: replace_cell_text`;
  const unknown = Object.keys(step).filter(k => !FIELDS.includes(k));
  if (unknown.length) return { ok: false, detail: `${at} does not support field(s): ${unknown.join(', ')}` };
  const why = sheetNameProblem(step.sheet);
  if (why) return { ok: false, detail: `${at}: ${why}` };
  const g = parseRange(step.range);
  if (!g) return { ok: false, detail: `${at} requires a plain A1 range on the named sheet (no Sheet!A1)` };
  if (g.count > MAX_CELLS) return { ok: false, detail: `${at} range has ${g.count} cells, over the ${MAX_CELLS} ceiling` };
  if (typeof step.find !== 'string' || step.find === '' || step.find.length > MAX_TEXT) return { ok: false, detail: `${at}: find must be a non-empty string of at most ${MAX_TEXT} characters` };
  if (typeof step.replace !== 'string' || step.replace === '' || step.replace.length > MAX_TEXT) return { ok: false, detail: `${at}: replace must be a non-empty string of at most ${MAX_TEXT} characters (an empty replacement is not measured)` };
  if (WILDCARDS.test(step.find)) return { ok: false, detail: `${at}: find must not contain a wildcard character (* ? ~) -- the engine's wildcard handling is not measured` };
  if (step.replace.toLowerCase().includes(step.find.toLowerCase())) return { ok: false, detail: `${at}: replace must not contain the find text (the engine's repeated-match handling is not measured)` };
  for (const k of ['matchCase', 'wholeCell']) if (k in step && typeof step[k] !== 'boolean') return { ok: false, detail: `${at}: ${k} must be true or false` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: 'replace_cell_text',
      family: 'replace-text',
      selector: Object.freeze({ sheet: step.sheet, range: rangeText(g) }),
      find: step.find,
      replace: step.replace,
      matchCase: step.matchCase === true,
      wholeCell: step.wholeCell === true,
      cells: Object.freeze(cellsOf(g).map(a => Object.freeze({ a }))),
      preservationMode: 'PRIMITIVE_INTEGRAL',
    },
  };
}

/** a TEXT cell: no formula, not a number, a string value (blank is its own kind) */
const isBlank = c => c.f === '' && (c.v === null || c.v === '') && c.count === 0;
const isText = c => c.f === '' && c.count === 0 && typeof c.v === 'string' && c.v !== '';

/** does `text` match the find (case per matchCase, whole cell or part)? */
function matches(op, text) {
  const t = op.matchCase ? text : text.toLowerCase();
  const f = op.matchCase ? op.find : op.find.toLowerCase();
  return op.wholeCell ? t === f : t.includes(f);
}
/** the expected text of a text cell after the replace-all (part: non-overlapping, left to right; whole: the replacement) */
function replacedText(op, text) {
  if (!matches(op, text)) return text;
  if (op.wholeCell) return op.replace;
  return text.replace(new RegExp(escapeRe(op.find), op.matchCase ? 'g' : 'gi'), () => op.replace);
}

function gate(primary, op) {
  if (!primary || primary.format !== 'xlsx') return { ok: false, reason: 'xlsx-observation-missing' };
  if (!primary.complete) return { ok: false, reason: primary.truncated ? 'xlsx-observation-truncated' : 'xlsx-observation-unreadable-getters', unsupported: primary.unsupported };
  const s = primary.sheets.filter(x => x.name === op.selector.sheet);
  if (s.length !== 1) return { ok: false, reason: s.length > 1 ? 'xlsx-sheet-ambiguous' : 'xlsx-sheet-not-found', available: primary.sheets.map(x => x.name) };
  const found = {};
  for (const { a } of op.cells) {
    const cell = cellAt(primary, op.selector.sheet, a);
    if (!cell) return { ok: false, reason: 'xlsx-target-cell-unread', cell: a };
    if (cell.count === null) return { ok: false, reason: 'xlsx-cell-type-unreadable', cell: a };
    if (cell.merge && cell.merge !== a) return { ok: false, reason: 'xlsx-replace-in-merged-area-refused', cell: a, mergeArea: cell.merge };
    found[a] = cell;
  }
  return { ok: true, cells: found };
}

/** per cell: the kind, whether the find matches it, and for a text cell its expected value */
function readCells(g, op) {
  const out = [];
  for (const { a } of op.cells) {
    const c = g.cells[a];
    if (isBlank(c)) { out.push({ a, kind: 'blank', match: false }); continue; }
    if (isText(c)) { const exp = replacedText(op, c.v); out.push({ a, kind: 'text', match: matches(op, c.v), now: c.v, expected: exp, changes: exp !== c.v }); continue; }
    // a formula or a non-text value: the engine REWRITES these (measured) -- match on the formula text AND the stored value, both ways the engine could see
    const seen = [c.f ? c.f : null, c.f ? c.f.replace(/^=/, '') : null, c.v === null || c.v === undefined ? null : String(c.v)].filter(x => x !== null);
    out.push({ a, kind: c.f ? 'formula' : 'non-text', match: seen.some(t => matches(op, t)) });
  }
  return out;
}

function classify(primary, op) {
  const g = gate(primary, op);
  if (!g.ok) return { state: 'FAIL_CLOSED', evidence: g };
  const rows = readCells(g, op);
  const risky = rows.filter(r => (r.kind === 'formula' || r.kind === 'non-text') && r.match);
  if (risky.length) return { state: 'FAIL_CLOSED', evidence: { reason: 'xlsx-replace-would-rewrite-formula-or-non-text-cell', cells: risky.slice(0, 20).map(r => ({ cell: r.a, kind: r.kind })), count: risky.length, sheet: op.selector.sheet, range: op.selector.range } };
  const pending = rows.filter(r => r.kind === 'text' && r.changes);
  const where = { sheet: op.selector.sheet, range: op.selector.range, find: op.find, replace: op.replace };
  if (!pending.length) return { state: 'SATISFIED', evidence: { ...where, matchingTextCells: rows.filter(r => r.kind === 'text' && r.match).length, proof: 'fresh-live-no-text-cell-still-changes' } };
  return { state: 'APPLY', evidence: { ...where, pending: pending.length, cells: pending.slice(0, 20).map(r => r.a) } };
}

function resolve(primary, selector, ctx = {}) {
  const g = gate(primary, ctx.operation);
  if (!g.ok) return { ok: false, target: null, selector, ambiguity: g.reason, detail: g };
  return { ok: true, target: Object.freeze({ sheet: selector.sheet, range: selector.range, before: g.cells }) };
}

/**
 * ONE callCommand: exact-name sheet, the TARGET sheet activated (the engine acts on the active sheet), then the Replace with the measured field shape.
 * meta.settle: the driver polls this probe (a second, read-only callCommand body) until it returns { ok:true, settled:true } -- every text cell the
 * replace changes reads its expected value -- or the timeout elapses (then the dispatch is reported unsettled, and the verification decides).
 */
function lower(op, target) {
  const J = JSON.stringify;
  const before = (target && target.before) || {};
  const g = { ok: true, cells: before };
  const rows = readCells(g, op).filter(r => r.kind === 'text' && r.changes);
  const expect = Object.fromEntries(rows.map(r => [r.a, r.expected]));
  const data = { What: op.find, Replacement: op.replace, ReplaceAll: true, ...(op.wholeCell ? { LookAt: 'xlWhole' } : {}), ...(op.matchCase ? { MatchCase: true } : {}) };
  return {
    kind: 'callCommand',
    body: `
try {
  const name = ${J(op.selector.sheet)};
  const ws = Api.GetSheet(name);
  if (!ws || ws.GetName() !== name) return { ok: false, stage: 'sheet-identity' };
  if (typeof ws.SetActive !== 'function') return { ok: false, stage: 'set-active-missing' };
  ws.SetActive();
  ws.GetRange(${J(op.selector.range)}).Replace(${J(data)});
  return { ok: true, expected: ${Object.keys(expect).length} };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`,
    meta: Object.freeze({
      family: 'replace-text', action: 'replace-text', sheet: op.selector.sheet, range: op.selector.range, expected: Object.freeze({ ...expect }),
      settle: Object.freeze({
        timeoutMs: SETTLE_TIMEOUT_MS, pollMs: SETTLE_POLL_MS, expectedCells: Object.keys(expect).length,
        probe: `
try {
  const ws = Api.GetSheet(${J(op.selector.sheet)});
  if (!ws) return { ok: false, stage: 'sheet-identity' };
  const expect = ${J(expect)};
  const wrong = [];
  for (const a of Object.keys(expect)) if (String(ws.GetRange(a).GetValue()) !== expect[a]) wrong.push(a);
  return { ok: true, settled: wrong.length === 0, remaining: wrong.length };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`,
      }),
    }),
  };
}

/** L1: every text cell reads its expected value; every other target cell is as before; the changed cells are listed (the receipt) */
function verifyPrimitive(op, before, after) {
  const gb = gate(before && before.primary, op);
  const ga = gate(after && after.primary, op);
  if (!gb.ok || !ga.ok) return { ok: false, evidence: { reason: (gb.ok ? ga : gb).reason } };
  const rowsB = readCells(gb, op);
  const wrong = []; const changed = []; const unexpected = [];
  for (const r of rowsB) {
    const now = ga.cells[r.a];
    if (r.kind === 'text') {
      if (String(now.v) !== r.expected || now.f !== '') wrong.push({ cell: r.a, want: r.expected, got: now.v });
      else if (r.changes) changed.push({ cell: r.a, from: r.now, to: r.expected });
    } else if (now.f !== gb.cells[r.a].f || JSON.stringify(now.v) !== JSON.stringify(gb.cells[r.a].v)) unexpected.push({ cell: r.a, kind: r.kind });
  }
  return {
    ok: wrong.length === 0 && unexpected.length === 0,
    evidence: { sheet: op.selector.sheet, range: op.selector.range, find: op.find, replace: op.replace, affectedItems: changed.slice(0, 50).map(c => `${op.selector.sheet}!${c.cell}`), changedCells: changed.slice(0, 50), changedCount: changed.length, wrong: wrong.slice(0, 20), unexpectedChange: unexpected.slice(0, 20), proof: 'fresh-live-expected-values-after-settle' },
  };
}

/** L3: the core's all-cell comparison -- every cell outside the range, EVERY OTHER SHEET included (the engine acts on the active sheet) */
function verifyPreservation(op, before, after) { return cells.verifyPreservation(op, before, after); }

function wholeTaskChecks(op, finalObservation) {
  const g = gate(finalObservation && finalObservation.primary, op);
  if (!g.ok) return [{ name: `${op.selector.sheet}!${op.selector.range}: ${op.find} -> ${op.replace}`, ok: false, detail: { reason: g.reason } }];
  const still = readCells(g, op).filter(r => r.kind === 'text' && r.changes).map(r => r.a);
  return [{ name: `no text cell of ${op.selector.sheet}!${op.selector.range} still matches ${JSON.stringify(op.find)}`, ok: still.length === 0, detail: still.length ? { cells: still } : null }];
}

/** the target window, with the number format (a text cell read with the format tells a Text-typed '=1+1' literal from a formula) */
const windowsOf = op => [{ sheet: op.selector.sheet, range: op.selector.range, format: true }];

module.exports = { INTENTS, plan, classify, resolve, lower, verifyPrimitive, verifyPreservation, wholeTaskChecks, windowsOf, matches, replacedText, MAX_CELLS };
