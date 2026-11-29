'use strict';

const cells = require('./cells.cjs');
const drawings = require('../drawings.cjs');
const { sheetNameProblem } = require('../sheet-name.cjs');

/**
 * XLSX `shape-text-replace` family: replace_shape_text (GH #433 U2, the review decision on this
 * card's own U1/U1 v2 run-level findings -- #433 U1 v2 measured para.AddText()/run.ClearContent()+
 * run.AddText() as the ONLY mechanism that works on an XLSX shape's own paragraph; ApiRange threw).
 * A PARTIAL, named-find/replace on an existing shape's text, formatting-preserving BY CONSTRUCTION:
 * every occurrence of `find` is replaced inside the SAME run that already carries it (ClearContent +
 * AddText on that run, never a fresh one), so a run's own formatting (bold/size/color/...) is
 * untouched -- unlike set_shape_text, which clears the whole shape and writes plain paragraphs.
 *
 * `expectedCount` is REQUIRED and counted across the shape's full paragraph TEXT (not per-run): the
 * caller's own proof that the find text is where they think it is, the SAME discipline replace_table_cell's
 * currentText precondition uses one level up. A mismatch (before the write; the family's own gate) is
 * FAIL_CLOSED, named, 0 dispatch.
 *
 * The ONE case this family refuses rather than guesses at: an occurrence of `find` that is NOT wholly
 * inside one run -- the run boundary falls INSIDE the search text (two adjacent runs, e.g. different
 * formatting, together spelling out the match). The command itself detects this by comparing, per
 * paragraph, the occurrence count in the paragraph's own full text against the SUM of occurrences found
 * independently inside each of its own runs; any mismatch means at least one occurrence crosses a
 * boundary, and the command returns FAIL_CLOSED (stage: 'match-spans-runs') WITHOUT mutating anything
 * -- the scan over every paragraph completes before any ClearContent/AddText runs, so a boundary-crossing
 * match anywhere in the shape blocks the whole shape's write, not just that one paragraph.
 *
 * Retry / SATISFIED: find is no longer present AND replace now occurs at least expectedCount times.
 * NAMED LIMIT (not hidden): this cannot distinguish "this operation already applied" from "the replace
 * text happened to already exist independently of this operation" -- the SAME limitation set_shape_text's
 * own text-equality retry carries, one level down.
 *
 * GH #478 (a user's own first LIVE call, PRE_DISPATCH REFUSED_SHAPE on a Hungarian workbook):
 * `sheet` used to carry its OWN ASCII-only regex here, duplicating -- more narrowly -- the shared,
 * Unicode-letter-aware sheetNameProblem (sheet-name.cjs, L-21/2) every other family already
 * defers to; `name` was ASCII-only too, and the default shape name Hungarian Excel (and
 * read_drawings' own output) gives is "Téglalap N" -- accented, never matched. Both now accept
 * Unicode letters.
 */

const INTENTS = Object.freeze(['replace_shape_text']);
const NAME = /^[\p{L}_][\p{L}\p{N}_. -]{0,99}$/u;
const FIELDS = Object.freeze(['intent', 'id', 'sheet', 'name', 'find', 'replace', 'expectedCount']);
const FIND_MAX = 500;
const REPLACE_MAX = 500;
const EXPECTED_MAX = 1000;
const CONTROL = /[\u0000-\u001F\u007F]/;

/** non-overlapping occurrence count, left to right -- the SAME scan String.prototype.split(needle) uses */
function countOccurrences(haystack, needle) {
  if (!needle) return 0;
  let n = 0;
  let i = 0;
  while (true) {
    const at = haystack.indexOf(needle, i);
    if (at < 0) break;
    n += 1;
    i = at + needle.length;
  }
  return n;
}

function plan(step, index) {
  const at = `step ${index}: replace_shape_text`;
  const unknown = Object.keys(step).filter(k => !FIELDS.includes(k));
  if (unknown.length) return { ok: false, detail: `${at} does not support field(s): ${unknown.join(', ')}` };
  if (typeof step.sheet !== 'string') return { ok: false, detail: `${at}: sheet must be a string` };
  const sheetWhy = sheetNameProblem(step.sheet);
  if (sheetWhy) return { ok: false, detail: `${at}: sheet ${sheetWhy}` };
  if (typeof step.name !== 'string' || !NAME.test(step.name)) return { ok: false, detail: `${at}: name must be a drawing name (Unicode letters, digits, _ . - space; starting with a letter or _ -- accented letters, e.g. Hungarian, are supported)` };
  if (typeof step.find !== 'string' || step.find.length < 1 || step.find.length > FIND_MAX || CONTROL.test(step.find)) return { ok: false, detail: `${at}: find must be a non-empty string of at most ${FIND_MAX} characters, with no line break or control character` };
  if (typeof step.replace !== 'string' || step.replace.length > REPLACE_MAX || CONTROL.test(step.replace)) return { ok: false, detail: `${at}: replace must be a string of at most ${REPLACE_MAX} characters, with no line break or control character` };
  if (!Number.isInteger(step.expectedCount) || step.expectedCount < 1 || step.expectedCount > EXPECTED_MAX) return { ok: false, detail: `${at}: expectedCount must be an integer between 1 and ${EXPECTED_MAX}` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: 'replace_shape_text',
      family: 'shape-text-replace',
      selector: Object.freeze({ sheet: step.sheet, cellFree: true, claims: Object.freeze([`drawing:${step.sheet}:${step.name}`]) }),
      name: step.name,
      find: step.find,
      replace: step.replace,
      expectedCount: step.expectedCount,
      cells: Object.freeze([]),
      preservationMode: 'PRIMITIVE_INTEGRAL',
    },
  };
}

const { gate } = require('./shape-text-gate.cjs');

function classify(p, op) {
  const g = gate(p, op);
  if (!g.ok) return { state: 'FAIL_CLOSED', evidence: g };
  const where = { sheet: op.selector.sheet, name: op.name };
  const findCount = countOccurrences(g.shape.text, op.find);
  const replaceCount = countOccurrences(g.shape.text, op.replace);
  if (findCount === 0) {
    if (replaceCount >= op.expectedCount) return { state: 'SATISFIED', evidence: { ...where, proof: 'fresh-live-shape-reads-no-find-and-enough-replace', findCount, replaceCount, expectedCount: op.expectedCount } };
    return { state: 'FAIL_CLOSED', evidence: { ...where, reason: 'xlsx-shape-text-find-absent-replace-insufficient', findCount, replaceCount, expectedCount: op.expectedCount } };
  }
  if (findCount !== op.expectedCount) return { state: 'FAIL_CLOSED', evidence: { ...where, reason: 'xlsx-shape-text-expected-count-mismatch', findCount, expectedCount: op.expectedCount } };
  return { state: 'APPLY', evidence: { ...where, findCount } };
}

function resolve(p, selector, ctx = {}) {
  const g = gate(p, ctx.operation);
  if (!g.ok) return { ok: false, target: null, selector, ambiguity: g.reason, detail: g };
  return { ok: true, target: Object.freeze({ sheet: selector.sheet, name: ctx.operation.name }) };
}

/**
 * One callCommand: exact-name sheet, exactly one SHAPE of the name. SCANS every paragraph/run first
 * (no mutation) -- if any occurrence of `find` spans a run boundary anywhere in the shape, returns
 * FAIL_CLOSED before touching anything. Only once the WHOLE scan is clean does it replace, run by run,
 * via ClearContent()+AddText() on each run that carries an occurrence (never a fresh run, never GetRange).
 *
 * GH #478b (LIVE finding on a real workbook: a run inside a multi-run paragraph was left unchanged
 * after a reported `ok: true`, L1 FAIL on retry, no forceSave -- the stored file stayed untouched,
 * fail-closed, but only because of that unrelated downstream guard, not because this command named
 * the failure): ClearContent()/AddText()'s own return value is now checked, and -- independently,
 * because a falsy return is not the only way this can go wrong -- the run's own text is read back
 * right after the write, WITHIN this same command, and compared to what was just written. Either
 * check failing returns a NAMED stage with the run/paragraph index and the text LENGTHS only, never
 * the text itself (the shape's content is not this diagnostic's business). `partiallyApplied: true`
 * marks a failure that happens after an EARLIER run in this same shape was already successfully
 * rewritten -- the caller must not treat a command this shape reports as "refused" as a no-op.
 */
function lower(op) {
  const J = JSON.stringify;
  return {
    kind: 'callCommand',
    body: `
try {
  const ws = Api.GetSheet(${J(op.selector.sheet)});
  if (!ws || ws.GetName() !== ${J(op.selector.sheet)}) return { ok: false, stage: 'sheet-identity' };
  const nm = d => { try { return d.GetName(); } catch (e) { return null; } };
  const all = (ws.GetAllDrawings() || []).filter(d => nm(d) === ${J(op.name)});
  const shapes = (ws.GetAllShapes() || []).filter(d => nm(d) === ${J(op.name)});
  if (all.length !== 1 || shapes.length !== 1) return { ok: false, stage: 'shape-identity', drawings: all.length, shapes: shapes.length };
  const c = shapes[0].GetContent();
  const find = ${J(op.find)};
  const replace = ${J(op.replace)};
  const textOpts = { Numbering: false, NewLineSeparator: '\\r\\n' };
  const count = (s, needle) => { let n = 0; let i = 0; while (true) { const at = s.indexOf(needle, i); if (at < 0) break; n += 1; i = at + needle.length; } return n; };
  const paraCount = typeof c.GetElementsCount === 'function' ? c.GetElementsCount() : -1;
  if (paraCount < 0) return { ok: false, stage: 'content-getelementscount-unavailable' };
  const targets = [];
  let total = 0;
  for (let pi = 0; pi < paraCount; pi += 1) {
    let p; try { p = c.GetElement(pi); } catch (e) { continue; }
    if (!p || typeof p.GetText !== 'function' || typeof p.GetElementsCount !== 'function') continue;
    const paraText = String(p.GetText(textOpts) || '');
    const fullCount = count(paraText, find);
    if (fullCount === 0) continue;
    const runCount = p.GetElementsCount();
    let perRunCount = 0;
    const paraTargets = [];
    for (let ri = 0; ri < runCount; ri += 1) {
      let run; try { run = p.GetElement(ri); } catch (e) { continue; }
      if (!run || typeof run.GetClassType !== 'function' || run.GetClassType() !== 'run' || typeof run.GetText !== 'function') continue;
      const runText = String(run.GetText(textOpts) || '');
      const rc = count(runText, find);
      if (rc > 0) { paraTargets.push({ run, runText, pi, ri }); perRunCount += rc; }
    }
    if (perRunCount !== fullCount) return { ok: false, stage: 'match-spans-runs', paragraphIndex: pi, fullCount, perRunCount };
    total += fullCount;
    for (const t of paraTargets) targets.push(t);
  }
  if (total === 0) return { ok: false, stage: 'find-not-present' };
  for (let k = 0; k < targets.length; k += 1) {
    const t = targets[k];
    const partiallyApplied = k > 0;
    const newText = t.runText.split(find).join(replace);
    let clearOk; try { clearOk = t.run.ClearContent(); } catch (e) { return { ok: false, stage: 'clearcontent-threw', error: String(e), paragraphIndex: t.pi, runIndex: t.ri, partiallyApplied }; }
    if (clearOk === false) return { ok: false, stage: 'clearcontent-refused', paragraphIndex: t.pi, runIndex: t.ri, partiallyApplied };
    let addOk; try { addOk = t.run.AddText(newText); } catch (e) { return { ok: false, stage: 'addtext-threw', error: String(e), paragraphIndex: t.pi, runIndex: t.ri, partiallyApplied }; }
    if (addOk === false) return { ok: false, stage: 'addtext-refused', paragraphIndex: t.pi, runIndex: t.ri, partiallyApplied };
    let readBack; try { readBack = String(t.run.GetText(textOpts) || ''); } catch (e) { return { ok: false, stage: 'readback-threw', error: String(e), paragraphIndex: t.pi, runIndex: t.ri, partiallyApplied }; }
    if (readBack !== newText) return { ok: false, stage: 'run-readback-mismatch', paragraphIndex: t.pi, runIndex: t.ri, expectedLength: newText.length, actualLength: readBack.length, partiallyApplied };
  }
  return { ok: true, replacedCount: total };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`,
    meta: Object.freeze({ family: 'shape-text-replace', sheet: op.selector.sheet, name: op.name, find: op.find, replace: op.replace, expectedCount: op.expectedCount }),
  };
}

function verifyPrimitive(op, before, after) {
  const g = gate(after && after.primary, op);
  if (!g.ok) return { ok: false, evidence: { reason: g.reason, why: g.why || null } };
  const findCount = countOccurrences(g.shape.text, op.find);
  const replaceCount = countOccurrences(g.shape.text, op.replace);
  const ok = findCount === 0 && replaceCount >= op.expectedCount;
  return { ok, evidence: { sheet: op.selector.sheet, name: op.name, findCount, replaceCount, expectedCount: op.expectedCount, proof: 'fresh-live-drawing.text.read' } };
}

/** L3: every cell; every drawing of every sheet -- this one with its text transformed by a literal
 * find/replace of the SAME shape (split/join -- the SAME transform the run-level write performs,
 * verified equivalent by the family's own invariant that no occurrence spans a run boundary). */
function verifyPreservation(op, before, after) {
  const rest = cells.verifyPreservation(op, before, after);
  if (!rest.ok && rest.evidence && rest.evidence.reason) return rest;
  const sh = op.selector.sheet;
  const bg = gate(before && before.primary, op);
  const expectedText = bg.ok ? bg.shape.text.split(op.find).join(op.replace) : null;
  const draw = drawings.drawingDiffs(
    drawings.observe(before.primary.drawingReads, before.primary.sheets.map(x => x.name)),
    drawings.observe(after.primary.drawingReads, after.primary.sheets.map(x => x.name)),
    { expect: r => (r.sheet === sh && r.name === op.name && expectedText !== null ? Object.freeze({ ...r, text: expectedText }) : r) },
  );
  return { ok: rest.ok && draw.length === 0, evidence: { ...rest.evidence, drawingsKept: draw.length === 0, drawingDiffs: draw } };
}

function wholeTaskChecks(op, finalObservation) {
  const v = verifyPrimitive(op, null, finalObservation);
  return [{ name: `${op.selector.sheet}: shape ${op.name} text replace`, ok: v.ok, detail: v.ok ? null : v.evidence }];
}

const windowsOf = () => [];
const liveExtras = () => ({ drawingSheets: ['*'] });

module.exports = { INTENTS, plan, classify, resolve, lower, verifyPrimitive, verifyPreservation, wholeTaskChecks, windowsOf, liveExtras, countOccurrences };
