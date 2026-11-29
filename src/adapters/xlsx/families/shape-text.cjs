'use strict';

const cells = require('./cells.cjs');
const drawings = require('../drawings.cjs');
const shapeText = require('../shape-text.cjs');
const { sheetNameProblem } = require('../sheet-name.cjs');

/**
 * XLSX `shape-text` family: set_shape_text (GH #302 G4) -- replace the WHOLE text of one existing shape, named, with a
 * paragraph list: GetContent().RemoveAllElements() (which leaves one empty paragraph -- the G4 LIVE probe), then the same
 * write insert_shape's `text` uses (shape-text.cjs). The READ mirror and the verifier is read_drawings' `text`
 * (drawing.text.read/v1, the measured "p\r\n|q\r\n" shape).
 * Refused before the write (named): a drawing read that is incomplete, no shape of the name on the sheet (or not a shape),
 * a text the read cannot observe (the bridge capability missing on this runtime -- the write would be unverifiable).
 * SATISFIED: the shape already reads exactly this text (0 write). L1: it reads exactly this text. L3: every cell, and every
 * drawing of every sheet unchanged -- this shape with only its text changed.
 *
 * GH #433 follow-up (a user's own first LIVE call, PRE_DISPATCH REFUSED_SHAPE on a Hungarian
 * workbook): `sheet` used to carry its OWN ASCII-only regex here, duplicating -- more narrowly --
 * the shared, Unicode-letter-aware sheetNameProblem (sheet-name.cjs, L-21/2) every other family
 * already defers to; `name` was ASCII-only too, and the default shape name Hungarian Excel (and
 * read_drawings' own output) gives is "Téglalap N" -- accented, never matched. Both now accept
 * Unicode letters.
 */

const INTENTS = Object.freeze(['set_shape_text']);
const NAME = /^[\p{L}_][\p{L}\p{N}_. -]{0,99}$/u;
const FIELDS = Object.freeze(['intent', 'id', 'sheet', 'name', 'text']);

function plan(step, index) {
  const at = `step ${index}: set_shape_text`;
  const unknown = Object.keys(step).filter(k => !FIELDS.includes(k));
  if (unknown.length) return { ok: false, detail: `${at} does not support field(s): ${unknown.join(', ')}` };
  if (typeof step.sheet !== 'string') return { ok: false, detail: `${at}: sheet must be a string` };
  const sheetWhy = sheetNameProblem(step.sheet);
  if (sheetWhy) return { ok: false, detail: `${at}: sheet ${sheetWhy}` };
  if (typeof step.name !== 'string' || !NAME.test(step.name)) return { ok: false, detail: `${at}: name must be a drawing name (Unicode letters, digits, _ . - space; starting with a letter or _ -- accented letters, e.g. Hungarian, are supported)` };
  const why = shapeText.textProblem(step.text);
  if (why) return { ok: false, detail: `${at}: ${why}` };
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`,
      intent: 'set_shape_text',
      family: 'shape-text',
      selector: Object.freeze({ sheet: step.sheet, cellFree: true, claims: Object.freeze([`drawing:${step.sheet}:${step.name}`]) }),
      name: step.name,
      text: Object.freeze([...step.text]),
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
  return g.shape.text === shapeText.encode(op.text) ? { state: 'SATISFIED', evidence: { ...where, proof: 'fresh-live-shape-reads-this-text' } } : { state: 'APPLY', evidence: where };
}

function resolve(p, selector, ctx = {}) {
  const g = gate(p, ctx.operation);
  if (!g.ok) return { ok: false, target: null, selector, ambiguity: g.reason, detail: g };
  return { ok: true, target: Object.freeze({ sheet: selector.sheet, name: ctx.operation.name }) };
}

/** One callCommand: exact-name sheet, exactly one SHAPE of the name, its content cleared, the paragraphs written. */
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
  c.RemoveAllElements();
  ${shapeText.writeJs(op.text)}
  return { ok: true };
} catch (err) { return { ok: false, stage: 'threw', error: String(err) }; }
`,
    meta: Object.freeze({ family: 'shape-text', sheet: op.selector.sheet, name: op.name, text: op.text }),
  };
}

function verifyPrimitive(op, before, after) {
  const g = gate(after && after.primary, op);
  if (!g.ok) return { ok: false, evidence: { reason: g.reason, why: g.why || null } };
  const want = shapeText.encode(op.text);
  return { ok: g.shape.text === want, evidence: { sheet: op.selector.sheet, name: op.name, now: g.shape.text, want, proof: 'fresh-live-drawing.text.read' } };
}

/** L3: every cell; every drawing of every sheet -- this one with ONLY its text changed */
function verifyPreservation(op, before, after) {
  const rest = cells.verifyPreservation(op, before, after);
  if (!rest.ok && rest.evidence && rest.evidence.reason) return rest;
  const sh = op.selector.sheet;
  const draw = drawings.drawingDiffs(
    drawings.observe(before.primary.drawingReads, before.primary.sheets.map(x => x.name)),
    drawings.observe(after.primary.drawingReads, after.primary.sheets.map(x => x.name)),
    { expect: r => (r.sheet === sh && r.name === op.name ? Object.freeze({ ...r, text: shapeText.encode(op.text) }) : r) },
  );
  return { ok: rest.ok && draw.length === 0, evidence: { ...rest.evidence, drawingsKept: draw.length === 0, drawingDiffs: draw } };
}

function wholeTaskChecks(op, finalObservation) {
  const v = verifyPrimitive(op, null, finalObservation);
  return [{ name: `${op.selector.sheet}: shape ${op.name} text`, ok: v.ok, detail: v.ok ? null : v.evidence }];
}

const windowsOf = () => [];
const liveExtras = () => ({ drawingSheets: ['*'] });

module.exports = { INTENTS, plan, classify, resolve, lower, verifyPrimitive, verifyPreservation, wholeTaskChecks, windowsOf, liveExtras };
