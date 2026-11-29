'use strict';

/**
 * GH #439 U2 (offline): set_shape_position in families/shape-edit.cjs. plan / classify / verify run against fabricated
 * normalizeInventory observations; the callCommand body runs via `new Function('Api', body)(Api)` against SCRIPTED shape
 * stand-ins (no editor) -- the SAME convention gh380-docx-shape-chart-edit.test.cjs uses. What the real editor stores is
 * measured by the GH #439 U1 probe and proven by the release-acceptance harness (test/live/docx-gh439-u2-*).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

const ANCHOR = 'GH439 anchor';
const MM = 36000;

const shapeRow = (previous, over = {}) => ({ index: 0, text: 'txt', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, drawingType: 'anchor', wrapType: 'none', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 5 * MM, vRel: 'page', vAlign: null, vOffset: 5 * MM, ...over });
const obs = (shapes, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes, charts: [] } }) });

const STEP = Object.freeze({ intent: 'set_shape_position', selector: { afterParagraph: ANCHOR }, horizontal: { relativeTo: 'page', offsetEmu: 25 * MM }, vertical: { relativeTo: 'page', offsetEmu: 40 * MM } });
const ALIGN_STEP = Object.freeze({ ...STEP, horizontal: { relativeTo: 'margin', align: 'center' }, vertical: { relativeTo: 'page', align: 'bottom' } });
const plan = step => { const p = se.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };

// ---- plan -------------------------------------------------------------------------------------

test('plan: offset and align forms (mixed per axis too), selector defaulted, frozen axes', () => {
  const op = plan(STEP);
  assert.deepEqual(op.selector, { afterParagraph: ANCHOR, ordinal: 1 });
  assert.deepEqual(op.horizontal, { relativeTo: 'page', offsetEmu: 25 * MM });
  assert.equal(Object.isFrozen(op.horizontal), true);
  assert.deepEqual(plan(ALIGN_STEP).vertical, { relativeTo: 'page', align: 'bottom' });
  const mixed = plan({ ...STEP, horizontal: { relativeTo: 'column', offsetEmu: -3 * MM }, vertical: { relativeTo: 'paragraph', align: 'top' } });
  assert.deepEqual([mixed.horizontal.offsetEmu, mixed.vertical.align], [-3 * MM, 'top']);
  assert.equal(plan({ ...STEP, selector: { afterParagraph: ANCHOR, ordinal: 2 } }).selector.ordinal, 2);
});

test('plan: refuses both-forms, neither-form, unmeasured frames/aligns (inside/outside/character/line), range, extra and missing fields', () => {
  const no = over => { const r = se.plan({ ...STEP, ...over }, 0); assert.equal(r.ok, false, JSON.stringify(over)); return r.detail; };
  no({ horizontal: { relativeTo: 'page', offsetEmu: 1, align: 'left' } });                 // BOTH forms on one axis
  no({ horizontal: { relativeTo: 'page' } });                                              // NEITHER form
  no({ horizontal: { relativeTo: 'character', offsetEmu: 1 } });                           // unmeasured frame
  no({ horizontal: { relativeTo: 'margin', align: 'inside' } });                           // inside / outside not measured
  no({ horizontal: { relativeTo: 'margin', align: 'outside' } });
  no({ vertical: { relativeTo: 'line', offsetEmu: 0 } });
  no({ vertical: { relativeTo: 'column', offsetEmu: 0 } });                                // column is a horizontal frame
  no({ horizontal: { relativeTo: 'paragraph', offsetEmu: 0 } });                           // paragraph is a vertical frame
  no({ vertical: { relativeTo: 'page', align: 'left' } });                                 // left is not a vertical align
  no({ horizontal: { relativeTo: 'page', offsetEmu: 1.5 } });                              // not an integer
  no({ horizontal: { relativeTo: 'page', offsetEmu: 400 * MM + 1 } });
  no({ horizontal: { relativeTo: 'page', offsetEmu: -400 * MM - 1 } });
  no({ horizontal: { relativeTo: 'page', offsetEmu: 1, extra: 1 } });
  no({ horizontal: undefined });
  no({ vertical: undefined });
  no({ extra: 1 });
  no({ selector: { afterParagraph: ANCHOR, extra: 1 } });
  no({ selector: { afterParagraph: '' } });
  assert.match(no({ horizontal: { relativeTo: 'page', offsetEmu: 1, align: 'left' } }), /horizontal must be exactly/);
  assert.equal(se.plan({ ...STEP, horizontal: { relativeTo: 'page', offsetEmu: 400 * MM } }, 0).ok, true, 'the +-400 mm bound itself is measured (off-page)');
});

// ---- classify / verify ------------------------------------------------------------------------

test('classify: APPLY on a different position, SATISFIED on the exact one (offset +-1 EMU, align string), nothing else', () => {
  const op = plan(STEP);
  const at = (h, v) => obs([shapeRow(ANCHOR, { hRel: 'page', hOffset: h, vRel: 'page', vOffset: v })]).primary;
  assert.equal(se.classify(at(5 * MM, 5 * MM), op).state, 'APPLY');
  assert.equal(se.classify(at(25 * MM, 40 * MM), op).state, 'SATISFIED');
  assert.equal(se.classify(at(25 * MM - 1, 40 * MM + 1), op).state, 'SATISFIED', '+-1 EMU: the live read rounds a fractional offset');
  assert.equal(se.classify(at(25 * MM - 2, 40 * MM), op).state, 'APPLY', 'two EMU is a real difference');
  const al = plan(ALIGN_STEP);
  const alignedRow = { hRel: 'margin', hAlign: 'center', hOffset: null, vRel: 'page', vAlign: 'bottom', vOffset: null };
  // an align axis is never judged on the read-back string (a stored top reads back as outside): never SATISFIED, always re-written
  assert.equal(se.classify(obs([shapeRow(ANCHOR, alignedRow)]).primary, al).state, 'APPLY');
  assert.equal(se.positionMatches(shapeRow(ANCHOR, alignedRow), al), true, 'verify checks the frame only for an align axis');
  assert.equal(se.positionMatches(shapeRow(ANCHOR, { ...alignedRow, hRel: 'page' }), al), false);
  assert.equal(se.classify(obs([shapeRow(ANCHOR, { ...alignedRow, hRel: 'page' })]).primary, al).state, 'APPLY', 'the frame is part of the position');
  // an offset request is not satisfied by a shape that is ALIGNED (align string present)
  assert.equal(se.classify(obs([shapeRow(ANCHOR, { hRel: 'page', hAlign: 'left', hOffset: 25 * MM, vRel: 'page', vOffset: 40 * MM })]).primary, op).state, 'APPLY');
});

test('classify: an INLINE shape is refused NAMED, an unreadable position field fails closed, 0 / 2+ chain hits keep the existing reasons', () => {
  const op = plan(STEP);
  const inline = se.classify(obs([shapeRow(ANCHOR, { drawingType: 'inline', hRel: null, hOffset: null, vRel: null, vOffset: null })]).primary, op);
  assert.equal(inline.state, 'FAIL_CLOSED');
  assert.equal(inline.evidence.reason, 'shape-position-requires-floating-source');
  const unreadable = se.classify(obs([shapeRow(ANCHOR, { hOffset: 'UNOBSERVABLE:x' })]).primary, op);
  assert.equal(unreadable.state, 'FAIL_CLOSED');
  assert.equal(unreadable.evidence.reason, 'shape-edit-position-unreadable');
  assert.equal(se.classify(obs([]).primary, op).state, 'FAIL_CLOSED');
  const two = obs([shapeRow(ANCHOR), shapeRow(ANCHOR)], `<p>${ANCHOR}</p>`);
  assert.equal(se.classify(two.primary, op).evidence.reason, 'shape-edit-drawing-chain-ambiguous');
});

test('verifyPrimitive / wholeTaskChecks: judged on the FRESH read, +-1 EMU on an offset', () => {
  const op = plan(STEP);
  const rowAt = (h, v) => obs([shapeRow(ANCHOR, { hOffset: h, vOffset: v })]);
  assert.equal(se.verifyPrimitive(op, rowAt(5 * MM, 5 * MM), rowAt(25 * MM, 40 * MM)).ok, true);
  assert.equal(se.verifyPrimitive(op, rowAt(5 * MM, 5 * MM), rowAt(25 * MM + 1, 40 * MM - 1)).ok, true);
  assert.equal(se.verifyPrimitive(op, rowAt(5 * MM, 5 * MM), rowAt(5 * MM, 5 * MM)).ok, false, 'the shape did not move');
  assert.equal(se.wholeTaskChecks(op, rowAt(25 * MM, 40 * MM))[0].ok, true);
  assert.equal(se.wholeTaskChecks(op, rowAt(0, 0))[0].ok, false);
});

test('verifyPreservation: another shape moving (or the body changing) fails L3; only the target may change', () => {
  const op = plan(STEP);
  const other = over => shapeRow('other anchor', { text: 'other', ...over });
  const before = obs([shapeRow(ANCHOR), other()], `<p>${ANCHOR}</p><p>other anchor</p>`);
  const goodAfter = obs([shapeRow(ANCHOR, { hOffset: 25 * MM, vOffset: 40 * MM }), other()], `<p>${ANCHOR}</p><p>other anchor</p>`);
  assert.equal(se.verifyPreservation(op, before, goodAfter).ok, true);
  const witnessMoved = obs([shapeRow(ANCHOR, { hOffset: 25 * MM, vOffset: 40 * MM }), other({ hOffset: 99 })], `<p>${ANCHOR}</p><p>other anchor</p>`);
  assert.equal(se.verifyPreservation(op, before, witnessMoved).ok, false);
});

// ---- the callCommand body ---------------------------------------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });
const frameJson = (f, w) => ({ relativeFrom: w.relativeTo, ...(w.align !== undefined ? { align: w.align } : { posOffset: w.offsetEmu + f }) });

/** a scripted floating shape: the setters record their calls and (unless `broken`) store what they were given, so the in-body read-back is real */
function shapeObj(calls, { drawingType = 'anchor', returns = {}, stores = true, drift = 0 } = {}) {
  const pos = { positionH: { relativeFrom: 'page', posOffset: 5 * MM }, positionV: { relativeFrom: 'page', posOffset: 5 * MM } };
  const setter = (name, axis, kind) => (rel, val) => {
    calls.push(`${name}(${rel},${val})`);
    if (returns[name] !== undefined) return returns[name];
    if (stores && drawingType === 'anchor') pos[axis] = kind === 'align' ? { relativeFrom: rel, align: val } : { relativeFrom: rel, posOffset: val + drift };
    return true;
  };
  return {
    GetClassType: () => 'shape',
    ToJSON: () => JSON.stringify({ drawingType, ...pos }),
    SetHorPosition: setter('SetHorPosition', 'positionH', 'offset'), SetVerPosition: setter('SetVerPosition', 'positionV', 'offset'),
    SetHorAlign: setter('SetHorAlign', 'positionH', 'align'), SetVerAlign: setter('SetVerAlign', 'positionV', 'align'),
  };
}
const apiWith = shape => ({ GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [shape])][i] }) });
const body = op => se.lower(op, sel).body;

test('body: offset form calls SetHorPosition + SetVerPosition with the exact EMU, then confirms the position from the shape itself', () => {
  const calls = []; const shape = shapeObj(calls);
  assert.deepEqual(run(body(plan(STEP)), apiWith(shape)), { ok: true });
  assert.deepEqual(calls, [`SetHorPosition(page,${25 * MM})`, `SetVerPosition(page,${40 * MM})`]);
});

test('body: align form calls SetHorAlign / SetVerAlign, and a mixed request calls one of each', () => {
  const calls = []; assert.deepEqual(run(body(plan(ALIGN_STEP)), apiWith(shapeObj(calls))), { ok: true });
  assert.deepEqual(calls, ['SetHorAlign(margin,center)', 'SetVerAlign(page,bottom)']);
  const calls2 = [];
  const mixed = plan({ ...STEP, horizontal: { relativeTo: 'margin', offsetEmu: -5 * MM }, vertical: { relativeTo: 'page', align: 'center' } });
  assert.deepEqual(run(body(mixed), apiWith(shapeObj(calls2))), { ok: true });
  assert.deepEqual(calls2, [`SetHorPosition(margin,${-5 * MM})`, 'SetVerAlign(page,center)']);
});

test('body: an INLINE shape never reaches a setter (it would answer true and store nothing)', () => {
  const calls = []; const ret = run(body(plan(STEP)), apiWith(shapeObj(calls, { drawingType: 'inline' })));
  assert.deepEqual(ret, { ok: false, reason: 'shape-inline-live' });
  assert.deepEqual(calls, []);
});

test('body: a setter that returns false is a failed write, NEVER a silent success; the vertical setter is not called after a horizontal failure', () => {
  const calls = []; const ret = run(body(plan(STEP)), apiWith(shapeObj(calls, { returns: { SetHorPosition: false } })));
  assert.deepEqual(ret, { ok: false, reason: 'setter-false-horizontal' });
  assert.deepEqual(calls, [`SetHorPosition(page,${25 * MM})`]);
  const calls2 = []; assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj(calls2, { returns: { SetVerPosition: false } }))), { ok: false, reason: 'setter-false-vertical' });
});

test('body: the anchor is RE-CHECKED after the setters -- a setter that answers true but stores nothing is not reported as ok; a +-1 EMU live rounding is', () => {
  const calls = []; assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj(calls, { stores: false }))), { ok: false, reason: 'position-not-applied-live' });
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { drift: -1 }))), { ok: true }, 'the live ToJSON read rounds a fractional offset by one EMU');
  assert.deepEqual(run(body(plan(STEP)), apiWith(shapeObj([], { drift: 2 }))), { ok: false, reason: 'position-not-applied-live' }, 'two EMU is a real difference');
});

test('body: a missing setter / a drifted selector touch nothing', () => {
  const calls = []; const shape = shapeObj(calls); delete shape.SetVerAlign;
  assert.deepEqual(run(body(plan(ALIGN_STEP)), apiWith(shape)), { ok: false, reason: 'no-position-setter' });
  const miss = se.lower(plan({ ...STEP, selector: { afterParagraph: ANCHOR, ordinal: 2 } }), { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 2 });
  const calls2 = []; assert.equal(run(miss.body, apiWith(shapeObj(calls2))).ok, false);
  assert.deepEqual(calls2, []);
  assert.doesNotThrow(() => new Function('Api', body(plan(STEP))));
});

// ---- schema / registration --------------------------------------------------------------------

test('schema: the published step schema accepts exactly one of offset | align per axis and refuses the rest pre-dispatch', () => {
  const problem = s => check(D.DOCX_STEP_SCHEMAS.set_shape_position, s, 'step');
  for (const s of [STEP, ALIGN_STEP, { ...STEP, id: 'a', selector: { afterParagraph: ANCHOR, ordinal: 2 } }, { ...STEP, horizontal: { relativeTo: 'column', offsetEmu: -1 } }]) assert.equal(problem(s), null, JSON.stringify(s));
  const bad = [
    { ...STEP, horizontal: { relativeTo: 'page', offsetEmu: 1, align: 'left' } }, { ...STEP, horizontal: { relativeTo: 'page' } },
    { ...STEP, horizontal: { relativeTo: 'margin', align: 'inside' } }, { ...STEP, vertical: { relativeTo: 'line', offsetEmu: 0 } },
    { ...STEP, horizontal: { relativeTo: 'page', offsetEmu: 14400001 } }, { ...STEP, horizontal: { relativeTo: 'page', offsetEmu: 1.5 } },
    { ...STEP, extra: 1 }, { intent: 'set_shape_position', selector: { afterParagraph: ANCHOR }, horizontal: STEP.horizontal },
  ];
  for (const s of bad) assert.notEqual(problem(s), null, JSON.stringify(s));
});

test('registration: the planner routes the intent to shape-edit; allowlists, schema tables and the pending-revision gate carry it', () => {
  const planned = planOperations({ steps: [STEP] });
  assert.equal(planned.ok, true, planned.detail);
  assert.equal(planned.operations[0].intent, 'set_shape_position');
  assert.ok(D.DOCX_STEP_SCHEMAS.set_shape_position && D.DOCX_STEP_SCHEMAS_ALL.set_shape_position && D.DOCX_CONSTRAINTS.set_shape_position);
  assert.equal(D.docxIntentRefusal('set_shape_position', 0), null);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [STEP] } }).ok, true);
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ ...STEP, horizontal: { relativeTo: 'page', offsetEmu: 1, align: 'left' } }] } }).ok, false);
  const { PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
  assert.equal(PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS.includes('set_shape_position'), false, 'NOT exempt from the pending-revision refusal: that behaviour is not measured');
});
