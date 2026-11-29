'use strict';

/**
 * GH #449 U4 (offline): set_shape_fill's opacity now also covers a GRADIENT, and set_shape_line gets an `opacity`. The routes are MEASURED by the GH #449 U3 LIVE probe (stored a:alpha: the gradient fill
 * JSON's top-level transparent -> Api.FromJSON -> SetFill puts the SAME alpha on EVERY stop; a solid fill with transparent edited -> Api.FromJSON -> Api.CreateStroke -> SetLine puts it into a:ln); here only the
 * CALL SEQUENCE, the plan / classify / verify rules, the read fields and every named refusal are proven. The stored result is the release-acceptance harness's.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');

const ANCHOR = 'GH449U4 anchor';
const S = { afterParagraph: ANCHOR };
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };
const GRAD = { type: 'linear', angle: 90, stops: [{ pos: 0, color: 'ff0000' }, { pos: 100000, color: '0000ff' }] };
const planOf = step => { const p = se.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const refused = step => { const p = se.plan(step, 0); assert.equal(p.ok, false, JSON.stringify(step).slice(0, 120)); return p.detail; };
const fillStep = extra => ({ intent: 'set_shape_fill', selector: S, ...extra });
const lineStep = extra => ({ intent: 'set_shape_line', selector: S, stroke: '112233', ...extra });

// ---- plan ----------------------------------------------------------------------------------------------------------------

test('plan: a gradient takes an opacity (ONE for the whole gradient); the opacity bounds hold; set_shape_line takes opacity 0..100', () => {
  const g = planOf(fillStep({ gradient: GRAD, opacity: 40 })); assert.equal(g.opacity, 40); assert.equal(g.gradient.stops.length, 2); assert.equal(g.fill, undefined);
  assert.equal(planOf(fillStep({ gradient: GRAD })).opacity, undefined);
  for (const ok of [0, 1, 100]) { assert.equal(planOf(fillStep({ gradient: GRAD, opacity: ok })).opacity, ok); assert.equal(planOf(lineStep({ opacity: ok })).opacity, ok); }
  assert.equal(planOf(lineStep({})).opacity, undefined);
  const l = planOf(lineStep({ opacity: 50, widthEmu: 12700, dash: 'dash' })); assert.deepEqual([l.stroke, l.widthEmu, l.dash, l.opacity], ['112233', 12700, 'dash', 50]);
});

test('plan: RED -- a gradient opacity that is not an integer 0..100 and a line opacity that is not, a per-stop opacity key, an unknown line key are refused BY NAME', () => {
  for (const bad of [-1, 101, 50.5, '50', null, NaN]) { assert.match(refused(fillStep({ gradient: GRAD, opacity: bad })), /opacity must be an integer 0\.\.100/); assert.match(refused(lineStep({ opacity: bad })), /set_shape_line opacity must be an integer 0\.\.100/); }
  assert.match(refused(fillStep({ gradient: { ...GRAD, stops: [{ pos: 0, color: 'FF0000', opacity: 50 }, { pos: 100000, color: '0000FF' }] } })), /stops\[0\] must be \{ pos, color \}/);
  assert.match(refused(lineStep({ transparent: 50 })), /field-unsupported/);
});

// ---- classify / verify -----------------------------------------------------------------------------------------------------

const solidRow = (hex, extra = {}) => ({ type: 'solid', color: { type: 'srgb', color: hex }, ...extra });
const shapeRow = (over = {}) => ({ index: 0, text: 't', cx: 100, cy: 100, paragraph: '', previous: ANCHOR, preset: 'roundRect', cornerAdj: 16667, fill: solidRow('000000'), stroke: { widthEmu: 19050, color: { type: 'srgb', color: '112233' } }, ...over });
const obs = (rows, html = `<p>${ANCHOR}</p>`) => { const inv = normalizeInventory({ html, document: { shapes: rows, charts: [] } }); return { ...inv, primary: inv }; };

test('classify: a line opacity below 100 is NEVER satisfied on the read alone; an OPAQUE request is not satisfied by a row that shows an alpha (a colour alpha or a transparent field below 255); a plain matching line still is', () => {
  const st = state => se.classify(obs([shapeRow({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: '112233' }, ...state } })]), planOf(lineStep({})));
  assert.equal(st({}).state, 'SATISFIED');
  assert.equal(st({ transparent: 255 }).state, 'SATISFIED', 'transparent 255 = opaque');
  assert.equal(st({ transparent: 128 }).state, 'APPLY');
  assert.equal(se.classify(obs([shapeRow({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: '112233', alpha: 128 } } })]), planOf(lineStep({}))).state, 'APPLY');
  assert.equal(se.classify(obs([shapeRow()]), planOf(lineStep({ opacity: 50 }))).state, 'APPLY', 'opacity < 100 is not provable from the row');
  assert.equal(se.classify(obs([shapeRow()]), planOf(lineStep({ opacity: 100 }))).state, 'SATISFIED');
});

test('classify: a SOLID fill is not satisfied by a row with a transparent field below 255; a gradient with opacity is never satisfied', () => {
  const c = (fill, step) => se.classify(obs([shapeRow({ fill })]), planOf(fillStep(step))).state;
  assert.equal(c(solidRow('FF0000'), { fill: 'FF0000' }), 'SATISFIED');
  assert.equal(c(solidRow('FF0000', { transparent: 128 }), { fill: 'FF0000' }), 'APPLY');
  assert.equal(c(solidRow('FF0000', { transparent: 255 }), { fill: 'FF0000' }), 'SATISFIED');
  assert.equal(c({ type: 'gradient', stops: [{ pos: 0, color: { type: 'srgb', color: 'FF0000' } }, { pos: 100000, color: { type: 'srgb', color: '0000FF' } }] }, { gradient: GRAD, opacity: 50 }), 'APPLY');
});

test('verify: a line opacity below 100 names the in-session limit; a changed colour still fails; the neighbours\' stroke alpha is part of the preservation key', () => {
  const before = obs([shapeRow()]); const after = obs([shapeRow({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: '112233', alpha: 128 } } })]);
  const v = se.verifyPrimitive(planOf(lineStep({ opacity: 50 })), before, after);
  assert.equal(v.ok, true); assert.equal(v.evidence.opacityReadBackInSession, false);
  assert.equal(se.verifyPrimitive(planOf(lineStep({ opacity: 50, stroke: 'FF0000' })), before, after).ok, false);
  const op = planOf(lineStep({ opacity: 50 }));
  const two = (a, b) => obs([shapeRow(), shapeRow({ previous: 'other', text: 'o', stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000', ...(b ? { alpha: b } : {}) } } })].map((r, i) => (i === 0 && a ? { ...r, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '112233', alpha: a } } } : r)));
  assert.equal(se.verifyPreservation(op, two(null, null), two(128, null)).evidence.shapesOk, true, 'the target changes');
  assert.equal(se.verifyPreservation(op, two(null, null), two(128, 128)).evidence.shapesOk, false, 'a neighbour changed');
});

// ---- the callCommand body on scripted stand-ins ----------------------------------------------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const hostPara = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });
const solidJson = () => ({ fill: { type: 'solid', color: { rgba: { red: 0, green: 0, blue: 0, alpha: 255 } } }, transparent: null, type: 'fill' });

/** a scripted shape + Api, every call logged. The shape's own fill / line are tracked so a test can see them NOT touched */
function stand({ noFromJSON = false, fromJsonFalsy = false, noTransparentKey = false, badFillJson = false, dropStopsAfterFade = false, setLineFalse = false, line = { w: 19050, prstDash: 'solid' } } = {}) {
  const log = []; let curFill = null; let faded = false;
  const gradJson = n => ({ type: 'fill', fill: { gsLst: Array.from({ length: n }, (_v, i) => ({ pos: i })), lin: { ang: 0 } }, transparent: null });
  const shape = {
    GetClassType: () => 'shape',
    GetFill: () => curFill || { ToJSON: () => JSON.stringify(solidJson()) },
    SetFill: f => { log.push(`SetFill(${f.kind || (f.__json ? 'json' : 'solid')})`); if (f.kind === 'gradient') { curFill = { ToJSON: () => (badFillJson ? '{nope' : JSON.stringify(noTransparentKey ? { type: 'fill', fill: gradJson(f.stops.length).fill } : gradJson(f.stops.length))) }; } else if (f.__json) { curFill = { ToJSON: () => JSON.stringify(f.__json.fill && f.__json.fill.gsLst && dropStopsAfterFade ? gradJson(1) : f.__json) }; faded = true; } return true; },
    GetLine: () => ({ ToJSON: () => JSON.stringify(line) }),
    SetLine: s => { log.push(`SetLine(${JSON.stringify(s)})`); return !setLineFalse; },
  };
  const Api = {
    GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [hostPara(ANCHOR), hostPara('', [shape])][i] }),
    CreateRGBColor: (r, g, b) => ({ r, g, b }),
    CreateSolidFill: c => ({ kind: 'solid', c, ToJSON: () => JSON.stringify(solidJson()) }),
    CreateGradientStop: (c, pos) => { log.push(`Stop(${c.r},${c.g},${c.b},${pos})`); return { c, pos }; },
    CreateLinearGradientFill: (stops, angle) => { log.push(`Linear(${stops.length},${angle})`); return { kind: 'gradient', stops, angle }; },
    CreateStroke: (w, f, d) => { log.push(`CreateStroke(${w},${f.__json ? `json:transparent=${f.__json.transparent}` : 'solid'}${d ? `,${d}` : ''})`); return { w, f, d }; },
    ...(noFromJSON ? {} : { FromJSON: txt => { const j = JSON.parse(txt); log.push(`FromJSON(transparent=${j.transparent})`); return fromJsonFalsy ? null : { __json: j }; } }),
  };
  return { Api, log, shape, wasFaded: () => faded };
}
const bodyOf = op => se.lower(op, sel).body;
const fillBody = extra => bodyOf(planOf(fillStep(extra)));
const lineBody = extra => bodyOf(planOf(lineStep(extra)));

test('body: a gradient WITH opacity -- the gradient is built and set first (stops, angle), then its own JSON gets the transparent field (0..255) and goes back through FromJSON -> SetFill; the stop count is read back after each', () => {
  const t = stand();
  assert.deepEqual(run(fillBody({ gradient: GRAD, opacity: 50 }), t.Api), { ok: true });
  assert.deepEqual(t.log, ['Stop(255,0,0,0)', 'Stop(0,0,255,100000)', 'Linear(2,5400000)', 'SetFill(gradient)', 'FromJSON(transparent=128)', 'SetFill(json)']);
  for (const [pct, tr] of [[0, 0], [25, 64], [99, 252]]) { const x = stand(); run(fillBody({ gradient: GRAD, opacity: pct }), x.Api); assert.ok(x.log.includes(`FromJSON(transparent=${tr})`), `${pct}% -> ${tr}`); }
  const plain = stand(); assert.deepEqual(run(fillBody({ gradient: GRAD, opacity: 100 }), plain.Api), { ok: true }); assert.equal(plain.log.some(x => x.startsWith('FromJSON')), false, '100 = no JSON route');
  const none = stand(); assert.deepEqual(run(fillBody({ gradient: GRAD }), none.Api), { ok: true }); assert.equal(none.log.some(x => x.startsWith('FromJSON')), false);
});

test('body: gradient opacity refusals are NAMED -- no FromJSON, an unreadable fill JSON, no transparent field, a falsy FromJSON result, a fade that loses the stops', () => {
  const g = o => fillBody({ gradient: GRAD, opacity: 50, ...o });
  assert.deepEqual(run(g(), stand({ noFromJSON: true }).Api), { ok: false, reason: 'no-FromJSON' });
  assert.deepEqual(run(g(), stand({ badFillJson: true }).Api), { ok: false, reason: 'gradient-not-applied-live' }, 'an unreadable JSON after the gradient is first caught by the count');
  assert.deepEqual(run(g(), stand({ noTransparentKey: true }).Api), { ok: false, reason: 'opacity-field-missing' });
  assert.deepEqual(run(g(), stand({ fromJsonFalsy: true }).Api), { ok: false, reason: 'opacity-fill-falsy' });
  assert.deepEqual(run(g(), stand({ dropStopsAfterFade: true }).Api), { ok: false, reason: 'gradient-not-applied-live' });
});

test('body: a line opacity -- the stroke fill comes from a FRESH solid fill\'s own JSON (the SHAPE\'s fill is never touched), transparent set, FromJSON, then CreateStroke(width, faded[, dash]) -> SetLine; the preserved width / dash still apply', () => {
  const t = stand();
  assert.deepEqual(run(lineBody({ opacity: 50 }), t.Api), { ok: true });
  assert.deepEqual(t.log, ['FromJSON(transparent=128)', 'CreateStroke(19050,json:transparent=128,solid)', `SetLine(${JSON.stringify({ w: 19050, f: { __json: { ...solidJson(), transparent: 128 } }, d: 'solid' })})`]);
  assert.equal(t.log.some(x => x.startsWith('SetFill')), false, 'the shape fill is untouched');
  const e = stand(); assert.deepEqual(run(lineBody({ opacity: 0, widthEmu: 12700, dash: 'dash' }), e.Api), { ok: true }); assert.ok(e.log.includes('CreateStroke(12700,json:transparent=0,dash)'));
  const plain = stand(); assert.deepEqual(run(lineBody({ opacity: 100 }), plain.Api), { ok: true }); assert.equal(plain.log.some(x => x.startsWith('FromJSON')), false);
  const none = stand(); assert.deepEqual(run(lineBody({}), none.Api), { ok: true }); assert.equal(none.log.some(x => x.startsWith('FromJSON')), false, 'no opacity: the pre-U4 call sequence, byte for byte');
});

test('body: line opacity refusals are NAMED, and a refusal never calls SetLine', () => {
  const l = o => lineBody({ opacity: 50, ...o });
  const a = stand({ noFromJSON: true }); assert.deepEqual(run(l(), a.Api), { ok: false, reason: 'no-FromJSON' }); assert.equal(a.log.some(x => x.startsWith('SetLine')), false);
  const b = stand(); b.Api.CreateSolidFill = c => ({ kind: 'solid', c, ToJSON: () => '{nope' }); assert.deepEqual(run(l(), b.Api), { ok: false, reason: 'opacity-fill-json-unreadable' });
  const c = stand(); c.Api.CreateSolidFill = cc => ({ kind: 'solid', c: cc, ToJSON: () => JSON.stringify({ fill: {}, type: 'fill' }) }); assert.deepEqual(run(l(), c.Api), { ok: false, reason: 'opacity-field-missing' });
  assert.deepEqual(run(l(), stand({ fromJsonFalsy: true }).Api), { ok: false, reason: 'opacity-fill-falsy' });
  const d = stand(); d.Api.CreateSolidFill = c2 => ({ kind: 'solid', c: c2 }); assert.deepEqual(run(l(), d.Api), { ok: false, reason: 'no-FromJSON' }, 'a fill without ToJSON');
  assert.deepEqual(run(l(), stand({ setLineFalse: true }).Api), { ok: false });
});

test('body: every lowered body of the extended intents compiles', () => {
  for (const b of [fillBody({ gradient: GRAD, opacity: 30 }), lineBody({ opacity: 30 }), lineBody({})]) assert.doesNotThrow(() => new Function('Api', b));
});

// ---- the read ----------------------------------------------------------------------------------------------------------------

const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings, GetElementsCount: () => 0 });
const fillObj = json => ({ ToJSON: () => JSON.stringify(json) });
const colorJson = { rgba: { red: 1, green: 2, blue: 3, alpha: 255 }, color: { rgba: { red: 1, green: 2, blue: 3, alpha: 255 }, type: 'srgb' }, type: 'uniColor' };
function readRow(fill, strokeFill) {
  const shape = { GetClassType: () => 'shape', GetWidth: () => 1, GetHeight: () => 1, GetDocContent: () => ({ GetElement: () => ({ GetText: () => 'x' }), GetElementsCount: () => 1 }), ToJSON: () => '{}', GetGeometry: () => ({ GetPreset: () => 'rect' }), GetFill: () => fill, GetLine: () => ({ GetWidth: () => 19050, GetFill: () => strokeFill }) };
  const doc = { GetAllShapes: () => [], GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [shape])][i] };
  const info = {}; readShapesInto(doc, info); return info.shapes[0];
}
test('read: the fill and the stroke REPORT the top-level transparent field when it is a number; null / absent stays absent (no new key, the old row shape is unchanged)', () => {
  const solid = t => fillObj({ type: 'fill', fill: { type: 'solid', color: colorJson }, transparent: t });
  assert.equal(readRow(solid(128), solid(64)).fill.transparent, 128);
  assert.equal(readRow(solid(128), solid(64)).stroke.transparent, 64);
  const nul = readRow(solid(null), solid(null)); assert.equal('transparent' in nul.fill, false); assert.equal('transparent' in nul.stroke, false);
  const grad = fillObj({ type: 'fill', fill: { gsLst: [{ pos: 0, color: colorJson }, { pos: 100000, color: colorJson }], lin: { ang: 0 } }, transparent: 50 });
  const g = readRow(grad, solid(null)).fill; assert.equal(g.type, 'gradient'); assert.equal(g.transparent, 50); assert.equal(g.stops.length, 2);
  assert.equal(readRow(fillObj({ type: 'fill', fill: { type: 'solid', color: colorJson } }), solid(null)).fill.transparent, undefined, 'a bare fill without the field');
});

// ---- schema ------------------------------------------------------------------------------------------------------------------

test('schema: set_shape_line publishes opacity (integer 0..100); set_shape_fill no longer says the gradient refuses opacity', () => {
  const l = D.DOCX_STEP_SCHEMAS.set_shape_line; const f = D.DOCX_STEP_SCHEMAS.set_shape_fill;
  assert.equal(l.properties.opacity.type, 'integer'); assert.equal(l.properties.opacity.maximum, 100); assert.equal(l.properties.opacity.minimum, 0);
  // GH #443 U2: stroke is no longer schema-required -- a headEnd/tailEnd-only call needs none; plan() enforces the at-least-one rule
  assert.deepEqual([...l.required], ['intent', 'selector']);
  assert.doesNotMatch(f.description, /refused by name|not measured/);
  assert.match(f.description, /gradient/); assert.match(l.description, /opacity/);
});

test('inventory: a stroke / fill object with the transparent field passes through unchanged', () => {
  const inv = normalizeInventory({ html: '<p>a</p>', document: { shapes: [{ index: 0, fill: { type: 'solid', transparent: 128 }, stroke: { widthEmu: 1, transparent: 64 } }], charts: [] } });
  assert.equal(inv.document.shapes[0].fill.transparent, 128); assert.equal(inv.document.shapes[0].stroke.transparent, 64);
});
