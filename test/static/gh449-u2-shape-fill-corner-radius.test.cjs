'use strict';

/**
 * GH #449 U2 (offline): set_shape_fill grows a GRADIENT and an OPACITY, and the new intent set_shape_corner_radius -- plan / classify / verify / the callCommand body on scripted stand-ins / the
 * read row (cornerAdj) / the schema. What the real editor stores is MEASURED by the GH #449 U1c / U1d LIVE probes and proven by the release-acceptance harness
 * (test/live/docx-gh449-u2-shape-fill-corner-release-acceptance.live.cjs); here only the CALL SEQUENCE and every named refusal are proven.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');

const ANCHOR = 'GH449U2 anchor';
const sel = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };
const S = { afterParagraph: ANCHOR };
const GRAD = { type: 'linear', angle: 90, stops: [{ pos: 0, color: 'ff0000' }, { pos: 100000, color: '0000ff' }] };
const planOf = step => { const p = se.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const refused = step => { const p = se.plan(step, 0); assert.equal(p.ok, false, JSON.stringify(step).slice(0, 120)); return p.detail; };
const fillStep = extra => ({ intent: 'set_shape_fill', selector: S, ...extra });

// ---- plan ----------------------------------------------------------------------------------------------------------------

test('plan: a solid fill (+ opacity) and a gradient are accepted, normalised (upper-case colours) and frozen; the plain solid keeps its old shape', () => {
  assert.deepEqual({ ...planOf(fillStep({ fill: 'ff8800' })) }.fill, 'FF8800');
  assert.equal(planOf(fillStep({ fill: 'ff8800' })).opacity, undefined);
  const o = planOf(fillStep({ fill: 'ff8800', opacity: 50 })); assert.equal(o.fill, 'FF8800'); assert.equal(o.opacity, 50);
  planOf(fillStep({ fill: '000000', opacity: 0 })); planOf(fillStep({ fill: '000000', opacity: 100 }));
  const g = planOf(fillStep({ gradient: GRAD }));
  assert.deepEqual(g.gradient, { type: 'linear', angle: 90, stops: [{ pos: 0, color: 'FF0000' }, { pos: 100000, color: '0000FF' }] });
  assert.equal(g.fill, undefined);
  assert.equal(Object.isFrozen(g.gradient) && Object.isFrozen(g.gradient.stops) && Object.isFrozen(g.gradient.stops[0]), true);
  planOf(fillStep({ gradient: { type: 'radial', stops: [{ pos: 0, color: '111111' }, { pos: 50000, color: '222222' }, { pos: 100000, color: '333333' }] } }));
  planOf(fillStep({ gradient: { type: 'linear', stops: GRAD.stops } })); // the angle is optional
});

test('plan: RED -- fill AND gradient, neither, a bad colour, a bad / non-integer / out-of-range opacity, extra keys', () => {
  assert.match(refused(fillStep({ fill: 'FF0000', gradient: GRAD })), /EITHER fill .* OR gradient/);
  assert.match(refused(fillStep({})), /fill must be a 6-digit hex colour/);
  assert.match(refused(fillStep({ fill: 'zzzzzz' })), /6-digit hex/);
  for (const bad of [-1, 101, 50.5, '50', null, NaN]) assert.match(refused(fillStep({ fill: 'FF0000', opacity: bad })), /opacity must be an integer 0\.\.100/);
  // GH #449 U4: opacity WITH a gradient is no longer refused (LIVE U3: the same a:alpha lands on every stop) -- covered by gh449-u4-gradient-line-opacity.test.cjs
  assert.equal(se.plan(fillStep({ gradient: GRAD, opacity: 50 }), 0).ok, true);
  for (const bad of [-1, 101, 5.5]) assert.match(refused(fillStep({ gradient: GRAD, opacity: bad })), /opacity must be an integer 0\.\.100/);
  assert.match(refused(fillStep({ fill: 'FF0000', alpha: 5 })), /field-unsupported/);
});

test('plan: RED -- a malformed gradient is refused BY NAME: type, angle (linear only, integer 0..359), stop count 2..10, pos range / integer / strictly increasing, colour, extra keys', () => {
  const g = over => refused(fillStep({ gradient: { ...GRAD, ...over } }));
  assert.match(g({ type: 'conic' }), /type must be one of linear \| radial/);
  assert.match(g({ type: undefined }), /type must be one of/);
  assert.match(g({ type: 'radial', angle: 10 }), /angle is a linear-only integer 0\.\.359/);
  for (const a of [-1, 360, 1.5, '90']) assert.match(g({ angle: a }), /angle is a linear-only integer/);
  assert.match(g({ stops: [{ pos: 0, color: 'FF0000' }] }), /stops must be an array of 2\.\.10/);
  assert.match(g({ stops: Array.from({ length: 11 }, (_v, i) => ({ pos: i * 1000, color: 'FF0000' })) }), /stops must be an array of 2\.\.10/);
  assert.match(g({ stops: 'x' }), /stops must be an array/);
  assert.match(g({ stops: [{ pos: -1, color: 'FF0000' }, { pos: 5, color: '00FF00' }] }), /stops\[0\]\.pos must be an integer 0\.\.100000/);
  assert.match(g({ stops: [{ pos: 0, color: 'FF0000' }, { pos: 100001, color: '00FF00' }] }), /stops\[1\]\.pos/);
  assert.match(g({ stops: [{ pos: 0, color: 'FF0000' }, { pos: 0.5, color: '00FF00' }] }), /stops\[1\]\.pos/);
  assert.match(g({ stops: [{ pos: 0, color: 'nothex' }, { pos: 5, color: '00FF00' }] }), /stops\[0\]\.color must be a 6-digit hex/);
  assert.match(g({ stops: [{ pos: 10, color: 'FF0000' }, { pos: 10, color: '00FF00' }] }), /strictly increasing/);
  assert.match(g({ stops: [{ pos: 10, color: 'FF0000' }, { pos: 5, color: '00FF00' }] }), /strictly increasing/);
  assert.match(g({ stops: [{ pos: 0, color: 'FF0000', alpha: 1 }, { pos: 5, color: '00FF00' }] }), /stops\[0\] must be \{ pos, color \}/);
  assert.match(refused(fillStep({ gradient: { ...GRAD, extra: 1 } })), /no other keys/);
  assert.match(refused(fillStep({ gradient: 'red' })), /gradient must be \{ type/);
  assert.match(refused(fillStep({ gradient: [GRAD] })), /gradient must be \{ type/);
});

test('plan: set_shape_corner_radius -- adj is an integer 0..50000; nothing else is accepted', () => {
  assert.equal(planOf({ intent: 'set_shape_corner_radius', selector: S, adj: 0 }).adj, 0);
  assert.equal(planOf({ intent: 'set_shape_corner_radius', selector: { ...S, ordinal: 2 }, adj: 50000 }).selector.ordinal, 2);
  for (const bad of [-1, 50001, 5.5, '5000', null, undefined]) assert.match(refused({ intent: 'set_shape_corner_radius', selector: S, adj: bad }), /adj must be an integer 0\.\.50000/);
  assert.match(refused({ intent: 'set_shape_corner_radius', selector: S, adj: 5000, radius: 1 }), /field-unsupported/);
});

// ---- classify / verify -----------------------------------------------------------------------------------------------------

const solidRow = (hex, alpha) => ({ type: 'solid', color: { type: 'srgb', color: hex, ...(alpha !== undefined ? { alpha } : {}) } });
const gradRow = stops => ({ type: 'gradient', stops: stops.map(([pos, hex]) => ({ pos, color: { type: 'srgb', color: hex } })) });
const shapeRow = (over = {}) => ({ index: 0, text: 't', cx: 100, cy: 100, paragraph: '', previous: ANCHOR, preset: 'roundRect', cornerAdj: 16667, fill: solidRow('000000'), stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, ...over });
// one object that serves BOTH call shapes: classify(primary, op) takes the inventory itself, verifyPrimitive / verifyPreservation take { primary }
const obs = (rows, html = `<p>${ANCHOR}</p>`) => { const inv = normalizeInventory({ html, document: { shapes: rows, charts: [] } }); return { ...inv, primary: inv }; };

test('classify: a gradient and an opacity below 100 are NEVER satisfied on the read alone; a plain solid still is (and not when the row shows an alpha)', () => {
  const fillOp = extra => planOf(fillStep(extra));
  assert.equal(se.classify(obs([shapeRow({ fill: solidRow('FF0000') })]), fillOp({ fill: 'FF0000' })).state, 'SATISFIED');
  assert.equal(se.classify(obs([shapeRow({ fill: solidRow('FF0000', 128) })]), fillOp({ fill: 'FF0000' })).state, 'APPLY', 'the row shows an alpha: an opaque request is a change');
  assert.equal(se.classify(obs([shapeRow({ fill: solidRow('FF0000') })]), fillOp({ fill: 'FF0000', opacity: 50 })).state, 'APPLY');
  assert.equal(se.classify(obs([shapeRow({ fill: solidRow('FF0000') })]), fillOp({ fill: 'FF0000', opacity: 100 })).state, 'SATISFIED');
  assert.equal(se.classify(obs([shapeRow({ fill: gradRow([[0, 'FF0000'], [100000, '0000FF']]) })]), fillOp({ gradient: GRAD })).state, 'APPLY', 'the same stops, the kind / angle is not readable');
  assert.equal(se.classify(obs([shapeRow({ fill: 'UNOBSERVABLE:x' })]), fillOp({ fill: 'FF0000' })).state, 'FAIL_CLOSED');
});

test('verify: a gradient is proven by its stop count, positions and colours; a solid by its colour; an opacity is named as NOT read back', () => {
  const v = (row, extra) => se.verifyPrimitive(planOf(fillStep(extra)), obs([shapeRow()]), obs([shapeRow(row)]));
  assert.equal(v({ fill: gradRow([[0, 'FF0000'], [100000, '0000FF']]) }, { gradient: GRAD }).ok, true);
  assert.equal(v({ fill: gradRow([[0, 'FF0000'], [90000, '0000FF']]) }, { gradient: GRAD }).ok, false, 'a position differs');
  assert.equal(v({ fill: gradRow([[0, 'FF0000'], [100000, '00FF00']]) }, { gradient: GRAD }).ok, false, 'a colour differs');
  assert.equal(v({ fill: gradRow([[0, 'FF0000']]) }, { gradient: GRAD }).ok, false, 'a stop is missing');
  assert.equal(v({ fill: solidRow('FF0000') }, { gradient: GRAD }).ok, false, 'still solid');
  const o = v({ fill: solidRow('FF0000', 128) }, { fill: 'FF0000', opacity: 50 });
  assert.equal(o.ok, true); assert.equal(o.evidence.opacityReadBackInSession, false);
  assert.equal(v({ fill: solidRow('00FF00') }, { fill: 'FF0000', opacity: 50 }).ok, false);
});

test('classify / verify: corner radius -- only a roundRect with a readable adj; SATISFIED on the exact value; every other preset / an unreadable adj is a NAMED fail-closed', () => {
  const op = adj => planOf({ intent: 'set_shape_corner_radius', selector: S, adj });
  assert.equal(se.classify(obs([shapeRow({ cornerAdj: 5000 })]), op(5000)).state, 'SATISFIED');
  assert.equal(se.classify(obs([shapeRow({ cornerAdj: 16667 })]), op(5000)).state, 'APPLY');
  const rect = se.classify(obs([shapeRow({ preset: 'rect', cornerAdj: null })]), op(5000));
  assert.equal(rect.state, 'FAIL_CLOSED'); assert.equal(rect.evidence.reason, 'shape-edit-corner-radius-requires-roundrect');
  assert.equal(se.classify(obs([shapeRow({ preset: 'UNOBSERVABLE:no-geometry', cornerAdj: null })]), op(5000)).evidence.reason, 'shape-edit-preset-unreadable');
  assert.equal(se.classify(obs([shapeRow({ cornerAdj: 'UNOBSERVABLE:boom' })]), op(5000)).evidence.reason, 'shape-edit-corner-adj-unreadable');
  assert.equal(se.classify(obs([shapeRow({ cornerAdj: null })]), op(5000)).evidence.reason, 'shape-edit-corner-adj-unreadable');
  assert.equal(se.verifyPrimitive(op(5000), obs([shapeRow()]), obs([shapeRow({ cornerAdj: 5000 })])).ok, true);
  assert.equal(se.verifyPrimitive(op(5000), obs([shapeRow()]), obs([shapeRow({ cornerAdj: 16667 })])).ok, false);
});

test('preservation: another shape\'s corner adj changing is a change of a NEIGHBOUR (the key carries cornerAdj); the target\'s own change is expected', () => {
  const rows = (a, b) => [shapeRow({ cornerAdj: a }), shapeRow({ previous: 'other', text: 'o', cornerAdj: b })];
  const op = planOf({ intent: 'set_shape_corner_radius', selector: S, adj: 5000 });
  assert.equal(se.verifyPreservation(op, obs(rows(16667, 16667), `<p>${ANCHOR}</p>`), obs(rows(5000, 16667), `<p>${ANCHOR}</p>`)).evidence.shapesOk, true);
  assert.equal(se.verifyPreservation(op, obs(rows(16667, 16667), `<p>${ANCHOR}</p>`), obs(rows(5000, 9999), `<p>${ANCHOR}</p>`)).evidence.shapesOk, false);
});

// ---- the callCommand body on scripted stand-ins --------------------------------------------------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const hostPara = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });

/** a scripted shape + Api: every call is logged; the geometry / fill getters answer COPIES (the measured behaviour), a fill ToJSON is real JSON */
function stand({ preset = 'roundRect', adj = 16667, noFromJSON = false, fillJson = { fill: { type: 'solid', color: { rgba: { red: 0, green: 0, blue: 0, alpha: 255 } } }, transparent: null, type: 'fill' }, setFillFalse = false, applyNothing = false, setGeomFalse = false, noCreateGradientStop = false, noRadial = false, noTransparentKey = false } = {}) {
  const log = []; let curAdj = adj; let curFill = null;
  const geom = () => { let mine = curAdj; return { GetPreset: () => preset, GetAdjValue: () => mine, SetAdjValue: (n, v) => { log.push(`SetAdjValue(${n},${v})`); mine = v; return true; }, __read: () => mine }; };
  const fillObj = j => ({ ToJSON: () => JSON.stringify(j), __j: j });
  const shape = {
    GetClassType: () => 'shape',
    GetGeometry: () => geom(),
    SetGeometry: g => { log.push('SetGeometry'); if (setGeomFalse) return false; if (!applyNothing) curAdj = g.__read(); return true; },
    GetFill: () => curFill || fillObj(noTransparentKey ? { fill: fillJson.fill, type: 'fill' } : fillJson),
    SetFill: f => { log.push(`SetFill(${f.kind === 'gradient' ? 'gradient' : (f.kind === 'solid' ? 'solid' : 'json')})`); if (setFillFalse) return false; if (!applyNothing) curFill = f.kind === 'gradient' ? { ToJSON: () => JSON.stringify({ type: 'fill', fill: { gsLst: f.stops.map(s => ({ pos: s.pos })), lin: { ang: f.angle } } }) } : (f.kind === 'solid' ? fillObj(noTransparentKey ? { fill: fillJson.fill, type: 'fill' } : fillJson) : f); return true; },
  };
  const Api = {
    GetDocument: () => ({ GetElementsCount: () => 2, GetElement: i => [hostPara(ANCHOR), hostPara('', [shape])][i] }),
    CreateRGBColor: (r, g, b) => ({ r, g, b }),
    CreateSolidFill: c => ({ kind: 'solid', c, ToJSON: () => JSON.stringify(fillJson), __j: fillJson }),
    ...(noCreateGradientStop ? {} : { CreateGradientStop: (c, pos) => { log.push(`Stop(${c.r},${c.g},${c.b},${pos})`); return { c, pos }; } }),
    CreateLinearGradientFill: (stops, angle) => { log.push(`Linear(${stops.length},${angle})`); return { kind: 'gradient', stops, angle }; },
    ...(noRadial ? {} : { CreateRadialGradientFill: stops => { log.push(`Radial(${stops.length})`); return { kind: 'gradient', stops, angle: null }; } }),
    ...(noFromJSON ? {} : { FromJSON: txt => { const j = JSON.parse(txt); log.push(`FromJSON(transparent=${j.transparent})`); return fillObj(j); } }),
  };
  return { Api, log, shape };
}
const bodyOf = op => se.lower(op, sel).body;
const fillBody = extra => bodyOf(planOf(fillStep(extra)));

test('body: a LINEAR gradient -- one stop per item (colour, pos), the linear constructor with the angle in 60000ths of a degree, SetFill, then the in-session stop count', () => {
  const t = stand();
  assert.deepEqual(run(fillBody({ gradient: GRAD }), t.Api), { ok: true });
  assert.deepEqual(t.log, ['Stop(255,0,0,0)', 'Stop(0,0,255,100000)', 'Linear(2,5400000)', 'SetFill(gradient)']);
  const t2 = stand(); run(fillBody({ gradient: { type: 'linear', stops: GRAD.stops } }), t2.Api);
  assert.ok(t2.log.includes('Linear(2,0)'), 'no angle -> 0');
});

test('body: a RADIAL gradient uses the radial constructor (no angle); a missing constructor / stop factory is a NAMED refusal and nothing is set', () => {
  const t = stand();
  assert.deepEqual(run(fillBody({ gradient: { type: 'radial', stops: GRAD.stops } }), t.Api), { ok: true });
  assert.ok(t.log.includes('Radial(2)') && !t.log.some(x => x.startsWith('Linear')));
  const n = stand({ noRadial: true });
  assert.deepEqual(run(fillBody({ gradient: { type: 'radial', stops: GRAD.stops } }), n.Api), { ok: false, reason: 'no-CreateRadialGradientFill' });
  assert.equal(n.log.some(x => x.startsWith('SetFill')), false);
  const s = stand({ noCreateGradientStop: true });
  assert.deepEqual(run(fillBody({ gradient: GRAD }), s.Api), { ok: false, reason: 'no-CreateGradientStop' });
});

test('body: a gradient the box does not show (SetFill applied nothing / answered false) is NOT ok', () => {
  assert.deepEqual(run(fillBody({ gradient: GRAD }), stand({ applyNothing: true }).Api), { ok: false, reason: 'gradient-not-applied-live' });
  assert.deepEqual(run(fillBody({ gradient: GRAD }), stand({ setFillFalse: true }).Api), { ok: false, reason: 'setter-false-fill' });
});

test('body: an OPACITY edits the fill\'s own ToJSON transparent (0..255) -> Api.FromJSON -> SetFill, after the opaque solid; 100 / none is the plain solid (no JSON route)', () => {
  const t = stand();
  assert.deepEqual(run(fillBody({ fill: 'FF8800', opacity: 50 }), t.Api), { ok: true });
  assert.deepEqual(t.log, ['SetFill(solid)', 'FromJSON(transparent=128)', 'SetFill(json)']);
  for (const [pct, tr] of [[0, 0], [1, 3], [25, 64], [75, 191], [99, 252]]) { const x = stand(); run(fillBody({ fill: 'FF8800', opacity: pct }), x.Api); assert.ok(x.log.includes(`FromJSON(transparent=${tr})`), `${pct}% -> ${tr}`); }
  const plain = stand(); assert.deepEqual(run(fillBody({ fill: 'FF8800', opacity: 100 }), plain.Api), { ok: true }); assert.deepEqual(plain.log, ['SetFill(solid)']);
  const none = stand(); assert.deepEqual(run(fillBody({ fill: 'FF8800' }), none.Api), { ok: true }); assert.deepEqual(none.log, ['SetFill(solid)']);
});

test('body: opacity refusals are NAMED -- no Api.FromJSON, an unreadable fill JSON, a fill JSON without the transparent field, a falsy FromJSON result', () => {
  assert.deepEqual(run(fillBody({ fill: 'FF8800', opacity: 50 }), stand({ noFromJSON: true }).Api), { ok: false, reason: 'no-FromJSON' });
  assert.deepEqual(run(fillBody({ fill: 'FF8800', opacity: 50 }), stand({ noTransparentKey: true }).Api), { ok: false, reason: 'opacity-field-missing' });
  const bad = stand(); bad.shape.GetFill = () => ({ ToJSON: () => '{nope' });
  assert.deepEqual(run(fillBody({ fill: 'FF8800', opacity: 50 }), bad.Api), { ok: false, reason: 'opacity-fill-json-unreadable' });
  const falsy = stand(); falsy.Api.FromJSON = () => null;
  assert.deepEqual(run(fillBody({ fill: 'FF8800', opacity: 50 }), falsy.Api), { ok: false, reason: 'opacity-fill-falsy' });
});

test('body: corner radius -- the geometry COPY is mutated with SetAdjValue(adj, v) and written back through SetGeometry, then read back in-session', () => {
  const t = stand();
  assert.deepEqual(run(bodyOf(planOf({ intent: 'set_shape_corner_radius', selector: S, adj: 5000 })), t.Api), { ok: true });
  assert.deepEqual(t.log, ['SetAdjValue(adj,5000)', 'SetGeometry']);
  assert.equal(t.shape.GetGeometry().GetAdjValue('adj'), 5000);
});

test('body: corner radius refusals are NAMED -- a non-roundRect preset (nothing mutated), SetGeometry answering false, a write the shape does not show', () => {
  const op = planOf({ intent: 'set_shape_corner_radius', selector: S, adj: 5000 });
  const r = stand({ preset: 'rect' });
  assert.deepEqual(run(bodyOf(op), r.Api), { ok: false, reason: 'not-roundrect-live' }); assert.deepEqual(r.log, []);
  assert.deepEqual(run(bodyOf(op), stand({ setGeomFalse: true }).Api), { ok: false, reason: 'setter-false-geometry' });
  assert.deepEqual(run(bodyOf(op), stand({ applyNothing: true }).Api), { ok: false, reason: 'corner-radius-not-applied-live' });
});

test('body: every lowered body of the new / extended intents compiles', () => {
  for (const b of [fillBody({ gradient: GRAD }), fillBody({ fill: 'FF0000', opacity: 30 }), bodyOf(planOf({ intent: 'set_shape_corner_radius', selector: S, adj: 1 }))]) assert.doesNotThrow(() => new Function('Api', b));
});

// ---- the read row ---------------------------------------------------------------------------------------------------------------

const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings, GetElementsCount: () => 0 });
function readRow(preset, geomOver) {
  const shape = { GetClassType: () => 'shape', GetWidth: () => 1, GetHeight: () => 1, GetDocContent: () => ({ GetElement: () => ({ GetText: () => 'x' }), GetElementsCount: () => 1 }), ToJSON: () => '{}', GetGeometry: () => ({ GetPreset: () => preset, ...geomOver }), GetFill: () => null, GetLine: () => null };
  const doc = { GetAllShapes: () => [], GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [shape])][i] };
  const info = {}; readShapesInto(doc, info); return info.shapes[0];
}
test('read: cornerAdj is the roundRect adj guide (a number); null for any other preset; a throwing / non-numeric read is a NAMED gap, never a guess', () => {
  assert.equal(readRow('roundRect', { GetAdjValue: n => (n === 'adj' ? 16667 : null) }).cornerAdj, 16667);
  assert.equal(readRow('rect', { GetAdjValue: () => 5 }).cornerAdj, null);
  assert.match(readRow('roundRect', { GetAdjValue: () => { throw new Error('boom'); } }).cornerAdj, /^UNOBSERVABLE:/);
  assert.match(readRow('roundRect', { GetAdjValue: () => 'x' }).cornerAdj, /^UNOBSERVABLE:corner-adj-not-a-number$/);
  assert.match(readRow('roundRect', {}).cornerAdj, /^UNOBSERVABLE:/, 'no GetAdjValue');
});
test('inventory: the row carries cornerAdj as a number or a named gap string; absent -> null', () => {
  const inv = normalizeInventory({ html: '<p>a</p>', document: { shapes: [{ index: 0, cornerAdj: 5000 }, { index: 1, cornerAdj: 'UNOBSERVABLE:x' }, { index: 2 }], charts: [] } });
  assert.deepEqual(inv.document.shapes.map(r => r.cornerAdj), [5000, 'UNOBSERVABLE:x', null]);
});

// ---- schema ---------------------------------------------------------------------------------------------------------------------

test('schema: set_shape_fill takes fill | gradient | opacity (exactly one of fill / gradient by the constraint); set_shape_corner_radius is a published, constrained step', () => {
  const f = D.DOCX_STEP_SCHEMAS.set_shape_fill; const c = D.DOCX_STEP_SCHEMAS.set_shape_corner_radius;
  assert.deepEqual(Object.keys(f.properties).sort(), ['fill', 'gradient', 'id', 'intent', 'opacity', 'selector']);
  assert.deepEqual([...f.required], ['intent', 'selector']);
  assert.equal(f.properties.gradient.properties.stops.minItems, 2); assert.equal(f.properties.gradient.properties.stops.maxItems, 10);
  assert.equal(f.properties.opacity.maximum, 100);
  assert.equal(c.properties.intent.const, 'set_shape_corner_radius'); assert.deepEqual([...c.required], ['intent', 'selector', 'adj']);
  assert.equal(c.properties.adj.maximum, 50000);
  const K = D.DOCX_CONSTRAINTS;
  assert.equal(typeof K.set_shape_fill, 'function');
  assert.match(K.set_shape_fill({ selector: S }), /exactly one of fill \/ gradient/);
  assert.match(K.set_shape_fill({ selector: S, fill: 'FF0000', gradient: GRAD }), /exactly one of fill \/ gradient/);
  assert.equal(K.set_shape_fill({ selector: S, fill: 'FF0000' }), null); assert.equal(K.set_shape_fill({ selector: S, gradient: GRAD }), null);
});
