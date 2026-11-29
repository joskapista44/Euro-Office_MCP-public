'use strict';

/**
 * GH #443 U2 (offline): native Word LINES / straight CONNECTORS -- insert_shape's presets `line` + `straightConnector1` with a settable stroke width, a dash name and flipH / flipV;
 * set_shape_line's optional widthEmu + dash; read_shapes' stroke.dash + flipH / flipV (STORED, null when not stored); a NAMED refusal for an arrowhead (the engine has no public setter --
 * GH #443 U1 LIVE). What the real editor stores is measured by the GH #443 U1 probe and proven by the release-acceptance harness (test/live/docx-gh443-u2-*).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const si = require('../../src/adapters/docx/families/shape-insert.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const tb = require('../../src/adapters/docx/textbox-stored-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const ANCHOR = 'GH443 anchor';
const MM = 36000;
const LINE = { type: 'line', widthMm: 60, heightMm: 20, stroke: 'c00000' };
const insertStep = shape => ({ intent: 'insert_shape', selector: { afterParagraph: ANCHOR }, shape });
const planI = shape => si.plan(insertStep(shape), 0);
const okI = shape => { const p = planI(shape); assert.equal(p.ok, true, p.detail); return p.operation; };
const noI = (shape, re) => { const p = planI(shape); assert.equal(p.ok, false); if (re) assert.match(p.detail, re); return p.detail; };
const editStep = extra => ({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: '000000', ...extra });
const okE = extra => { const p = se.plan(editStep(extra), 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const noE = (extra, re) => { const p = se.plan(editStep(extra), 0); assert.equal(p.ok, false); if (re) assert.match(p.detail, re); return p.detail; };

// ---- insert_shape: plan ---------------------------------------------------------------------------

test('insert_shape plan: `line` and `straightConnector1` with NO text / fill; optional strokeWidthEmu, strokeDash, flipH, flipV', () => {
  const a = okI({ ...LINE, strokeWidthEmu: 38100, strokeDash: 'dash', flipH: true });
  assert.equal(a.preset, 'line'); assert.equal(a.widthEmu, 60 * MM); assert.equal(a.heightEmu, 20 * MM);
  assert.equal(a.stroke, 'C00000'); assert.equal(a.strokeWidthEmu, 38100); assert.equal(a.strokeDash, 'dash'); assert.equal(a.flipH, true); assert.equal(a.flipV, undefined);
  assert.equal(a.text, null); assert.equal(a.fill, null);
  const c = okI({ type: 'straightConnector1', widthMm: 40, heightMm: 10, stroke: '000000', strokeDash: 'sysDot', flipV: true });
  assert.equal(c.preset, 'straightConnector1'); assert.equal(c.heightEmu, 10 * MM); assert.equal(c.flipV, true);
  const plain = okI({ ...LINE });
  assert.equal(plain.strokeWidthEmu, 19050, 'the width default stays the ONE measured value'); assert.equal(plain.strokeDash, undefined);
});

test('insert_shape plan: the EXISTING presets are unchanged -- text + fill still required, the stroke width stays 19050, no new key leaks into the operation', () => {
  const rect = okI({ type: 'rect', widthMm: 60, heightMm: 20, fill: 'ffe699', stroke: 'C00000', text: 'T' });
  assert.equal(rect.strokeWidthEmu, 19050); assert.equal(rect.strokeDash, undefined); assert.equal(rect.flipH, undefined); assert.equal(rect.text, 'T'); assert.equal(rect.fill, 'FFE699');
  noI({ type: 'rect', widthMm: 60, heightMm: 20, stroke: 'C00000', text: 'T' }, /must have exactly/);
  noI({ type: 'rect', widthMm: 60, heightMm: 0, fill: 'FFE699', stroke: 'C00000', text: 'T' }, /integers 1\.\./);
  const w = okI({ type: 'rect', widthMm: 60, heightMm: 20, fill: 'ffe699', stroke: 'C00000', text: 'T', strokeWidthEmu: 25400, strokeDash: 'sysDot' });
  assert.equal(w.strokeWidthEmu, 25400); assert.equal(w.strokeDash, 'sysDot');
});

test('insert_shape plan: named refusals -- text / fill on a line, a flip on a non-line, an unknown dash name, a bad width, a zero WIDTH on a line (a zero HEIGHT is the supported horizontal line)', () => {
  noI({ ...LINE, text: 'x' }, /line.*no text/i);
  noI({ ...LINE, fill: 'FFFFFF' }, /line.*no fill/i);
  noI({ type: 'rect', widthMm: 60, heightMm: 20, fill: 'FFE699', stroke: 'C00000', text: 'T', flipH: true }, /flipH \/ flipV.*line/i);
  noI({ ...LINE, strokeDash: 'wavy' }, /strokeDash must be one of solid \| dot \| dash \| lgDash/);
  noI({ ...LINE, strokeDash: 5 }, /strokeDash must be one of/);
  noI({ ...LINE, strokeWidthEmu: 0 }, /strokeWidthEmu must be an integer/);
  noI({ ...LINE, strokeWidthEmu: 12.5 }, /strokeWidthEmu must be an integer/);
  noI({ ...LINE, strokeWidthEmu: 99999999 }, /strokeWidthEmu must be an integer/);
  noI({ ...LINE, flipH: 'yes' }, /flipH must be a boolean/);
  noI({ ...LINE, widthMm: 0, heightMm: 20 }, /widthMm must be an integer 1\.\.400 for a line/);
  noI({ ...LINE, heightMm: 401 }, /heightMm must be an integer 0\.\.400 for a line/);
  noI({ ...LINE, heightMm: -1 }, /heightMm must be an integer 0\.\.400 for a line/);
  noI({ type: 'rect', widthMm: 60, heightMm: 0, fill: 'FFE699', stroke: 'C00000', text: 'T' }, /integers 1\.\./);
  for (const name of ['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot']) assert.equal(okI({ ...LINE, strokeDash: name }).strokeDash, name, `the LIVE-measured name ${name}`);
  assert.deepEqual([...si.DASH_NAMES].sort(), ['dash', 'dashDot', 'dot', 'lgDash', 'lgDashDot', 'lgDashDotDot', 'solid', 'sysDash', 'sysDashDot', 'sysDashDotDot', 'sysDot']);
});

test('insert_shape plan: an arrowhead request is a NAMED refusal (arrowhead-not-supported-no-engine-setter), never a silent drop -- on a line and on any other shape', () => {
  const d = noI({ ...LINE, arrowhead: { head: 'triangle' } }, /arrowhead-not-supported-no-engine-setter/);
  assert.match(d, /step 0/);
  noI({ type: 'rect', widthMm: 60, heightMm: 20, fill: 'FFE699', stroke: 'C00000', text: 'T', arrowhead: 'triangle' }, /arrowhead-not-supported-no-engine-setter/);
});

test('insert_shape through the registered step schema + planner: a line step validates, an unproven dash / a text on a line / an arrowhead are refused with their names', () => {
  const v = shape => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [insertStep(shape)] } });
  assert.equal(v({ ...LINE, strokeWidthEmu: 38100, strokeDash: 'dash', flipH: true, flipV: false }).ok, true);
  assert.equal(v({ type: 'straightConnector1', widthMm: 40, heightMm: 10, stroke: '000000' }).ok, true);
  assert.equal(v({ ...LINE, strokeDash: 'lgDashDotDot' }).ok, true, 'all eleven OOXML names are LIVE-measured stored');
  assert.equal(v({ ...LINE, strokeDash: 'wavy' }).ok, false);
  assert.equal(v({ ...LINE, heightMm: 0 }).ok, true, 'a horizontal line');
  assert.equal(v({ ...LINE, widthMm: 0 }).ok, false);
  assert.equal(v({ type: 'rect', widthMm: 60, heightMm: 0, fill: 'FFE699', stroke: 'C00000', text: 'T' }).ok, false, 'a zero height stays refused for every non-line');
  assert.equal(v({ ...LINE, strokeWidthEmu: 0 }).ok, false);
  const t = v({ ...LINE, text: 'x' }); assert.equal(t.ok, false); assert.match(String(t.reason), /line.*no text/i);
  // GH #443 U2: the insert-time refusal stays, but the hint now points at the WORKING path (set_shape_line headEnd/tailEnd) instead of the now-false "no engine setter" claim
  const a = v({ ...LINE, arrowhead: { head: 'triangle' } }); assert.equal(a.ok, false); assert.match(String(a.reason), /arrowhead-not-supported-on-insert/); assert.match(String(a.reason), /set_shape_line/);
  const planned = planOperations({ steps: [insertStep({ ...LINE, strokeDash: 'sysDot' })] });
  assert.equal(planned.ok, true, planned.detail); assert.equal(planned.operations[0].strokeDash, 'sysDot');
});

// ---- insert_shape: the callCommand body ------------------------------------------------------------

function scripted(texts, over = {}) {
  const calls = [];
  const mkPara = text => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, AddDrawing(s) { calls.push('AddDrawing'); this.drawing = s; }, text });
  const elements = texts.map(mkPara);
  const doc = { GetElementsCount: () => elements.length, GetElement: i => elements[i], AddElement(i, p) { calls.push(`AddElement@${i}`); elements.splice(i, 0, p); } };
  const Api = {
    GetDocument: () => doc, CreateParagraph: () => mkPara(''),
    CreateRGBColor: (r, g, b) => ({ r, g, b }),
    CreateSolidFill: c => ({ fill: c }), CreateNoFill: () => { calls.push('noFill'); return { none: true }; },
    CreateStroke: (...a) => { calls.push(`stroke(${a.length === 2 ? a[0] : `${a[0]},${a[2]}`})`); return { w: a[0], dash: a[2] }; },
    CreateShape: (prst, w, h, fill, stroke) => {
      calls.push(`CreateShape(${prst},${w},${h})`);
      const s = { prst, w, h, fill, stroke, SetSize: (a, b) => { calls.push(`SetSize(${a},${b})`); return true; }, SetFlipH: v => { calls.push(`flipH(${v})`); return true; }, SetFlipV: v => { calls.push(`flipV(${v})`); return true; }, GetDocContent: () => { calls.push('GetDocContent'); return { GetElement: () => ({ AddText: t => calls.push(`text(${t})`) }) }; } };
      return s;
    },
    ...over,
  };
  return { Api, elements, calls };
}
const run = (body, Api) => new Function('Api', body)(Api);
const lowerI = op => si.lower(op, { kind: 'insert_shape_anchor', anchorText: ANCHOR });

test('commandBody (line): NO fill (CreateNoFill), the requested width and dash go into CreateStroke, NO text is written, the flips are applied BEFORE the shape lands, the insert is the LAST step', () => {
  const s = scripted(['x', ANCHOR, 'y']);
  run(lowerI(okI({ ...LINE, strokeWidthEmu: 38100, strokeDash: 'dash', flipH: true, flipV: false })).body, s.Api);
  assert.deepEqual(s.calls, ['noFill', 'stroke(38100,dash)', `CreateShape(line,${60 * MM},${20 * MM})`, 'flipH(true)', 'flipV(false)', 'AddDrawing', 'AddElement@2']);
  assert.equal(s.elements[2].drawing.prst, 'line');
  assert.ok(!s.calls.some(c => c === 'GetDocContent' || c.startsWith('text(')), 'a line has no text');
});

test('commandBody (line): without a dash the stroke is created with TWO arguments (the dash argument is never passed as undefined); a flip is applied only when requested; a missing flip setter leaves the document UNCHANGED', () => {
  const s = scripted(['x', ANCHOR, 'y']);
  run(lowerI(okI({ ...LINE })).body, s.Api);
  assert.deepEqual(s.calls, ['noFill', 'stroke(19050)', `CreateShape(line,${60 * MM},${20 * MM})`, 'AddDrawing', 'AddElement@2']);
  const noFlip = scripted(['x', ANCHOR, 'y'], { CreateShape: () => ({}) });
  run(lowerI(okI({ ...LINE, flipH: true })).body, noFlip.Api);
  assert.equal(noFlip.elements.length, 3); assert.ok(!noFlip.calls.some(c => c.startsWith('AddElement')));
  const noNoFill = scripted(['x', ANCHOR, 'y'], { CreateNoFill: undefined });
  run(lowerI(okI({ ...LINE })).body, noNoFill.Api);
  assert.equal(noNoFill.elements.length, 3, 'no CreateNoFill -> refuse, never a white fill');
});

test('commandBody (non-line): the existing text + fill path is unchanged, the stroke width / dash options are honoured', () => {
  const s = scripted(['x', ANCHOR, 'y']);
  run(lowerI(okI({ type: 'rect', widthMm: 60, heightMm: 20, fill: 'ffe699', stroke: 'C00000', text: 'T', strokeWidthEmu: 25400, strokeDash: 'sysDot' })).body, s.Api);
  assert.deepEqual(s.calls, ['stroke(25400,sysDot)', `CreateShape(rect,${60 * MM},${20 * MM})`, 'GetDocContent', 'text(T)', 'AddDrawing', 'AddElement@2']);
});

// ---- insert_shape: retry identity / verify ----------------------------------------------------------

const raw = (over = {}) => ({ index: 0, text: '', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous: ANCHOR, preset: 'line', fill: { type: 'noFill' }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: 'C00000' } },
  drawingType: 'inline', wrapType: 'through', behindDoc: false, hRel: 'column', hAlign: null, hOffset: 0, vRel: 'paragraph', vAlign: null, vOffset: 0, ...over });
const obs = (shapes, html = `<p>${ANCHOR}</p><p></p>`) => ({ primary: normalizeInventory({ html, document: { shapes, charts: [] } }) });

test('insert_shape retry identity (line): a line row with the SAME preset / size / stroke width + colour right after the anchor is SATISFIED -- its (empty / unreadable) text is not compared; a different preset / width / colour / size is APPLY', () => {
  const op = okI({ ...LINE });
  assert.equal(si.classify(obs([raw()]).primary, op).state, 'SATISFIED');
  assert.equal(si.classify(obs([raw({ text: 'UNOBSERVABLE:no-doc-content' })]).primary, op).state, 'SATISFIED', 'a line has no text to compare');
  assert.equal(si.classify(obs([raw({ preset: 'straightConnector1' })]).primary, op).state, 'APPLY');
  assert.equal(si.classify(obs([raw({ stroke: { widthEmu: 38100, color: { type: 'srgb', color: 'C00000' } } })]).primary, op).state, 'APPLY');
  assert.equal(si.classify(obs([raw({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: '111111' } } })]).primary, op).state, 'APPLY');
  assert.equal(si.classify(obs([raw({ cx: 61 * MM })]).primary, op).state, 'APPLY');
  assert.equal(si.classify(obs([]).primary, op).state, 'APPLY');
  const wide = okI({ ...LINE, strokeWidthEmu: 38100 });
  assert.equal(si.classify(obs([raw({ stroke: { widthEmu: 38100, color: { type: 'srgb', color: 'C00000' } } })]).primary, wide).state, 'SATISFIED');
});

test('insert_shape retry identity: a TEXT shape is still matched by its text (the existing identity is unchanged)', () => {
  const op = okI({ type: 'rect', widthMm: 60, heightMm: 20, fill: 'ffe699', stroke: 'C00000', text: 'T' });
  assert.equal(si.classify(obs([raw({ preset: 'rect', text: 'T', fill: { type: 'solid', color: { type: 'srgb', color: 'FFE699' } } })]).primary, op).state, 'SATISFIED');
  assert.equal(si.classify(obs([raw({ preset: 'rect', text: 'other' })]).primary, op).state, 'APPLY');
});

// ---- set_shape_line ------------------------------------------------------------------------------

test('set_shape_line plan: colour stays required; widthEmu? and dash? are optional and validated; an arrowhead is a NAMED refusal; the colour-only form is unchanged', () => {
  const plain = okE({});
  assert.equal(plain.stroke, '000000'); assert.equal(plain.widthEmu, undefined); assert.equal(plain.dash, undefined);
  const full = okE({ widthEmu: 38100, dash: 'dash' });
  assert.equal(full.widthEmu, 38100); assert.equal(full.dash, 'dash');
  noE({ dash: 'wavy' }, /dash must be one of solid \| dot \| dash/);
  assert.equal(okE({ dash: 'lgDashDotDot' }).dash, 'lgDashDotDot');
  noE({ widthEmu: 0 }, /widthEmu must be an integer/);
  noE({ widthEmu: 1.5 }, /widthEmu must be an integer/);
  noE({ arrowhead: { head: 'triangle' } }, /arrowhead-not-supported-no-engine-setter/);
  noE({ bogus: 1 }, /field-unsupported/);
  const v = extra => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [editStep(extra)] } });
  assert.equal(v({ widthEmu: 38100, dash: 'sysDot' }).ok, true);
  assert.equal(v({ dash: 'wavy' }).ok, false);
  // GH #443 U2: the schema-level HINT comes off set_shape_line (there is now a real path, headEnd/tailEnd) --
  // the literal `arrowhead` field is still an unknown field here, just without the (now-false) "no engine setter" hint
  const a = v({ arrowhead: 'triangle' }); assert.equal(a.ok, false); assert.match(String(a.reason), /unknown field/); assert.doesNotMatch(String(a.reason), /arrowhead-not-supported-no-engine-setter/);
});

test('set_shape_line: the OLD "no public arrowhead setter" claim no longer holds here -- GH #443 U2 headEnd/tailEnd write the arrowhead through the shape\'s own stored line descriptor', () => {
  // the plan()-level refusal of the literal `arrowhead` field name is UNCHANGED (a dead field name, distinct from headEnd/tailEnd)
  noE({ arrowhead: { head: 'triangle' } }, /arrowhead-not-supported-no-engine-setter/);
  // a headEnd/tailEnd-only call needs no stroke at all
  const headOnly = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }, 0);
  assert.equal(headOnly.ok, true, headOnly.detail);
  assert.equal(headOnly.operation.stroke, undefined);
  assert.deepEqual(headOnly.operation.headEnd, { type: 'triangle', width: 'sm', length: 'lg' });
  // width/length default to 'med'
  const defaulted = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, tailEnd: { type: 'oval' } }, 0);
  assert.deepEqual(defaulted.operation.tailEnd, { type: 'oval', width: 'med', length: 'med' });
  // neither stroke nor headEnd/tailEnd -> named refusal
  const bare = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR } }, 0);
  assert.equal(bare.ok, false); assert.match(bare.detail, /needs stroke, or headEnd \/ tailEnd/);
  // widthEmu/dash/opacity without stroke -> named refusal (they would otherwise be silently ignored)
  const orphanWidth = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, headEnd: { type: 'arrow' }, widthEmu: 38100 }, 0);
  assert.equal(orphanWidth.ok, false); assert.match(orphanWidth.detail, /widthEmu\/dash\/opacity need stroke too/);
  // an unknown headEnd.type / width / length, or an extra key, is a named refusal
  noE({ stroke: '000000', headEnd: { type: 'wavy' } }, /headEnd type must be one of/);
  noE({ stroke: '000000', headEnd: { type: 'triangle', width: 'xl' } }, /headEnd width must be one of/);
  noE({ stroke: '000000', headEnd: { type: 'triangle', bogus: 1 } }, /headEnd must be \{ type, width\?, length\? \}/);
  // the step schema accepts headEnd/tailEnd WITHOUT stroke
  const headOnlyStep = { intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, headEnd: { type: 'triangle' } };
  assert.equal(D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [headOnlyStep] } }).ok, true);
});

/** an existing shape whose GetLine() returns `stroke` (ToJSON / GetWidth / GetDashType as the engine offers them); `has` = false -> no GetLine at all */
function shapeObj(calls, stroke, rawImpl) { const o = { GetClassType: () => 'shape', SetLine: s => { calls.push(`SetLine(${JSON.stringify(s)})`); if (rawImpl && rawImpl.spPr) rawImpl.spPr.ln = s; return true; } }; if (stroke !== undefined) o.GetLine = () => stroke; if (rawImpl !== undefined) o.private_GetImpl = () => rawImpl; return o; }
const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });
function scriptedEdit(elements) {
  return { Api: { GetDocument: () => ({ GetElementsCount: () => elements.length, GetElement: i => elements[i] }), CreateRGBColor: (r, g, b) => ({ r, g, b }), CreateSolidFill: c => ({ solid: c }), CreateStroke: (...a) => (a.length === 2 ? { w: a[0], f: a[1] } : { w: a[0], f: a[1], d: a[2] }) } };
}
const TARGET = { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 };
function editRun(extra, stroke, rawImpl) { const calls = []; const { Api } = scriptedEdit([para(ANCHOR), para('', [shapeObj(calls, stroke, rawImpl)])]); const r = run(se.lower(okE(extra), TARGET).body, Api); return { r, calls }; }
const BLACK = '"f":{"solid":{"r":0,"g":0,"b":0}}';

test('set_shape_line body: a FULLY specified call (width + dash) needs no read of the existing stroke; the colour-only / partial forms PRESERVE the omitted width / dash from the EXISTING stroke (owner decision, round 2)', () => {
  const full = editRun({ widthEmu: 38100, dash: 'dash' });
  assert.deepEqual(full.r, { ok: true }); assert.deepEqual(full.calls, [`SetLine({"w":38100,${BLACK},"d":"dash"})`], 'no GetLine needed when nothing is omitted');
  const colourOnly = editRun({}, { ToJSON: () => JSON.stringify({ fill: {}, w: 38100, prstDash: 'sysDot' }) });
  assert.deepEqual(colourOnly.r, { ok: true }); assert.deepEqual(colourOnly.calls, [`SetLine({"w":38100,${BLACK},"d":"sysDot"})`], 'the EXISTING width AND dash survive a colour-only edit');
  const widthGiven = editRun({ widthEmu: 9525 }, { ToJSON: () => JSON.stringify({ w: 99, prstDash: 'dash' }) });
  assert.deepEqual(widthGiven.calls, [`SetLine({"w":9525,${BLACK},"d":"dash"})`], 'the requested width wins, the dash is kept');
  const dashGiven = editRun({ dash: 'lgDash' }, { ToJSON: () => JSON.stringify({ w: 25400, prstDash: 'solid' }) });
  assert.deepEqual(dashGiven.calls, [`SetLine({"w":25400,${BLACK},"d":"lgDash"})`], 'the requested dash wins, the width is kept');
  const solid = editRun({}, { ToJSON: () => JSON.stringify({ w: 19050, prstDash: 'solid' }) });
  assert.deepEqual(solid.calls, [`SetLine({"w":19050,${BLACK},"d":"solid"})`]);
});

test('set_shape_line body: the existing stroke is read by ToJSON first, then GetWidth / GetDashType; an unreadable width / dash, a missing GetLine, an arrowhead or a custom dash is a NAMED refusal and SetLine is NEVER called', () => {
  const viaGetters = editRun({}, { ToJSON: () => { throw new Error('nope'); }, GetWidth: () => 12700, GetDashType: () => 'dashDot' });
  assert.deepEqual(viaGetters.calls, [`SetLine({"w":12700,${BLACK},"d":"dashDot"})`]);
  const refused = (extra, stroke) => { const x = editRun(extra, stroke); assert.equal(x.r.ok, false); assert.deepEqual(x.calls, [], 'SetLine never called'); return x.r.reason; };
  assert.equal(refused({}, undefined), 'line-unreadable-cannot-preserve');
  assert.equal(refused({}, { ToJSON: () => JSON.stringify({ prstDash: 'dash' }) }), 'line-width-unreadable-cannot-preserve');
  assert.equal(refused({}, { ToJSON: () => JSON.stringify({ w: 0, prstDash: 'dash' }) }), 'line-width-unreadable-cannot-preserve');
  assert.equal(refused({}, { ToJSON: () => JSON.stringify({ w: 19050 }) }), 'line-dash-unreadable-cannot-preserve');
  assert.equal(refused({}, { ToJSON: () => JSON.stringify({ w: 19050, prstDash: 'wavy' }) }), 'line-dash-unreadable-cannot-preserve');
  assert.equal(refused({}, { ToJSON: () => JSON.stringify({ w: 19050 }), GetDashType: () => 5 }), 'line-dash-unreadable-cannot-preserve');
  assert.equal(refused({ widthEmu: 9525 }, { ToJSON: () => JSON.stringify({ w: 19050 }) }), 'line-dash-unreadable-cannot-preserve', 'a given width does not excuse an unreadable dash');
  assert.equal(refused({}, { ToJSON: () => JSON.stringify({ w: 19050, prstDash: 'dash', tailEnd: { type: 'triangle' } }) }), 'line-has-arrowhead-or-custom-dash-cannot-preserve');
  assert.equal(refused({ widthEmu: 9525 }, { ToJSON: () => JSON.stringify({ w: 19050, ln: { custDash: { ds: [1] } } }) }), 'line-has-arrowhead-or-custom-dash-cannot-preserve');
  const harmless = editRun({}, { ToJSON: () => JSON.stringify({ w: 19050, prstDash: 'dash', headEnd: { type: 'none' }, tailEnd: { type: 'none' } }) });
  assert.deepEqual(harmless.r, { ok: true }, 'an arrowhead of type none is no arrowhead');
});

// GH #443 U2: headEnd/tailEnd write through the word Bridge /12 (docx.shape.lineEnds.write/v1),
// never through private_GetImpl() in this file (the direct-internal-guard owner decision,
// 2026-10-08 point 7) -- the body calls the global `__eoGh443U2LineEndsWrite(fields)`, which
// docx-driver.cjs's own prelude (gh443U2LineEndsWriteClientOnly()) defines in the real pipeline.
// A fake is injected as a GLOBAL for the duration of each test (the SAME scope-resolution `run()`
// already relies on for every other bare identifier the generated body references), restored after.
function withLineEndsBridge(fn, impl) {
  const had = Object.prototype.hasOwnProperty.call(global, '__eoGh443U2LineEndsWrite'); const prev = global.__eoGh443U2LineEndsWrite;
  global.__eoGh443U2LineEndsWrite = fn;
  try { return impl(); } finally { if (had) global.__eoGh443U2LineEndsWrite = prev; else delete global.__eoGh443U2LineEndsWrite; }
}
/** editRun, but for a headEnd/tailEnd-ONLY call -- okE()/editStep() always inject stroke:'000000', which this must NOT carry */
function editRunHeadEndOnly(extra) {
  const p = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, ...extra }, 0);
  assert.equal(p.ok, true, p.detail); assert.equal(p.operation.stroke, undefined, 'this helper is for stroke-less calls only');
  const calls = []; const { Api } = scriptedEdit([para(ANCHOR), para('', [shapeObj(calls, undefined, undefined)])]);
  const r = run(se.lower(p.operation, TARGET).body, Api);
  return { r, calls };
}
test('set_shape_line lower(): a headEnd/tailEnd request sets meta.bridgeLineEndsWrite, carrying NAMES (never codes) -- the Bridge handler owns the enum, not this file', () => {
  const op = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, headEnd: { type: 'triangle', width: 'sm', length: 'lg' }, tailEnd: { type: 'oval' } }, 0).operation;
  const lowered = se.lower(op, TARGET);
  assert.equal(lowered.meta.bridgeLineEndsWrite, true);
  assert.deepEqual(lowered.meta.headEnd, { type: 'triangle', width: 'sm', length: 'lg' });
  assert.deepEqual(lowered.meta.tailEnd, { type: 'oval', width: 'med', length: 'med' });
  const colourOnly = se.lower(okE({}), TARGET);
  assert.equal(colourOnly.meta.bridgeLineEndsWrite, undefined, 'a colour-only call never sets the flag');
});
test('set_shape_line body (headEnd/tailEnd): no __eoGh443U2LineEndsWrite defined -- NAMED refusal (the prelude must be present, never a silent no-op)', () => {
  const { r, calls } = editRunHeadEndOnly({ headEnd: { type: 'triangle' } });
  assert.equal(r.ok, false); assert.equal(r.reason, 'no-line-ends-write-bridge');
  assert.deepEqual(calls, [], 'SetLine (colour path) never called either');
});
test('set_shape_line body (headEnd/tailEnd): the Bridge gate/write refusal reason is forwarded as-is', () => {
  const r = withLineEndsBridge(() => ({ ok: false, stage: 'bridge-write-gate', reason: 'CAPABILITY_MISSING', mutation: 'NONE' }), () => editRunHeadEndOnly({ headEnd: { type: 'triangle' } }).r);
  assert.equal(r.ok, false); assert.equal(r.reason, 'CAPABILITY_MISSING');
});
test('set_shape_line body (headEnd/tailEnd): happy path -- __eoGh443U2LineEndsWrite is called with afterParagraph/ordinal (re-resolved, never a cached shape reference) + the requested end(s) renamed to the Bridge/12 handler\'s OWN contract (type/w/len, never width/length -- GH #443 U2b review finding, LIVE on the rev12 candidate: the product schema\'s width/length never reached the handler\'s w/len, which silently defaulted both to "med"); a headEnd-only call leaves tailEnd out of fields and never touches the colour path', () => {
  let seen = null;
  const r = withLineEndsBridge(fields => { seen = fields; return { ok: true }; }, () => editRunHeadEndOnly({ headEnd: { type: 'triangle', width: 'sm', length: 'lg' } }));
  assert.deepEqual(r.r, { ok: true });
  assert.equal(r.calls.length, 0, 'the colour path (SetLine) never runs for a headEnd-only call');
  assert.deepEqual(seen, { afterParagraph: ANCHOR, ordinal: 1, headEnd: { type: 'triangle', w: 'sm', len: 'lg' } });
  assert.equal('width' in seen.headEnd, false, 'the product-schema name never reaches the Bridge -- w/len only');
  assert.equal('tailEnd' in seen, false, 'tailEnd was not requested, so it is not in fields at all');
});
test('set_shape_line body (headEnd/tailEnd): both ends in one call reach the Bridge together, each independently renamed to w/len', () => {
  let seen = null;
  const r = withLineEndsBridge(fields => { seen = fields; return { ok: true }; }, () => editRunHeadEndOnly({ headEnd: { type: 'oval' }, tailEnd: { type: 'none', width: 'lg' } }));
  assert.deepEqual(r.r, { ok: true });
  assert.deepEqual(seen, { afterParagraph: ANCHOR, ordinal: 1, headEnd: { type: 'oval', w: 'med', len: 'med' }, tailEnd: { type: 'none', w: 'lg', len: 'med' } });
});
test('set_shape_line body: a COMBINED call (stroke + headEnd) writes the colour (SetLine) BEFORE calling the Bridge for the arrowhead', () => {
  const calls = [];
  const shape = shapeObj(calls, { ToJSON: () => JSON.stringify({ w: 19050, prstDash: 'dash' }) });
  const { Api } = scriptedEdit([para(ANCHOR), para('', [shape])]);
  const order = [];
  const r = withLineEndsBridge(() => { order.push('bridge'); return { ok: true }; }, () => {
    const originalSetLine = shape.SetLine; shape.SetLine = (...a) => { order.push('setline'); return originalSetLine(...a); };
    return run(se.lower(okE({ widthEmu: 38100, headEnd: { type: 'arrow' } }), TARGET).body, Api);
  });
  assert.deepEqual(r, { ok: true });
  assert.deepEqual(order, ['setline', 'bridge'], 'the colour write happens strictly before the Bridge call');
  assert.equal(calls.length, 1);
});

// GH #443 U2 review finding (LIVE, the rev12 candidate): wholeTaskChecks' fallback branch (every intent this
// family does not name explicitly) called lineMatches(t.row, op.stroke, ...) UNCONDITIONALLY --
// for a headEnd/tailEnd-ONLY request op.stroke is undefined, and lineMatches compares the row's
// REAL, already-stored colour against `undefined`, which can never match. The Bridge write itself
// landed correctly (stored a:headEnd/a:tailEnd exactly as requested, colour/width/witness
// unchanged) -- only this whole-task sanity check was wrong, turning a successful write into
// receipt.ok:false / EXECUTION_FAILED / whole-task-verification-failed.
test('wholeTaskChecks: a headEnd/tailEnd-ONLY request (op.stroke undefined) passes -- it does NOT call lineMatches against an undefined colour (the LIVE rev12-candidate defect this fixes)', () => {
  const op = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, headEnd: { type: 'triangle' } }, 0).operation;
  assert.equal(op.stroke, undefined, 'sanity: this op really is stroke-less');
  const row = raw({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: 'C00000' } } }); // the row's REAL, already-stored colour -- never equal to `undefined`
  const result = se.wholeTaskChecks(op, obs([row]));
  assert.equal(result.length, 1);
  assert.equal(result[0].ok, true, JSON.stringify(result));
  assert.match(result[0].name, /line end\(s\) written/);
  assert.deepEqual(result[0].notProven, ['lineEnds-not-read-back-in-session']);
});
test('wholeTaskChecks RED CONTROL: the SAME headEnd-only op still fails when the target row is unresolvable (never a false pass regardless of the colour question)', () => {
  const op = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, headEnd: { type: 'triangle' } }, 0).operation;
  const result = se.wholeTaskChecks(op, obs([])); // no shape at the target at all
  assert.equal(result[0].ok, false);
});
test('wholeTaskChecks: a COLOUR request (op.stroke defined) is UNCHANGED -- it still asserts the real stored colour, headEnd/tailEnd or not', () => {
  const opColourOnly = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: 'C00000' }, 0).operation;
  const matchingRow = raw({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: 'C00000' } } });
  assert.equal(se.wholeTaskChecks(opColourOnly, obs([matchingRow]))[0].ok, true);
  const wrongColourRow = raw({ stroke: { widthEmu: 19050, color: { type: 'srgb', color: '111111' } } });
  assert.equal(se.wholeTaskChecks(opColourOnly, obs([wrongColourRow]))[0].ok, false, 'a REAL colour mismatch must still fail -- this fix only exempts the stroke-less case');
  // combined (stroke + headEnd): still the colour-asserting branch, same as colour-only
  const opCombined = se.plan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: 'C00000', headEnd: { type: 'arrow' } }, 0).operation;
  assert.equal(se.wholeTaskChecks(opCombined, obs([matchingRow]))[0].ok, true);
  assert.equal(se.wholeTaskChecks(opCombined, obs([wrongColourRow]))[0].ok, false);
});

test('set_shape_line classify: colour-only SATISFIED on the exact colour (the omitted width / dash are preserved, so nothing else would change); with a width it needs the width too; with a DASH it is NEVER satisfied from the live read -- APPLY, idempotent', () => {
  const row = (color, widthEmu = 19050) => raw({ preset: 'rect', text: 'T', stroke: { widthEmu, color: { type: 'srgb', color } } });
  const o = obs([row('000000')]).primary; const withShape = { ...o };
  assert.equal(se.classify(withShape, okE({})).state, 'SATISFIED');
  assert.equal(se.classify(withShape, okE({ widthEmu: 19050 })).state, 'SATISFIED');
  assert.equal(se.classify(withShape, okE({ widthEmu: 38100 })).state, 'APPLY');
  assert.equal(se.classify(withShape, okE({ dash: 'dash' })).state, 'APPLY', 'the dash cannot be proven from the live read');
  assert.equal(se.classify(withShape, okE({ widthEmu: 19050, dash: 'dash' })).state, 'APPLY');
});

test('set_shape_line verify: the width is compared when requested; the evidence NAMES that the dash is not read back in-session (the stored XML is the proof)', () => {
  const mk = (color, widthEmu) => obs([raw({ preset: 'rect', text: 'T', stroke: { widthEmu, color: { type: 'srgb', color } } })]);
  const opW = okE({ widthEmu: 38100 });
  assert.equal(se.verifyPrimitive(opW, mk('000000', 19050), mk('000000', 38100)).ok, true);
  assert.equal(se.verifyPrimitive(opW, mk('000000', 19050), mk('000000', 19050)).ok, false);
  // an OMITTED width is PRESERVED: a silent width reset between before and after fails the verify
  const opK = okE({});
  assert.equal(se.verifyPrimitive(opK, mk('000000', 38100), mk('000000', 38100)).ok, true);
  const reset = se.verifyPrimitive(opK, mk('000000', 38100), mk('000000', 19050));
  assert.equal(reset.ok, false); assert.equal(reset.evidence.widthPreserved, false);
  const opD = okE({ dash: 'dash' });
  const r = se.verifyPrimitive(opD, mk('000000', 19050), mk('000000', 19050));
  assert.equal(r.ok, true);
  assert.equal(r.evidence.dashReadBackInSession, false);
  assert.match(String(r.evidence.dashNote), /stored/i);
});

// ---- read: the STORED dash + flips ---------------------------------------------------------------

const wsp = ({ cx = 2160000, cy = 720000, spPr = '', txbx = false, body = '<wps:bodyPr/>' } = {}) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="${cx}" cy="${cy}"/></wp:inline><a:graphic><a:graphicData><wps:wsp>${spPr}${txbx ? '<wps:txbx><w:txbxContent><w:p><w:r><w:t>T</w:t></w:r></w:p></w:txbxContent></wps:txbx>' : ''}${body}</wps:wsp></a:graphicData></a:graphic></w:drawing></w:r></w:p>`;
const SPPR = (xfrm, ln) => `<wps:spPr><a:xfrm${xfrm}><a:off x="0" y="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>${ln}</wps:spPr>`;

test('storedTextBoxes: every shape carries `line` { dash, flipH, flipV } -- the stored a:prstDash val, the stored flip attributes (1|true -> true, 0|false -> false), null when not stored (never a default guess)', () => {
  const r = tb.storedTextBoxes(`<w:body>${wsp({ spPr: SPPR(' flipH="1" flipV="0"', '<a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="sysDot"/></a:ln>') })}${wsp({ spPr: SPPR('', '<a:ln w="1"><a:noFill/></a:ln>') })}${wsp({ spPr: SPPR(' flipV="true"', '<a:ln><a:prstDash val="dash"/></a:ln>'), txbx: true })}${wsp({ spPr: '' })}</w:body>`);
  assert.deepEqual(r.boxes[0].line, { dash: 'sysDot', flipH: true, flipV: false });
  assert.deepEqual(r.boxes[1].line, { dash: null, flipH: null, flipV: null });
  assert.deepEqual(r.boxes[2].line, { dash: 'dash', flipH: null, flipV: true });
  assert.deepEqual(r.boxes[3].line, { dash: null, flipH: null, flipV: null });
});

test('attachTextBoxes: returns `lines` for EVERY shape on the SAME reconciled join (a text box keeps its textbox object); a LINE row whose live text is a named gap still joins by count + extent; a text box with a gap text does NOT', () => {
  const stored = tb.storedTextBoxes(`<w:body>${wsp({ spPr: SPPR(' flipH="1"', '<a:ln><a:prstDash val="dash"/></a:ln>') })}${wsp({ txbx: true })}</w:body>`);
  const live = [{ text: '', widthEmu: 2160000, heightEmu: 720000 }, { text: 'T', widthEmu: 2160000, heightEmu: 720000 }];
  const ok = tb.attachTextBoxes(live, stored);
  assert.equal(ok.reconciled, true);
  const dfv = l => ({ dash: l.dash, flipH: l.flipH, flipV: l.flipV });   // GH #444 U2 adds endpoints / rotation / connection to a LINE-preset entry; the three #443 fields are unchanged
  assert.deepEqual(ok.lines.map(dfv), [{ dash: 'dash', flipH: true, flipV: null }, { dash: null, flipH: null, flipV: null }]);
  assert.equal(ok.textboxes[0], null); assert.deepEqual(ok.textboxes[1].paragraphs, ['T']);
  const gapLine = tb.attachTextBoxes([{ ...live[0], text: 'UNOBSERVABLE:no-doc-content' }, live[1]], stored);
  assert.equal(gapLine.reconciled, true, 'a line has no text to reconcile on');
  const gapBox = tb.attachTextBoxes([live[0], { ...live[1], text: 'UNOBSERVABLE:x' }], stored);
  assert.equal(gapBox.reconciled, false);
  assert.equal(gapBox.lines, null);
});

function buildStoredZip(entries) {
  const locals = []; const centrals = []; let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8'); const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(data.length, 22); local.writeUInt16LE(nameBuf.length, 26);
    const le = Buffer.concat([local, nameBuf, data]); locals.push(le);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt32LE(data.length, 20); c.writeUInt16LE(nameBuf.length, 28); c.writeUInt32LE(offset, 42);
    centrals.push(Buffer.concat([c, nameBuf])); offset += le.length;
  }
  const lb = Buffer.concat(locals); const cb = Buffer.concat(centrals); const e = Buffer.alloc(22);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(entries.length, 10); e.writeUInt32LE(cb.length, 12); e.writeUInt32LE(lb.length, 16);
  return Buffer.concat([lb, cb, e]);
}
const pkgOf = xml => buildStoredZip([['word/document.xml', Buffer.from(xml, 'utf8')]]);
const rawRow = (over = {}) => ({ index: 0, text: '', cx: 2160000, cy: 720000, paragraph: '', previous: ANCHOR, preset: 'line', fill: { type: 'noFill' }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, drawingType: 'inline', wrapType: 'through', behindDoc: false, hRel: 'column', hAlign: null, hOffset: 0, vRel: 'paragraph', vAlign: null, vOffset: 0, ...over });
async function readShapes(shapes, source) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: `<p>${ANCHOR}</p>`, document: { shapes, charts: [] } } }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_shapes' }, 'docx', source);
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result;
}

test('read_shapes: the row carries stroke.dash (stored a:prstDash, null when none) and flipH / flipV (stored); preset line / straightConnector1 pass through; the earlier stroke fields are untouched', async () => {
  const xml = `<w:document><w:body>${wsp({ spPr: SPPR(' flipH="1"', '<a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="sysDot"/></a:ln>') })}${wsp({ spPr: SPPR('', '<a:ln w="19050"><a:noFill/></a:ln>') })}</w:body></w:document>`;
  const res = await readShapes([rawRow(), rawRow({ index: 1, preset: 'straightConnector1' })], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.equal(res.shapes[0].preset, 'line');
  assert.deepEqual(res.shapes[0].stroke, { widthEmu: 19050, color: { type: 'srgb', color: '000000' }, dash: 'sysDot' });
  assert.equal(res.shapes[0].flipH, true); assert.equal(res.shapes[0].flipV, null);
  assert.equal(res.shapes[1].preset, 'straightConnector1');
  assert.equal(res.shapes[1].stroke.dash, null); assert.equal(res.shapes[1].flipH, null);
});

test('read_shapes: no package source / a failed read / an unreconciled join -> stroke.dash and flipH / flipV are ONE named gap, the live fields still returned', async () => {
  const a = await readShapes([rawRow()], null);
  assert.match(String(a.shapes[0].stroke.dash), /^UNOBSERVABLE:line-stored-read-unavailable:no-broker-package-source$/);
  assert.match(String(a.shapes[0].flipH), /^UNOBSERVABLE:line-stored-read-unavailable:/);
  assert.equal(a.shapes[0].stroke.widthEmu, 19050);
  const xml = `<w:document><w:body>${wsp({ txbx: true, cx: 5 })}</w:body></w:document>`;
  const b = await readShapes([rawRow({ text: 'T' })], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.match(String(b.shapes[0].stroke.dash), /^UNOBSERVABLE:line-stored-join-unreconciled:extent-differs-at-position-0$/, 'a TEXT BOX with a different extent still breaks the whole join, as before');
  const c = await readShapes([rawRow(), rawRow({ index: 1 })], { readPackage: async () => ({ ok: true, bytes: pkgOf(`<w:document><w:body>${wsp({ spPr: SPPR(' flipH="1"', '<a:ln><a:prstDash val="dash"/></a:ln>') })}</w:body></w:document>`) }) }).catch(e => e);
  assert.ok(c instanceof Error || c.shapes.length === 2);
  const nostroke = await readShapes([rawRow({ stroke: 'UNOBSERVABLE:x' })], null);
  assert.equal(nostroke.shapes[0].stroke, 'UNOBSERVABLE:x', 'a gap stroke is not turned into an object');
});

test('the tool descriptions say it: read_shapes names dash / flips, insert_shape names the line presets + the arrowhead refusal', () => {
  const rt = require('../../src/server/read-tools.cjs');
  const text = JSON.stringify(rt);
  // R2: the docx_read operation catalogue moved verbatim from read-tools.cjs to docx-read-contract.cjs
  const src = require('node:fs').readFileSync(require.resolve('../../src/server/docx-read-contract.cjs'), 'utf8');
  assert.match(src, /GH #443 U2[^']*dash/);
  const wt = D.DOCX_STEP_SCHEMAS.insert_shape.description;
  assert.match(wt, /straightConnector1/); assert.match(wt, /arrowhead-not-supported-no-engine-setter/);
  assert.match(D.DOCX_STEP_SCHEMAS.set_shape_line.description || '', /widthEmu/);
  assert.ok(text.length > 0);
});

// ---- round 3: ONE sub-millimetre line must not take the whole line-props read down -------------------

test('attachTextBoxes (round 3): a LINE row whose live extent differs (a sub-millimetre line read back rounded) gaps THAT ROW only -- the other rows still read, a text box with a different extent still breaks the whole join', () => {
  const stored = tb.storedTextBoxes(`<w:body>${wsp({ spPr: SPPR(' flipH="1"', '<a:ln><a:prstDash val="dash"/></a:ln>') })}${wsp({ cy: 100, spPr: SPPR('', '<a:ln><a:prstDash val="sysDot"/></a:ln>') })}${wsp({ txbx: true, spPr: SPPR('', '<a:ln/>') })}</w:body>`);
  const live = [{ text: '', widthEmu: 2160000, heightEmu: 720000 }, { text: '', widthEmu: 2160000, heightEmu: 0 }, { text: 'T', widthEmu: 2160000, heightEmu: 720000 }];
  const r = tb.attachTextBoxes(live, stored);
  assert.equal(r.reconciled, true);
  assert.deepEqual({ dash: r.lines[0].dash, flipH: r.lines[0].flipH, flipV: r.lines[0].flipV }, { dash: 'dash', flipH: true, flipV: null });
  assert.match(String(r.lines[1]), /^UNOBSERVABLE:line-stored-row-extent-differs:live=2160000x0:stored=2160000x100$/);
  assert.deepEqual({ dash: r.lines[2].dash, flipH: r.lines[2].flipH, flipV: r.lines[2].flipV }, { dash: null, flipH: null, flipV: null });
  assert.deepEqual(r.textboxes[2].paragraphs, ['T']);
  const textBoxOff = tb.attachTextBoxes([live[0], live[1], { ...live[2], heightEmu: 5 }], stored);
  assert.equal(textBoxOff.reconciled, false); assert.equal(textBoxOff.reason, 'extent-differs-at-position-2');
  const textOff = tb.attachTextBoxes([live[0], { ...live[1], text: 'not empty' }, live[2]], stored);
  assert.equal(textOff.reconciled, false, 'a no-text row with live text is a misalignment, not a rounding');
});

test('read_shapes (round 3): through the real pipeline a sub-millimetre line gaps ITS row only; the other lines keep stroke.dash / flips', async () => {
  const xml = `<w:document><w:body>${wsp({ spPr: SPPR(' flipH="1"', '<a:ln><a:prstDash val="sysDot"/></a:ln>') })}${wsp({ cy: 100, spPr: SPPR('', '<a:ln><a:prstDash val="dash"/></a:ln>') })}${wsp({ spPr: SPPR(' flipV="1"', '<a:ln><a:prstDash val="solid"/></a:ln>') })}</w:body></w:document>`;
  const res = await readShapes([rawRow(), rawRow({ index: 1, cy: 0 }), rawRow({ index: 2 })], { readPackage: async () => ({ ok: true, bytes: pkgOf(xml) }) });
  assert.equal(res.shapes[0].stroke.dash, 'sysDot'); assert.equal(res.shapes[0].flipH, true);
  assert.match(String(res.shapes[1].stroke.dash), /^UNOBSERVABLE:line-stored-row-extent-differs:/); assert.match(String(res.shapes[1].flipH), /^UNOBSERVABLE:line-stored-row-extent-differs:/);
  assert.equal(res.shapes[1].stroke.widthEmu, 19050, 'the live fields of the gapped row are still returned');
  assert.equal(res.shapes[2].stroke.dash, 'solid'); assert.equal(res.shapes[2].flipV, true);
});

test('insert_shape (horizontal line): heightMm 0 plans heightEmu 0; the body creates the line at 1 mm (the engine replaces a zero CREATE height) and sizes it to height 0 BEFORE it lands; a missing SetSize leaves the document UNCHANGED; a non-zero height is created as asked, with NO SetSize', () => {
  const h = okI({ type: 'straightConnector1', widthMm: 50, heightMm: 0, stroke: '0000ff', strokeWidthEmu: 38100 });
  assert.equal(h.heightEmu, 0);
  const s = scripted(['x', ANCHOR, 'y']);
  run(lowerI(h).body, s.Api);
  assert.deepEqual(s.calls, ['noFill', 'stroke(38100)', 'CreateShape(straightConnector1,1800000,36000)', 'SetSize(1800000,0)', 'AddDrawing', 'AddElement@2']);
  const noSetSize = scripted(['x', ANCHOR, 'y'], { CreateShape: () => ({}) });
  run(lowerI(h).body, noSetSize.Api);
  assert.equal(noSetSize.elements.length, 3); assert.ok(!noSetSize.calls.some(c => c.startsWith('AddElement')));
  const normal = scripted(['x', ANCHOR, 'y']);
  run(lowerI(okI({ ...LINE })).body, normal.Api);
  assert.ok(!normal.calls.some(c => c.startsWith('SetSize')), 'no SetSize for a normal height');
});

test('insert_shape retry identity (horizontal line): a live row with height 0 (or 1) EMU after the anchor is the SAME line; a 914400 EMU row (the engine default) is not', () => {
  const op = okI({ type: 'straightConnector1', widthMm: 50, heightMm: 0, stroke: '0000ff' });
  const row = over => raw({ preset: 'straightConnector1', cx: 50 * MM, cy: 0, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '0000FF' } }, ...over });
  assert.equal(si.classify(obs([row()]).primary, op).state, 'SATISFIED');
  assert.equal(si.classify(obs([row({ cy: 1 })]).primary, op).state, 'SATISFIED');
  assert.equal(si.classify(obs([row({ cy: 914400 })]).primary, op).state, 'APPLY');
});
