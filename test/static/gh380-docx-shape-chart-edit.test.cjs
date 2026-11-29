'use strict';

/**
 * GH #380 U2b (offline): `shape-edit` / `chart-edit` (src/adapters/docx/families/shape-edit.cjs,
 * chart-edit.cjs) and the shared chain-walk resolver (drawing-resolve.cjs). plan/classify/resolve/
 * verify run against fabricated `normalizeInventory` observations; the callCommand body runs via
 * `new Function('Api', body)(Api)` against SCRIPTED ApiDocument stand-ins -- no editor, no VM, the
 * SAME convention gh309/gh323's own tests use. What the real editor does is covered by the GH #380
 * U2a LIVE probe (test/live/docx-gh380-shape-chart-edit-delete-probe.live.cjs, round 1) and the
 * LIVE release-acceptance harness (test/live/docx-shape-chart-edit-delete-product.live.cjs, not run
 * by this unit's author).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const ce = require('../../src/adapters/docx/families/chart-edit.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

const ANCHOR = 'GH380 anchor';
const OTHER_ANCHOR = 'GH380 other anchor';
const MM = 36000;

// ---- raw driver-shape rows (docx-shapes-read.cjs / docx-charts-read.cjs row shape), through the REAL normalizeInventory ----
const shapeRow = (previous, over = {}) => ({ index: 0, text: 'txt', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } }, ...over });
const chartRow = (previous, over = {}) => ({ index: 0, type: 'bar', cx: 90 * MM, cy: 60 * MM, paragraph: '', previous, seriesJson: JSON.stringify([{ name: 'S', values: [1, 2] }]), categoriesJson: JSON.stringify(['A', 'B']), title: null, legend: null, ...over });
const obs = (shapes = [], charts = [], html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes, charts } }) });

const sPlan = (step, lib = se) => { const p = lib.plan(step, 0); assert.equal(p.ok, true, p.detail); return p.operation; };

// ---- plan -----------------------------------------------------------------------------------------

test('plan: shape-edit takes { afterParagraph, ordinal? } + the intent-specific field, refuses extra/missing fields and a bad ordinal', () => {
  const resize = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 40, heightMm: 20 });
  assert.deepEqual(resize.selector, { afterParagraph: ANCHOR, ordinal: 1 });
  assert.equal(resize.widthEmu, 40 * MM);
  const fill = sPlan({ intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR, ordinal: 2 }, fill: 'ff0000' });
  assert.equal(fill.fill, 'FF0000', 'upper-cased');
  assert.equal(fill.selector.ordinal, 2);
  const line = sPlan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: 'abcdef' });
  assert.equal(line.stroke, 'ABCDEF');
  const del = sPlan({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR } });
  assert.equal(del.preservationMode, 'PRIMITIVE_INTEGRAL');

  const no = step => assert.equal(se.plan(step, 0).ok, false, JSON.stringify(step));
  no({ intent: 'resize_shape', selector: {}, widthMm: 1, heightMm: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: '' }, widthMm: 1, heightMm: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR, ordinal: 0 }, widthMm: 1, heightMm: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR, extra: 1 }, widthMm: 1, heightMm: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 0, heightMm: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 401, heightMm: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 1, heightMm: 1, extra: 1 });
  no({ intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: 'zzzzzz' });
  no({ intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: 'ff00' });
  no({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR } }); // missing stroke
  no({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR }, extra: 1 });
  no({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 1, heightMm: 1 }); // wrong family
});

test('plan: chart-edit takes { afterParagraph, ordinal? } + its field, refuses extra/missing fields and an out-of-range size', () => {
  const resize = sPlan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 80, heightMm: 50 }, ce);
  assert.equal(resize.widthEmu, 80 * MM);
  const del = sPlan({ intent: 'delete_chart', selector: { afterParagraph: ANCHOR, ordinal: 3 } }, ce);
  assert.equal(del.selector.ordinal, 3);
  const no = step => assert.equal(ce.plan(step, 0).ok, false, JSON.stringify(step));
  no({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 9, heightMm: 50 }); // below MIN_MM (10)
  no({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 401, heightMm: 50 });
  no({ intent: 'delete_chart', selector: { afterParagraph: ANCHOR }, extra: 1 });
  no({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 1, heightMm: 1 }); // wrong family
});

test('wired: planOperations routes all six intents through the adapter (routed + coded, UNRELEASED -- capabilities.cjs NEW_INTENTS)', () => {
  for (const [intent, extra] of [['resize_shape', { widthMm: 10, heightMm: 10 }], ['set_shape_fill', { fill: 'FF0000' }], ['set_shape_line', { stroke: '000000' }], ['delete_shape', {}], ['resize_chart', { widthMm: 10, heightMm: 10 }], ['delete_chart', {}]]) {
    const planned = planOperations({ steps: [{ intent, selector: { afterParagraph: ANCHOR }, ...extra }] });
    assert.equal(planned.ok, true, `${intent}: ${planned.detail}`);
    assert.equal(planned.operations[0].preservationMode, 'PRIMITIVE_INTEGRAL');
  }
});

// ---- classify / resolve: the chain walk, ordinal 1 and 2, ambiguity ---------------------------------

test('classify/resolve: ordinal 1 resolves the shape right after the anchor; APPLY when not yet matching, SATISFIED on a retry at the same value', () => {
  const o = obs([shapeRow(ANCHOR)]);
  const resize = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 60, heightMm: 20 });
  assert.equal(se.classify(o.primary, resize).state, 'SATISFIED', 'already that size');
  const resizeOther = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 61, heightMm: 20 });
  assert.equal(se.classify(o.primary, resizeOther).state, 'APPLY');
  const t = se.resolve(o.primary, resize.selector, { operation: resize });
  assert.deepEqual(t.target, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
});

test('classify: set_shape_fill / set_shape_line SATISFIED only on the exact requested colour', () => {
  const o = obs([shapeRow(ANCHOR)]);
  const fillSame = sPlan({ intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: 'FF0000' });
  assert.equal(se.classify(o.primary, fillSame).state, 'SATISFIED');
  const fillOther = sPlan({ intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: '00FF00' });
  assert.equal(se.classify(o.primary, fillOther).state, 'APPLY');
  const lineSame = sPlan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: '000000' });
  assert.equal(se.classify(o.primary, lineSame).state, 'SATISFIED');
});

test('classify/resolve: ordinal 2 walks the chain (previous === anchor, then previous === \'\'); the SECOND insert sits closer to the anchor (ordinal 1), the FIRST further (ordinal 2)', () => {
  // SETUP order: shape A inserted first, shape B second -- body ends up [anchor, B, A] (drawing-resolve.cjs module doc).
  const rowA = shapeRow('', { index: 0, cx: 10 * MM, cy: 10 * MM }); // A's own previous becomes '' once B lands between it and the anchor
  const rowB = shapeRow(ANCHOR, { index: 1, cx: 20 * MM, cy: 20 * MM });
  const o = obs([rowB, rowA]);
  const ord1 = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR, ordinal: 1 }, widthMm: 20, heightMm: 20 });
  assert.equal(se.classify(o.primary, ord1).state, 'SATISFIED', 'ordinal 1 is B (the second insert, closest to the anchor)');
  const ord2 = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR, ordinal: 2 }, widthMm: 10, heightMm: 10 });
  assert.equal(se.classify(o.primary, ord2).state, 'SATISFIED', 'ordinal 2 is A (the first insert)');
  const ord3 = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR, ordinal: 3 }, widthMm: 1, heightMm: 1 });
  assert.equal(se.classify(o.primary, ord3).state, 'FAIL_CLOSED', 'the chain has only two links');
  assert.equal(se.classify(o.primary, ord3).evidence.reason, 'shape-edit-drawing-chain-broken');
});

test('classify: FAIL_CLOSED on an unreadable anchor, an unreadable shape list, a target not found, and an ambiguous chain link -- never guessed', () => {
  const noAnchor = obs([shapeRow(ANCHOR)], [], '<p>not the anchor</p>');
  const r1 = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 1, heightMm: 1 });
  assert.equal(se.classify(noAnchor.primary, r1).state, 'FAIL_CLOSED');
  const noList = { primary: normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: 'UNOBSERVABLE:unread' } }) };
  assert.equal(se.classify(noList.primary, r1).evidence.reason, 'shape-edit-shapes-unreadable');
  const notFound = obs([]);
  assert.equal(se.classify(notFound.primary, r1).evidence.reason, 'shape-edit-drawing-chain-broken');
  // two DIFFERENT drawings both landing right after the same anchor is a contradiction (only one body
  // element can be there) -- the ambiguity refusal, never resolved by picking either.
  const ambiguous = obs([shapeRow(ANCHOR, { index: 0 }), shapeRow(ANCHOR, { index: 1 })]);
  assert.equal(se.classify(ambiguous.primary, r1).evidence.reason, 'shape-edit-drawing-chain-ambiguous');
});

test('classify/resolve: chart-edit resolves the SAME way, independently of the shapes list', () => {
  const o = obs([shapeRow(ANCHOR)], [chartRow(ANCHOR)]);
  const resize = sPlan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 90, heightMm: 60 }, ce);
  assert.equal(ce.classify(o.primary, resize).state, 'SATISFIED');
  const t = ce.resolve(o.primary, resize.selector, { operation: resize });
  assert.deepEqual(t.target, { kind: 'chart_edit', anchorText: ANCHOR, ordinal: 1 });
  // a shape at the anchor does not satisfy a CHART selector -- same-kind-only chain walk (drawing-resolve.cjs)
  const onlyShape = obs([shapeRow(ANCHOR)], []);
  const r = sPlan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 10, heightMm: 10 }, ce);
  assert.equal(ce.classify(onlyShape.primary, r).state, 'FAIL_CLOSED');
});

// ---- the callCommand body (scripted ApiDocument, no editor) ----------------------------------------

const run = (body, Api) => new Function('Api', body)(Api);
const para = (text, drawings = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => drawings });

function shapeObj(calls, over = {}) {
  return { GetClassType: () => 'shape', SetSize: (w, h) => { calls.push(`SetSize(${w},${h})`); return true; }, SetFill: f => { calls.push(`SetFill(${JSON.stringify(f)})`); return true; }, SetLine: s => { calls.push(`SetLine(${JSON.stringify(s)})`); return true; }, Delete: () => { calls.push('Delete'); return true; }, ...over };
}
function chartObj(calls, over = {}) {
  return { GetClassType: () => 'chart', SetSize: (w, h) => { calls.push(`SetSize(${w},${h})`); return true; }, Delete: () => { calls.push('Delete'); return true; }, ...over };
}

function scriptedApi(elements, { createRGB } = {}) {
  const doc = { GetElementsCount: () => elements.length, GetElement: i => elements[i] };
  const Api = {
    GetDocument: () => doc,
    CreateRGBColor: (r, g, b) => (createRGB ? createRGB(r, g, b) : { r, g, b }),
    CreateSolidFill: c => ({ solid: c }),
    CreateStroke: (w, f) => ({ w, f }),
  };
  return { Api, doc };
}

function lowered(lib, op, target) { return lib.lower(op, target); }

test('body: resize_shape SetSize on the ordinal-1 target; a drifted selector (wrong ordinal) is not touched', () => {
  const calls = [];
  const shape = shapeObj(calls);
  const elements = [para(ANCHOR), para('', [shape])];
  const { Api } = scriptedApi(elements);
  const op = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 50, heightMm: 30 });
  const l = lowered(se, op, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
  const ret = run(l.body, Api);
  assert.deepEqual(ret, { ok: true });
  assert.deepEqual(calls, [`SetSize(${50 * MM},${30 * MM})`]);

  const miss = lowered(se, sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR, ordinal: 2 }, widthMm: 1, heightMm: 1 }), { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 2 });
  const calls2 = [];
  const { Api: Api2 } = scriptedApi([para(ANCHOR), para('', [shapeObj(calls2)])]);
  const ret2 = run(miss.body, Api2);
  assert.equal(ret2.ok, false);
  assert.deepEqual(calls2, [], 'ordinal 2 does not exist -- nothing touched');
});

test('body: set_shape_fill / set_shape_line build the solid fill/stroke from the hex colour and call SetFill/SetLine', () => {
  const calls = [];
  const shape = shapeObj(calls);
  const { Api } = scriptedApi([para(ANCHOR), para('', [shape])]);
  const fillOp = sPlan({ intent: 'set_shape_fill', selector: { afterParagraph: ANCHOR }, fill: 'FF8800' });
  const fillLowered = lowered(se, fillOp, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
  assert.deepEqual(run(fillLowered.body, Api), { ok: true });
  assert.deepEqual(calls, ['SetFill({"solid":{"r":255,"g":136,"b":0}})']);

  const calls2 = [];
  // GH #443 U2 round 2 (owner decision): an omitted width / dash is PRESERVED from the EXISTING stroke (here: 19050, solid), no longer reset to a default
  const { Api: Api2 } = scriptedApi([para(ANCHOR), para('', [shapeObj(calls2, { GetLine: () => ({ ToJSON: () => JSON.stringify({ w: 19050, prstDash: 'solid' }) }) })])]);
  const lineOp = sPlan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: '000000' });
  const lineLowered = lowered(se, lineOp, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
  assert.deepEqual(run(lineLowered.body, Api2), { ok: true });
  assert.deepEqual(calls2, ['SetLine({"w":19050,"f":{"solid":{"r":0,"g":0,"b":0}}})'], 'the EXISTING stroke width is kept (this file\'s CreateStroke stand-in ignores the 3rd, dash argument; the dash is covered in gh443-docx-line-connector.test.cjs)');
});

/** A host paragraph whose own GetAllDrawingObjects() reflects whatever is currently in `current`
 * (mutated by the shape's own Delete()) -- the SAME object identity the commandBody re-reads twice
 * (once to find the shape, once after Delete() to decide the host-removal condition). */
function hostWith(calls, { leftover = [] } = {}) {
  const current = { drawings: null };
  const shape = shapeObj(calls, { Delete: () => { calls.push('Delete'); current.drawings = leftover; return true; } });
  current.drawings = [shape];
  const host = { GetClassType: () => 'paragraph', GetText: () => '', GetAllDrawingObjects: () => current.drawings, Delete: () => { calls.push('hostDelete'); return true; } };
  return host;
}

test('body: delete_shape deletes, then removes the host paragraph ONLY when it reads back empty with no other drawing -- the LIVE-corrected condition, never GetElementsCount() === 0', () => {
  const calls = [];
  const host = hostWith(calls);
  const elements = [para(ANCHOR), host];
  const Api = { GetDocument: () => ({ GetElementsCount: () => elements.length, GetElement: i => elements[i] }) };
  const op = sPlan({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR } });
  const l = lowered(se, op, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
  const ret = run(l.body, Api);
  assert.deepEqual(ret, { ok: true, hostRemoved: true });
  assert.deepEqual(calls, ['Delete', 'hostDelete']);
});

test('body: delete_shape leaves the host paragraph ALONE when, after Delete(), it still carries another drawing (the LIVE-measured one-element-remains case)', () => {
  const calls = [];
  const otherShape = { GetClassType: () => 'shape' };
  const host = hostWith(calls, { leftover: [otherShape] });
  const elements = [para(ANCHOR), host];
  const op = sPlan({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR } });
  const l = lowered(se, op, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
  const ret = run(l.body, { GetDocument: () => ({ GetElementsCount: () => elements.length, GetElement: i => elements[i] }) });
  assert.deepEqual(ret, { ok: true, hostRemoved: false });
  assert.ok(!calls.includes('hostDelete'));
});

test('body: a failed Delete() (returns false) is a refused receipt, host paragraph never touched', () => {
  const calls = [];
  const shape = shapeObj(calls, { Delete: () => { calls.push('Delete'); return false; } });
  const host = { GetClassType: () => 'paragraph', GetText: () => '', GetAllDrawingObjects: () => [shape], Delete: () => { calls.push('hostDelete'); return true; } };
  const elements = [para(ANCHOR), host];
  const op = sPlan({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR } });
  const l = lowered(se, op, { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 });
  const ret = run(l.body, { GetDocument: () => ({ GetElementsCount: () => elements.length, GetElement: i => elements[i] }) });
  assert.deepEqual(ret, { ok: false, reason: 'delete-returned-false' });
  assert.ok(!calls.includes('hostDelete'));
});

test('body: chart-edit resize_chart / delete_chart mirror the shape ones (ApiDrawing is shared)', () => {
  const calls = [];
  const chart = chartObj(calls);
  const { Api } = scriptedApi([para(ANCHOR), para('', [chart])]);
  const op = sPlan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 95, heightMm: 65 }, ce);
  const l = lowered(ce, op, { kind: 'chart_edit', anchorText: ANCHOR, ordinal: 1 });
  assert.deepEqual(run(l.body, Api), { ok: true });
  assert.deepEqual(calls, [`SetSize(${95 * MM},${65 * MM})`]);

  const delCalls = [];
  const current = { drawings: null };
  const deletableChart = { GetClassType: () => 'chart', Delete: () => { delCalls.push('Delete'); current.drawings = []; return true; } };
  current.drawings = [deletableChart];
  const host = { GetClassType: () => 'paragraph', GetText: () => '', GetAllDrawingObjects: () => current.drawings, Delete: () => { delCalls.push('hostDelete'); return true; } };
  const elements = [para(ANCHOR), host];
  const doc = { GetElementsCount: () => elements.length, GetElement: i => elements[i] };
  const delOp = sPlan({ intent: 'delete_chart', selector: { afterParagraph: ANCHOR } }, ce);
  const delLowered = lowered(ce, delOp, { kind: 'chart_edit', anchorText: ANCHOR, ordinal: 1 });
  assert.deepEqual(run(delLowered.body, { GetDocument: () => doc }), { ok: true, hostRemoved: true });
  assert.deepEqual(delCalls, ['Delete', 'hostDelete']);
});

test('body: the callCommand bodies are valid JavaScript and hold the ONE measured stroke width', () => {
  const resizeBody = se.lower(sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 1, heightMm: 1 }), { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 }).body;
  assert.doesNotThrow(() => new Function('Api', resizeBody));
  const lineBody = se.lower(sPlan({ intent: 'set_shape_line', selector: { afterParagraph: ANCHOR }, stroke: '000000' }), { kind: 'shape_edit', anchorText: ANCHOR, ordinal: 1 }).body;
  assert.doesNotThrow(() => new Function('Api', lineBody));
  assert.ok(!lineBody.includes('19050'), 'GH #443 U2 round 2: no baked-in default width any more -- the existing stroke width is preserved');
  const chartBody = ce.lower(sPlan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 10, heightMm: 10 }, ce), { kind: 'chart_edit', anchorText: ANCHOR, ordinal: 1 }).body;
  assert.doesNotThrow(() => new Function('Api', chartBody));
});

// ---- verify ---------------------------------------------------------------------------------------

test('verify resize/fill/line: L1 compares the after-state to the requested value; L3 preserves every other shape/chart/image and the body', () => {
  const before = obs([shapeRow(ANCHOR)]);
  const op = sPlan({ intent: 'resize_shape', selector: { afterParagraph: ANCHOR }, widthMm: 50, heightMm: 30 });
  const after = obs([shapeRow(ANCHOR, { cx: 50 * MM, cy: 30 * MM })]);
  assert.equal(se.verifyPrimitive(op, before, after).ok, true);
  assert.equal(se.verifyPreservation(op, before, after).ok, true);
  assert.equal(se.verifyPrimitive(op, before, obs([shapeRow(ANCHOR)])).ok, false, 'not resized = not what was asked');
});

test('verify delete: L1 proves the deleted shape\'s own content fingerprint is gone (NOT that the ordinal selector no longer resolves -- a surviving neighbour can shift into that slot); L3 accepts EITHER host-paragraph outcome (present-empty or removed), and every other shape/chart/image preserved', () => {
  const rowA = shapeRow('', { index: 0, cx: 10 * MM, cy: 10 * MM });
  const rowB = shapeRow(ANCHOR, { index: 1, cx: 20 * MM, cy: 20 * MM });
  const before = obs([rowB, rowA], [], `<p>${ANCHOR}</p><p></p><p></p>`);
  const op = sPlan({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR, ordinal: 1 } }); // deletes B, the ordinal-1 target

  // outcome (A): host paragraph present, empty -- A's chain unaffected (still previous === '')
  const afterPresent = obs([rowA], [], `<p>${ANCHOR}</p><p></p><p></p>`);
  assert.equal(se.verifyPrimitive(op, before, afterPresent).ok, true);
  const pPresent = se.verifyPreservation(op, before, afterPresent);
  assert.equal(pPresent.ok, true, JSON.stringify(pPresent.evidence));
  assert.equal(pPresent.evidence.hostParagraphOutcome, 'present');

  // outcome (B): host paragraph removed -- one block fewer, A's own previous now reads the anchor directly
  const afterRemoved = obs([shapeRow(ANCHOR, { index: 0, cx: 10 * MM, cy: 10 * MM })], [], `<p>${ANCHOR}</p><p></p>`);
  assert.equal(se.verifyPrimitive(op, before, afterRemoved).ok, true);
  const pRemoved = se.verifyPreservation(op, before, afterRemoved);
  assert.equal(pRemoved.ok, true, JSON.stringify(pRemoved.evidence));
  assert.equal(pRemoved.evidence.hostParagraphOutcome, 'removed');

  // NEG: still resolvable (nothing deleted) -> L1 fails
  assert.equal(se.verifyPrimitive(op, before, before).ok, false);
  // NEG: another shape (A) also vanished -> L3 fails (only the target may be gone)
  const tooMany = obs([], [], `<p>${ANCHOR}</p>`);
  assert.equal(se.verifyPreservation(op, before, tooMany).ok, false);
});

test('verify: chart-edit resize/delete use the SAME two layers, independent of the shapes list', () => {
  const before = obs([], [chartRow(ANCHOR)]);
  const op = sPlan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR }, widthMm: 95, heightMm: 65 }, ce);
  const after = obs([], [chartRow(ANCHOR, { cx: 95 * MM, cy: 65 * MM })]);
  assert.equal(ce.verifyPrimitive(op, before, after).ok, true);
  assert.equal(ce.verifyPreservation(op, before, after).ok, true);

  const delOp = sPlan({ intent: 'delete_chart', selector: { afterParagraph: ANCHOR } }, ce);
  const afterDel = obs([], [], `<p>${ANCHOR}</p><p></p>`);
  assert.equal(ce.verifyPrimitive(delOp, obs([], [chartRow(ANCHOR)], `<p>${ANCHOR}</p><p></p>`), afterDel).ok, true);
});

test('wholeTaskChecks: delete_shape/delete_chart defer to L1 (readability only) -- NOT a re-resolve, since a surviving neighbour can validly occupy the same ordinal slot', () => {
  const delShape = sPlan({ intent: 'delete_shape', selector: { afterParagraph: ANCHOR } });
  // a shape STILL resolves at this exact selector (a neighbour shifted in after removal) -- the
  // old, re-resolve-based check would have called this "not gone"; readability is all this layer claims.
  const stillResolvable = obs([shapeRow(ANCHOR)]);
  assert.deepEqual(se.wholeTaskChecks(delShape, stillResolvable), [{ name: `${delShape.id}: delete_shape -- shapes readable after the task`, ok: true }]);
  const unreadable = { primary: normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: 'UNOBSERVABLE:unread' } }) };
  assert.equal(se.wholeTaskChecks(delShape, unreadable)[0].ok, false);

  const delChart = sPlan({ intent: 'delete_chart', selector: { afterParagraph: ANCHOR } }, ce);
  assert.deepEqual(ce.wholeTaskChecks(delChart, obs([], [chartRow(ANCHOR)])), [{ name: `${delChart.id}: delete_chart -- charts readable after the task`, ok: true }]);
});
