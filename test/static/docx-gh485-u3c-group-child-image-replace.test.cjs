'use strict';

/**
 * GH #485 U3 Unit C follow-up: a group-shape child image's own MEDIA, resolved by
 * `selector.groupChildIndex` (always with `selector.paragraph`, never `index`/`ordinal`, the SAME
 * addressing docx-gh485-u3c-group-child-image-resize.test.cjs already covers for resize).
 * Dispatches through the word /10 Bridge WRITE (docx.groupChild.image.replace.write/v1) -- there
 * is no public Builder path on a group's children at all, and the existing non-group
 * `replace_image` path (Api.CreateImage + doc.ReplaceDrawing) is structurally inapplicable to a
 * group child (no public top-level drawing to pass as `old`).
 *
 * This capability was decided on a measured follow-up (a raw raster-id-production probe reusing
 * the U1 group fixture, LIVE on prod DS /7): of three named candidates, Api.CreateImage is the
 * one that exists on this engine, and its returned object's own raw impl carries the SOURCE
 * STRING ITSELF (unchanged) as blipFill.RasterImageId -- a usable setRasterImageId value,
 * confirmed by a forceSave + fresh reopen (the stored child's own media resolved to the new
 * image's own bytes, sibling untouched).
 *
 * Offline gate: plan() accepts replace_image + groupChildIndex, refuses NAMED if widthEmu/
 * heightEmu are also named (a group-child replace never resizes); classify/resolve/lower shapes;
 * the FULL prelude+body combination (docx-driver.cjs's own gh485U3ReplaceBridgeWritePrelude +
 * image.cjs's own groupChildReplaceCommandBody) run against the REAL built bridge-block.js
 * (documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js) in
 * a fake-engine vm -- not a re-description of it, the actual generated capability; verify shapes
 * (GREEN + sibling-unchanged NEG + out-of-range NEG + non-image-source NEG). The LIVE decision
 * (does the real DS engine behave the way the follow-up probe measured, reached THIS way) is the
 * design doc's own G0-G2 gate -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');

const img = require('../../src/adapters/docx/families/image.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');

const ANCHOR = 'GH485U3C replace anchor';
const OTHER_PARA = 'GH485U3C replace other paragraph';
const NEW_SOURCE = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const STEP = { intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, source: NEW_SOURCE };

// GH #485 G1 (confirmed root cause, same fix as the resize test file's own groupRow): the
// NORMALIZED field names (alt/widthEmu/heightEmu/placement/wrap), not the driver's raw shape.
const groupRow = (i, widthEmu, heightEmu, over = {}) => ({ part: 'body', paragraphIndex: 1, paragraph: ANCHOR, groupChildIndex: i, alt: null, title: null, widthEmu, heightEmu, placement: 'UNOBSERVABLE:drawing-type-absent', wrap: null, ...over });
// GH #485 G0 (review finding): classifyGroupChild now gates on
// primary.internalGate.groupChildImageReplaceBridge FIRST (added alongside the fix) -- every
// fixture below is testing classify/resolve/lower SHAPE, on an already-proven runtime, so the
// gate is set true here; the gate's own refusal is covered separately
// (test/acceptance/docx-gh485-g0-group-child-runtime-gate.test.cjs).
const primaryOf = (groupShapeImages, images = []) => ({ internalGate: { groupChildImageReplaceBridge: true }, blocks: [{ kind: 'paragraph', text: OTHER_PARA }, { kind: 'paragraph', text: ANCHOR }], document: { images, groupShapeImages, sections: [{ header: {}, footer: {} }] } });

// ---- plan ---------------------------------------------------------------------------------------

test('plan: replace_image + groupChildIndex is accepted; index/ordinal/part are each refused, and cannot combine with groupChildIndex', () => {
  const ok = img.plan(STEP, 0);
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.deepEqual(ok.operation.selector, Object.freeze({ paragraph: ANCHOR, groupChildIndex: 0 }));
  assert.equal(ok.operation.source, NEW_SOURCE);
  assert.equal(img.plan({ intent: 'replace_image', selector: { index: 0, groupChildIndex: 0 }, source: NEW_SOURCE }, 0).ok, false);
  assert.equal(img.plan({ intent: 'replace_image', selector: { paragraph: ANCHOR, ordinal: 1, groupChildIndex: 0 }, source: NEW_SOURCE }, 0).ok, false);
  assert.equal(img.plan({ intent: 'replace_image', selector: { paragraph: ANCHOR, part: 'body', groupChildIndex: 0 }, source: NEW_SOURCE }, 0).ok, false);
  for (const bad of [-1, 1.5, 'x']) assert.equal(img.plan({ intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: bad }, source: NEW_SOURCE }, 0).ok, false, `groupChildIndex=${bad}`);
});
test('plan NEG: a group-child replace naming widthEmu/heightEmu together refuses NAMED -- a group-child replace never resizes', () => {
  const r = img.plan({ intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, source: NEW_SOURCE, widthEmu: 914400, heightEmu: 914400 }, 0);
  assert.equal(r.ok, false);
  assert.ok(r.detail.includes('does not support widthEmu/heightEmu'), r.detail);
  // the SAME request WITHOUT a groupChildIndex (a normal, non-group replace) is unaffected
  const nonGroup = img.plan({ intent: 'replace_image', selector: { index: 0 }, source: NEW_SOURCE, widthEmu: 914400, heightEmu: 914400 }, 0);
  assert.equal(nonGroup.ok, true, JSON.stringify(nonGroup));
});
test('plan NEG: a malformed source (not a data:image/png|jpeg;base64 URI) refuses NAMED, the SAME SOURCE_RE every replace_image already uses', () => {
  const r = img.plan({ intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, source: 'https://example.invalid/x.png' }, 0);
  assert.equal(r.ok, false);
  assert.ok(r.detail.includes('data:image'), r.detail);
});

// ---- classify / resolve / lower ------------------------------------------------------------------

test('classify: APPLY on a readable child, ALWAYS (never SATISFIED -- no byte-content field on this row, the SAME limitation the non-group replace_image already has); FAIL_CLOSED named otherwise', () => {
  const op = opOf(STEP);
  assert.equal(docxAdapter.classifyOperation(primaryOf([groupRow(0, 914400, 914400), groupRow(1, 914400, 914400)]), op).state, 'APPLY');
  // even a child ALREADY at some size is still APPLY for a replace -- there is nothing to compare against size
  assert.equal(docxAdapter.classifyOperation(primaryOf([groupRow(0, 1, 1)]), op).state, 'APPLY');
  const notFound = docxAdapter.classifyOperation(primaryOf([]), op);
  assert.equal(notFound.state, 'FAIL_CLOSED'); assert.equal(notFound.evidence.reason, 'group-child-target-not-found');
  const ambiguous = docxAdapter.classifyOperation(primaryOf([groupRow(0, 1, 1), groupRow(0, 2, 2)]), op);
  assert.equal(ambiguous.state, 'FAIL_CLOSED'); assert.equal(ambiguous.evidence.reason, 'group-child-target-ambiguous'); assert.equal(ambiguous.evidence.matchCount, 2);
  const unreadable = docxAdapter.classifyOperation(primaryOf([groupRow(0, 'UNOBSERVABLE:x', 1)]), op);
  assert.equal(unreadable.state, 'FAIL_CLOSED'); assert.equal(unreadable.evidence.reason, 'group-child-image-size-unreadable');
});
test('resolve + preDispatchCheck: the target names the paragraph + groupChildIndex, never an imageIndex', () => {
  const op = opOf(STEP);
  const primary = primaryOf([groupRow(0, 1, 1)]);
  const r = img.resolve(primary, STEP.selector, { operation: op });
  assert.equal(r.ok, true);
  assert.deepEqual(r.target, { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 });
  assert.equal(img.preDispatchCheck(op, r.target).ok, true);
});
test('lower: meta carries the REPLACE Bridge routing flag + the three Bridge args (never widthEmu/heightEmu, never imageIndex); the body is a thin call into the prelude\'s own client function', () => {
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const l = img.lower(op, target);
  assert.deepEqual(l.meta, Object.freeze({ family: 'image', action: 'imageReplaceGroupChild', bridgeGroupChildImageReplace: true, text: ANCHOR, groupChildIndex: 0, source: NEW_SOURCE }));
  assert.ok(l.body.includes('__eoGh485U3ReplaceWrite'));
  assert.equal(l.body.includes('"imageIndex"'), false);
  assert.equal(l.body.includes('widthEmu'), false);
  new vm.Script(`(function(){${l.body}})`);
});
test('lower: resize (set_image_size) on the SAME group child still routes to the RESIZE flag, never the replace one -- the two capabilities stay independently addressable', () => {
  const resizeOp = opOf({ intent: 'set_image_size', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, widthEmu: 914400, heightEmu: 914400 });
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const l = img.lower(resizeOp, target);
  assert.equal(l.meta.bridgeGroupChildImageResize, true);
  assert.equal('bridgeGroupChildImageReplace' in l.meta, false);
});

// ---- the FULL prelude+body, against the REAL built bridge-block.js, fake engine ------------------

function fakeEngine() {
  const makeBlip = rasterId => ({ RasterImageId: rasterId, setRasterImageId(v) { this.RasterImageId = v; } });
  const child0 = { blipFill: makeBlip('image2.png') };
  const child1 = { blipFill: makeBlip('image3.png') };
  const groupRaw = { spTree: [child0, child1] };
  const groupDrawing = { GetClassType: () => 'group', private_GetImpl: () => groupRaw };
  const para = { GetClassType: () => 'paragraph', GetText: () => ANCHOR + '\r\n', GetAllDrawingObjects: () => [groupDrawing] };
  const other = { GetClassType: () => 'paragraph', GetText: () => OTHER_PARA + '\r\n', GetAllDrawingObjects: () => [] };
  const els = [other, para];
  // Api.CreateImage(source, w, h): MEASURED (this unit's own follow-up probe) to return an object
  // whose raw impl's blipFill.RasterImageId is the source string itself, unchanged -- modelled
  // here the SAME way, via a throwaway object never inserted into `els`.
  const CreateImage = (source /* , w, h -- irrelevant to the id this fake returns, the SAME as measured */) => ({
    private_GetImpl: () => ({ blipFill: { RasterImageId: source } }),
  });
  return { doc: { GetElementsCount: () => els.length, GetElement: i => els[i] }, child0, child1, CreateImage };
}

function runFull(block, prelude, body, Api) {
  const runner = new vm.Script('(function(Api, window){' + block + '\n' + prelude + body + '})');
  return runner.runInNewContext({})(Api, {});
}

test('the REAL built /10 bridge-block.js, through docx-driver.cjs\'s own prelude + image.cjs\'s own command body: replaces exactly the targeted child\'s media, sibling untouched', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ReplaceBridgeWritePrelude();
  const eng = fakeEngine();
  const Api = { GetDocument: () => eng.doc, CreateImage: eng.CreateImage };
  const out = runFull(block, prelude, body, Api);
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.deepEqual(Object.keys(out), ['ok']);
  assert.equal(eng.child0.blipFill.RasterImageId, NEW_SOURCE);
  assert.equal(eng.child1.blipFill.RasterImageId, 'image3.png', 'the sibling is untouched');
});
test('the REAL built /10 bridge-block.js NEG: an out-of-range groupChildIndex refuses named, no write attempted', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf({ intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: 9 }, source: NEW_SOURCE });
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 9 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ReplaceBridgeWritePrelude();
  const eng = fakeEngine();
  const Api = { GetDocument: () => eng.doc, CreateImage: eng.CreateImage };
  const out = runFull(block, prelude, body, Api);
  assert.equal(out.ok, false);
  assert.ok(String(out.reason).includes('group-child-index-out-of-range'), JSON.stringify(out));
  assert.equal(eng.child0.blipFill.RasterImageId, 'image2.png');
  assert.equal(eng.child1.blipFill.RasterImageId, 'image3.png');
});
test('the REAL built /10 bridge-block.js NEG: a non-image source (Api.CreateImage cannot resolve it -- throws) refuses named source-unresolvable, no write attempted', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ReplaceBridgeWritePrelude();
  const eng = fakeEngine();
  // simulates a corrupted/undecodable image: the engine's own Api.CreateImage throws, exactly the
  // defensive path the Bridge handler's own "source-unresolvable" reason exists for.
  const Api = { GetDocument: () => eng.doc, CreateImage: () => { throw new Error('bad image data'); } };
  const out = runFull(block, prelude, body, Api);
  assert.equal(out.ok, false);
  assert.ok(String(out.reason).includes('source-unresolvable'), JSON.stringify(out));
  assert.equal(eng.child0.blipFill.RasterImageId, 'image2.png', 'no write attempted');
  assert.equal(eng.child1.blipFill.RasterImageId, 'image3.png');
});
test('the REAL built /10 bridge-block.js NEG: Api.CreateImage resolves to an object with no usable blipFill.RasterImageId -- refuses named source-unresolvable, no write attempted', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ReplaceBridgeWritePrelude();
  const eng = fakeEngine();
  const Api = { GetDocument: () => eng.doc, CreateImage: () => ({ private_GetImpl: () => ({ blipFill: null }) }) };
  const out = runFull(block, prelude, body, Api);
  assert.equal(out.ok, false);
  assert.ok(String(out.reason).includes('source-unresolvable'), JSON.stringify(out));
  assert.equal(eng.child0.blipFill.RasterImageId, 'image2.png', 'no write attempted');
});
test('the REAL built /10 bridge-block.js: Api.CreateImage with no private_GetImpl falls back to the raw .Drawing property, the SAME U1c fallback the resize capability already documents', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ReplaceBridgeWritePrelude();
  const eng = fakeEngine();
  const Api = { GetDocument: () => eng.doc, CreateImage: source => ({ Drawing: { blipFill: { RasterImageId: source } } }) };
  const out = runFull(block, prelude, body, Api);
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.equal(eng.child0.blipFill.RasterImageId, NEW_SOURCE);
});

// ---- verify ----

test('verify (GREEN): the targeted child is still found at its OWN pristine size, every sibling unchanged at L3', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 914400, 914400), groupRow(1, 914400, 914400)]) };
  const after = { primary: primaryOf([groupRow(0, 914400, 914400), groupRow(1, 914400, 914400)]) };
  const l1 = img.verifyPrimitive(op, before, after);
  assert.equal(l1.ok, true, JSON.stringify(l1));
  const l3 = img.verifyPreservation(op, before, after);
  assert.equal(l3.ok, true, JSON.stringify(l3));
});
test('verify NEG: the targeted child itself vanished after the task fails L1; a sibling that changed fails L3 named; a count change fails L3', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 914400, 914400), groupRow(1, 914400, 914400)]) };
  const targetGone = { primary: primaryOf([groupRow(1, 914400, 914400)]) };
  assert.equal(img.verifyPrimitive(op, before, targetGone).ok, false);
  const resizedByMistake = { primary: primaryOf([groupRow(0, 1, 1), groupRow(1, 914400, 914400)]) };
  assert.equal(img.verifyPrimitive(op, before, resizedByMistake).ok, false, 'a replace must never ALSO resize the target');
  const siblingChanged = { primary: primaryOf([groupRow(0, 914400, 914400), groupRow(1, 999999, 999999)]) };
  const l3 = img.verifyPreservation(op, before, siblingChanged);
  assert.equal(l3.ok, false); assert.ok(l3.evidence.changedChildren.length >= 1);
  const countChanged = { primary: primaryOf([groupRow(0, 914400, 914400)]) };
  assert.equal(img.verifyPreservation(op, before, countChanged).ok, false);
});

// GH #485 G1 (same LIVE finding as the resize sibling test, image.cjs's shared verifyPrimitiveGroupChild):
// a replace that ALSO resized the target now names its own reason + detail.
test('RED/GREEN: verifyPrimitive names group-child-image-replace-size-changed when a replace also resized the target, with a detail carrying before/after cx/cy and the row id', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 914400, 914400)]) };
  const r = img.verifyPrimitive(op, before, { primary: primaryOf([groupRow(0, 1, 1)]) });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'group-child-image-replace-size-changed');
  assert.match(r.evidence.detail, /expectedUnchangedWidthEmu=914400;expectedUnchangedHeightEmu=914400;observedWidthEmu=1;observedHeightEmu=1;groupChildIndex=0;rowId=/);
});

// ---- wholeTaskChecks ----

test('wholeTaskChecks: names the group child + "replaced", true when the targeted row is still found after the task, false when it is not', () => {
  const op = opOf(STEP);
  const found = { primary: primaryOf([groupRow(0, 914400, 914400)]) };
  const checksFound = img.wholeTaskChecks(op, found);
  assert.equal(checksFound.length, 1);
  assert.equal(checksFound[0].ok, true);
  assert.ok(checksFound[0].name.includes('replaced'));
  const gone = { primary: primaryOf([]) };
  const checksGone = img.wholeTaskChecks(op, gone);
  assert.equal(checksGone[0].ok, false);
});
