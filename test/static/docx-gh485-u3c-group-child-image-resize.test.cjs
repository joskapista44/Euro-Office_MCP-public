'use strict';

/**
 * GH #485 U3 Unit C (parent #467/#485, owner GO for development): a group-shape child image's size, resolved by `selector.groupChildIndex`
 * (always with `selector.paragraph`, never `index`/`ordinal` -- groupShapeImages carries no
 * per-group identity to verify an ordinal against, header comment in image.cjs). Dispatches
 * through the word /10 Bridge WRITE (docx.groupChild.image.resize.write/v1) -- there is no public
 * Builder path on a group's children at all.
 *
 * Offline gate: plan() refuses NAMED for every other intent + bad fields; classify/resolve/lower
 * shapes; the FULL prelude+body combination (docx-driver.cjs's own gh485U3ResizeBridgeWritePrelude
 * + image.cjs's own groupChildResizeCommandBody) run against the REAL built bridge-block.js
 * (documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js) in a
 * fake-engine vm -- not a re-description of it, the actual generated capability; verify shapes
 * (GREEN + sibling-unchanged NEG + ambiguous-target NEG). The LIVE decision (does the real DS
 * engine behave the way U1's raw probe measured, reached THIS way) is the design doc's own G0-G2
 * gate -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');

const img = require('../../src/adapters/docx/families/image.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');

const ANCHOR = 'GH485U3C group anchor';
const OTHER_PARA = 'GH485U3C other paragraph';
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const STEP = { intent: 'set_image_size', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, widthEmu: 1828800, heightEmu: 914400 };

// GH #485 G1 (confirmed root cause): the NORMALIZED field names inventory.cjs's own
// groupShapeImageRowOf() produces (alt/widthEmu/heightEmu/placement/wrap), not the driver's raw
// shape (descr/cx/cy/drawingType/wrapType) -- the fake-engine tests below stayed green against
// the bug precisely because they used to hand-build the raw shape directly, bypassing
// inventory.cjs's real normalization the way every real task observation goes through it.
const groupRow = (i, widthEmu, heightEmu, over = {}) => ({ part: 'body', paragraphIndex: 1, paragraph: ANCHOR, groupChildIndex: i, alt: null, title: null, widthEmu, heightEmu, placement: 'UNOBSERVABLE:drawing-type-absent', wrap: null, ...over });
// GH #485 G0 (review finding): classifyGroupChild now gates on
// primary.internalGate.groupChildImageResizeBridge FIRST (added alongside the fix) -- every
// fixture below is testing classify/resolve/lower SHAPE, on an already-proven runtime, so the
// gate is set true here; the gate's own refusal is covered separately
// (test/acceptance/docx-gh485-g0-group-child-runtime-gate.test.cjs).
const primaryOf = (groupShapeImages, images = []) => ({ internalGate: { groupChildImageResizeBridge: true }, blocks: [{ kind: 'paragraph', text: OTHER_PARA }, { kind: 'paragraph', text: ANCHOR }], document: { images, groupShapeImages, sections: [{ header: {}, footer: {} }] } });

// ---- plan ---------------------------------------------------------------------------------------

test('plan: set_image_size + groupChildIndex is accepted; index/ordinal/part are each refused, and cannot combine with groupChildIndex', () => {
  const ok = img.plan(STEP, 0);
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.deepEqual(ok.operation.selector, Object.freeze({ paragraph: ANCHOR, groupChildIndex: 0 }));
  assert.equal(img.plan({ intent: 'set_image_size', selector: { index: 0, groupChildIndex: 0 }, widthEmu: 1, heightEmu: 1 }, 0).ok, false);
  assert.equal(img.plan({ intent: 'set_image_size', selector: { paragraph: ANCHOR, ordinal: 1, groupChildIndex: 0 }, widthEmu: 1, heightEmu: 1 }, 0).ok, false);
  assert.equal(img.plan({ intent: 'set_image_size', selector: { paragraph: ANCHOR, part: 'body', groupChildIndex: 0 }, widthEmu: 1, heightEmu: 1 }, 0).ok, false);
  for (const bad of [-1, 1.5, 'x']) assert.equal(img.plan({ intent: 'set_image_size', selector: { paragraph: ANCHOR, groupChildIndex: bad }, widthEmu: 1, heightEmu: 1 }, 0).ok, false, `groupChildIndex=${bad}`);
});
test('plan NEG: every still-unsupported intent refuses groupChildIndex with its OWN named reason, never one generic message -- replace_image is now SUPPORTED (this unit\'s own follow-up), its own plan coverage is docx-gh485-u3c-group-child-image-replace.test.cjs, not here', () => {
  const cases = [
    ['delete_image', 'group-child-delete-unsupported', {}],
    ['set_image_wrap', 'group-child-wrap-unsupported', { wrap: 'square' }],
  ];
  for (const [intent, reason, extra] of cases) {
    const r = img.plan({ intent, selector: { paragraph: ANCHOR, groupChildIndex: 0 }, ...extra }, 0);
    assert.equal(r.ok, false);
    assert.ok(r.detail.includes(reason), `${intent}: expected ${reason} in ${r.detail}`);
  }
  // distinct reasons, never the same string reused
  const reasons = cases.map(([intent, , extra]) => img.plan({ intent, selector: { paragraph: ANCHOR, groupChildIndex: 0 }, ...extra }, 0).detail);
  assert.equal(new Set(reasons).size, 2);
  // replace_image itself is now ACCEPTED at the selector stage (refused later only if it ALSO names widthEmu/heightEmu)
  const replaceOk = img.plan({ intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, source: 'data:image/png;base64,AA==' }, 0);
  assert.equal(replaceOk.ok, true, JSON.stringify(replaceOk));
});

// ---- classify / resolve / lower ------------------------------------------------------------------

test('classify: APPLY on a readable, differently-sized child; SATISFIED when already the requested size; FAIL_CLOSED named otherwise', () => {
  const op = opOf(STEP);
  assert.equal(docxAdapter.classifyOperation(primaryOf([groupRow(0, 457200, 457200), groupRow(1, 457200, 457200)]), op).state, 'APPLY');
  const sat = docxAdapter.classifyOperation(primaryOf([groupRow(0, 1828800, 914400)]), op);
  assert.equal(sat.state, 'SATISFIED', JSON.stringify(sat));
  const notFound = docxAdapter.classifyOperation(primaryOf([]), op);
  assert.equal(notFound.state, 'FAIL_CLOSED'); assert.equal(notFound.evidence.reason, 'group-child-target-not-found');
  const ambiguous = docxAdapter.classifyOperation(primaryOf([groupRow(0, 1, 1), groupRow(0, 2, 2)]), op);
  assert.equal(ambiguous.state, 'FAIL_CLOSED'); assert.equal(ambiguous.evidence.reason, 'group-child-target-ambiguous'); assert.equal(ambiguous.evidence.matchCount, 2);
  const unreadable = docxAdapter.classifyOperation(primaryOf([groupRow(0, 'UNOBSERVABLE:x', 1)]), op);
  assert.equal(unreadable.state, 'FAIL_CLOSED'); assert.equal(unreadable.evidence.reason, 'group-child-image-size-unreadable');
});
// GH #485 G1 round 4 (reviewer-named gap): the readability check above only caught the
// UNOBSERVABLE: string sentinel -- it treated null and undefined as readable, which let classify
// proceed to APPLY on a size it could not actually compare. The row shape inventory.cjs's own
// groupShapeImageRowOf() can produce on an unreadable read is null, not a string, so this was the
// real gap, not a theoretical one.
test('RED/GREEN: classify refuses FAIL_CLOSED when a group-child size reads null or undefined, not just the UNOBSERVABLE: string -- the pre-fix readability check let both through to APPLY', () => {
  const op = opOf(STEP);
  const fieldReadableOld = v => !(typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0);
  assert.equal(fieldReadableOld(null), true, 'the OLD (string-only) check treated null as readable');
  assert.equal(fieldReadableOld(undefined), true, 'the OLD check treated undefined as readable too');
  const nullCase = docxAdapter.classifyOperation(primaryOf([groupRow(0, null, 914400)]), op);
  assert.equal(nullCase.state, 'FAIL_CLOSED', JSON.stringify(nullCase));
  assert.equal(nullCase.evidence.reason, 'group-child-image-size-unreadable');
  const undefinedCase = docxAdapter.classifyOperation(primaryOf([groupRow(0, undefined, 914400)]), op);
  assert.equal(undefinedCase.state, 'FAIL_CLOSED', JSON.stringify(undefinedCase));
  assert.equal(undefinedCase.evidence.reason, 'group-child-image-size-unreadable');
});
test('resolve + preDispatchCheck: the target names the paragraph + groupChildIndex, never an imageIndex', () => {
  const op = opOf(STEP);
  const primary = primaryOf([groupRow(0, 1, 1)]);
  const r = img.resolve(primary, STEP.selector, { operation: op });
  assert.equal(r.ok, true);
  assert.deepEqual(r.target, { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 });
  assert.equal('imageIndex' in r.target, false);
  assert.deepEqual(img.preDispatchCheck(op, r.target), { ok: true });
  assert.equal(img.preDispatchCheck(op, { kind: 'group-child-image', paragraph: ANCHOR }).ok, false, 'a missing groupChildIndex refuses dispatch');
});
test('lower: meta carries the Bridge routing flag + the four Bridge args, never imageIndex; the body is a thin call into the prelude\'s own client function', () => {
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const l = img.lower(op, target);
  assert.deepEqual(l.meta, Object.freeze({ family: 'image', action: 'imageSetSizeGroupChild', bridgeGroupChildImageResize: true, text: ANCHOR, groupChildIndex: 0, widthEmu: 1828800, heightEmu: 914400 }));
  assert.ok(l.body.includes('__eoGh485U3ResizeWrite'));
  assert.equal(l.body.includes('"imageIndex"'), false);
  new vm.Script(`(function(){${l.body}})`);
});

// ---- the FULL prelude+body, against the REAL built bridge-block.js, fake engine ------------------

function fakeEngine() {
  const child0 = { spPr: { xfrm: { extX: 25.4, extY: 25.4, setExtX(v) { this.extX = v; }, setExtY(v) { this.extY = v; } } },
    getXfrmExtX() { return this.spPr.xfrm.extX; }, getXfrmExtY() { return this.spPr.xfrm.extY; }, blipFill: { RasterImageId: 'image2.png' } };
  const child1 = { spPr: { xfrm: { extX: 25.4, extY: 25.4, setExtX(v) { this.extX = v; }, setExtY(v) { this.extY = v; } } },
    getXfrmExtX() { return this.spPr.xfrm.extX; }, getXfrmExtY() { return this.spPr.xfrm.extY; }, blipFill: { RasterImageId: 'image3.png' } };
  const groupRaw = { spTree: [child0, child1] };
  const groupDrawing = { GetClassType: () => 'group', private_GetImpl: () => groupRaw };
  const para = { GetClassType: () => 'paragraph', GetText: () => ANCHOR + '\r\n', GetAllDrawingObjects: () => [groupDrawing] };
  const other = { GetClassType: () => 'paragraph', GetText: () => OTHER_PARA + '\r\n', GetAllDrawingObjects: () => [] };
  const els = [other, para];
  return { doc: { GetElementsCount: () => els.length, GetElement: i => els[i] }, child0, child1 };
}

// GH #485 G1 (LIVE finding #ref: a group-child resize verify read cx/cy back as `undefined`,
// not the EMU values the fixture carries) -- EMPIRICAL proof, not a re-description, that
// readImagesInto() itself (the REAL function docx-driver.cjs's propertyQuery unconditionally
// includes via IMAGES_READ_CALL) names the group-child row's size fields `cx`/`cy`, in EMU, for
// THIS exact fakeEngine() fixture shape (the same one the write-side VM test above already uses
// and trusts). Run directly (readImagesInto is a plain, requirable function, not a generated
// string -- no vm needed here), against `fakeEngine().doc` with `GetAllImages` added (the one
// guard readImagesInto itself requires, absent from the write-only fakeEngine above).
test('EMPIRICAL: readImagesInto() itself names the group-child size fields cx/cy, in EMU, for the SAME fixture shape the write-side VM test trusts -- the field names are not the GH #485 G1 mismatch', () => {
  const { readImagesInto } = require('../../src/drivers/eurooffice/docx-images-read.cjs');
  const eng = fakeEngine();
  const docInfo = {};
  readImagesInto({ ...eng.doc, GetAllImages: () => [] }, docInfo);
  assert.ok(Array.isArray(docInfo.groupShapeImages), JSON.stringify(docInfo.groupShapeImages));
  assert.equal(docInfo.groupShapeImages.length, 2, 'both children, blipFill-backed, are image-like');
  const row0 = docInfo.groupShapeImages.find(r => r.groupChildIndex === 0);
  assert.ok(row0, JSON.stringify(docInfo.groupShapeImages));
  assert.equal(row0.cx, 914400); // 25.4mm = 1 inch = 914400 EMU, the SAME mmToEmu conversion
  assert.equal(row0.cy, 914400);
  assert.deepEqual(Object.keys(row0).sort(), ['cx', 'cy', 'descr', 'drawingType', 'groupChildIndex', 'json', 'paragraph', 'paragraphIndex', 'part', 'title', 'wrapType']);
});

// GH #485 G1 round 4 (reviewer-named gap): every fixture above builds `primary` by hand, with the
// NORMALIZED field names directly -- the SAME blindness the GH #481 companion bug hid behind,
// named explicitly by the reviewer. This drives the driver's OWN raw row shape (the one the
// EMPIRICAL test above just proved readImagesInto() produces: cx/cy/descr/drawingType/wrapType)
// through inventory.cjs's REAL normalizeInventory(), then classify()/verifyPrimitive()/
// verifyPreservation() on the result -- not a re-description of the fix, the actual pipeline.
test('END TO END: a driver-shaped groupShapeImages row, through inventory.cjs\'s real normalizeInventory(), classifies/verifies/preserves correctly -- not the hand-built normalized fixture every other test in this file uses', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const driverRow = (groupChildIndex, cx, cy, over = {}) => ({ part: 'body', paragraph: ANCHOR, paragraphIndex: 1, groupChildIndex, descr: null, title: null, drawingType: null, wrapType: null, cx, cy, ...over });
  const op = opOf(STEP);

  const payload = { html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 914400, 914400)] } };
  const inv = normalizeInventory(payload);
  assert.ok(inv, 'normalizeInventory must not reject this minimal payload');
  assert.equal(inv.document.groupShapeImages[0].widthEmu, 914400, 'cx survives normalization as widthEmu');
  assert.equal(inv.document.groupShapeImages[0].heightEmu, 914400, 'cy survives normalization as heightEmu');
  assert.equal('cx' in inv.document.groupShapeImages[0], false, 'the raw name does not also survive');

  const gated = Object.freeze({ ...inv, internalGate: { groupChildImageResizeBridge: true } });
  const c = img.classify(gated, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const v = img.verifyPrimitive(op, { primary: gated }, { primary: { ...gated, document: { groupShapeImages: normalizeInventory({ html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 1828800, 914400)] } }).document.groupShapeImages } } });
  assert.equal(v.ok, true, JSON.stringify(v));
  const p = img.verifyPreservation(op, { primary: gated }, { primary: { ...gated, document: { groupShapeImages: normalizeInventory({ html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 1828800, 914400)] } }).document.groupShapeImages } } });
  assert.equal(p.ok, true, JSON.stringify(p));
});

// GH #485 G1 round 5 (reviewer-named follow-up): the END TO END test above only covers
// the PASS path -- a sibling-changed NEG through the SAME real normalizeInventory() pipeline,
// so verifyPreservation's otherGroupChildKey() (round 3's second fix, alongside widthEmu/
// heightEmu) is proven against the real normalized shape too, not just the hand-built one.
test('END TO END NEG: a sibling child that also changed size, through the SAME real normalizeInventory() pipeline, fails L3 named -- not the hand-built fixture every other preservation test in this file uses', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const driverRow = (groupChildIndex, cx, cy, over = {}) => ({ part: 'body', paragraph: ANCHOR, paragraphIndex: 1, groupChildIndex, descr: null, title: null, drawingType: null, wrapType: null, cx, cy, ...over });
  const op = opOf(STEP);

  const before = normalizeInventory({ html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 914400, 914400), driverRow(1, 457200, 457200)] } });
  const beforeGated = Object.freeze({ ...before, internalGate: { groupChildImageResizeBridge: true } });
  // the target (child 0) resized as requested, AND the sibling (child 1) also resized by mistake:
  const afterNeg = normalizeInventory({ html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 1828800, 914400), driverRow(1, 999999, 999999)] } });
  const afterNegGated = Object.freeze({ ...afterNeg, internalGate: { groupChildImageResizeBridge: true } });
  const v = img.verifyPrimitive(op, { primary: beforeGated }, { primary: afterNegGated });
  assert.equal(v.ok, true, 'the target itself resized correctly -- L1 passes');
  const p = img.verifyPreservation(op, { primary: beforeGated }, { primary: afterNegGated });
  assert.equal(p.ok, false, JSON.stringify(p));
  assert.equal(p.evidence.reason, 'group-child-image-other-child-changed');
  assert.ok(p.evidence.changedChildren.length >= 1, JSON.stringify(p));

  // POSITIVE control, same pipeline: the sibling left untouched -- L3 passes.
  const afterOk = normalizeInventory({ html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 1828800, 914400), driverRow(1, 457200, 457200)] } });
  const afterOkGated = Object.freeze({ ...afterOk, internalGate: { groupChildImageResizeBridge: true } });
  const pOk = img.verifyPreservation(op, { primary: beforeGated }, { primary: afterOkGated });
  assert.equal(pOk.ok, true, JSON.stringify(pOk));
});

test('RED CONTROL: the OLD, raw-field-reading image.cjs (cx/cy instead of widthEmu/heightEmu) reproduces the exact LIVE bug on the SAME real-normalizeInventory output -- classify names no size at all, verify reports observed=undefined', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const driverRow = (groupChildIndex, cx, cy, over = {}) => ({ part: 'body', paragraph: ANCHOR, paragraphIndex: 1, groupChildIndex, descr: null, title: null, drawingType: null, wrapType: null, cx, cy, ...over });
  const inv = normalizeInventory({ html: '<p>x</p>', document: { groupShapeImages: [driverRow(0, 914400, 914400)] } });
  const row = inv.document.groupShapeImages[0];
  assert.equal(row.cx, undefined, 'the normalized row never carries the raw name at all');
  // the pre-fix classify check, reproduced verbatim as a LOCAL function (not re-exported, not
  // reachable from outside this test): row.cx/row.cy instead of row.widthEmu/row.heightEmu.
  const oldFieldReadable = v => !(typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0);
  const oldUnreadable = !oldFieldReadable(row.cx) || !oldFieldReadable(row.cy);
  assert.equal(oldUnreadable, false, 'the OLD check never even recognized cx/cy as unreadable -- it saw undefined and called it readable');
  // and the OLD verify comparison (row.cx === op.widthEmu) always disagrees with a real request,
  // reproducing the exact LIVE detail shape (observedWidthEmu=undefined):
  const op = opOf(STEP);
  assert.notEqual(row.cx, op.widthEmu);
});

function runFull(block, prelude, body, Api) {
  // the SAME shape docx-driver.cjs's own dispatch produces: the block (which assigns
  // Api.GetEuroOfficeBridge) + the prelude (which reads it back) + the family's own command body,
  // run as one script against a fake Api/window -- never a re-description of the real pieces.
  const runner = new vm.Script('(function(Api, window){' + block + '\n' + prelude + body + '})');
  return runner.runInNewContext({})(Api, {});
}

test('the REAL built /10 bridge-block.js, through docx-driver.cjs\'s own prelude + image.cjs\'s own command body: resizes exactly the targeted child, sibling untouched', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf(STEP);
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 0 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ResizeBridgeWritePrelude();
  const eng = fakeEngine();
  const Api = { GetDocument: () => eng.doc };
  const out = runFull(block, prelude, body, Api);
  // a cross-realm object (vm.runInNewContext) is never deepStrictEqual to a same-realm literal --
  // compare field-by-field instead of the whole object.
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.deepEqual(Object.keys(out), ['ok']);
  assert.equal(eng.child0.getXfrmExtX(), 50.8); assert.equal(eng.child0.getXfrmExtY(), 25.4);
  assert.equal(eng.child1.getXfrmExtX(), 25.4); assert.equal(eng.child1.getXfrmExtY(), 25.4, 'the sibling is untouched');
});
test('the REAL built /10 bridge-block.js NEG: an out-of-range groupChildIndex refuses named, no write attempted', () => {
  const blockPath = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10-candidate/bridge-block.js');
  const block = fs.readFileSync(blockPath, 'utf8');
  const op = opOf({ intent: 'set_image_size', selector: { paragraph: ANCHOR, groupChildIndex: 9 }, widthEmu: 1828800, heightEmu: 914400 });
  const target = { kind: 'group-child-image', paragraph: ANCHOR, groupChildIndex: 9 };
  const { body } = img.lower(op, target);
  const prelude = driver.gh485U3ResizeBridgeWritePrelude();
  const eng = fakeEngine();
  const Api = { GetDocument: () => eng.doc };
  const out = runFull(block, prelude, body, Api);
  assert.equal(out.ok, false);
  assert.ok(String(out.reason).includes('group-child-index-out-of-range'), JSON.stringify(out));
  assert.equal(eng.child0.getXfrmExtX(), 25.4); assert.equal(eng.child1.getXfrmExtX(), 25.4);
});

// ---- verify ----

test('verify (GREEN): the targeted child matches the request at L1, every sibling unchanged at L3', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 457200, 457200), groupRow(1, 457200, 457200)]) };
  const after = { primary: primaryOf([groupRow(0, 1828800, 914400), groupRow(1, 457200, 457200)]) };
  const l1 = img.verifyPrimitive(op, before, after);
  assert.equal(l1.ok, true, JSON.stringify(l1));
  const l3 = img.verifyPreservation(op, before, after);
  assert.equal(l3.ok, true, JSON.stringify(l3));
});
test('verify NEG: a sibling that also changed fails L3 named; a target that did not resize fails L1; a count change fails L3', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 457200, 457200), groupRow(1, 457200, 457200)]) };
  const siblingChanged = { primary: primaryOf([groupRow(0, 1828800, 914400), groupRow(1, 999999, 999999)]) };
  const l3 = img.verifyPreservation(op, before, siblingChanged);
  assert.equal(l3.ok, false); assert.ok(l3.evidence.changedChildren.length >= 1);
  const notResized = { primary: primaryOf([groupRow(0, 457200, 457200), groupRow(1, 457200, 457200)]) };
  assert.equal(img.verifyPrimitive(op, before, notResized).ok, false);
  const countChanged = { primary: primaryOf([groupRow(0, 1828800, 914400)]) };
  assert.equal(img.verifyPreservation(op, before, countChanged).ok, false);
});

// ---- GH #485 G1 (LIVE finding, a disposable rev10c-candidate test instance, BRANCH_A/B): a
// failing L1/L3 named NEITHER reason NOR detail -- RED (the pre-fix shape) vs GREEN (named,
// using the REAL measured the production host transition: before 914400x914400, after a requested
// 1828800x457200), plus the PASS case carrying neither key. ----

test('RED/GREEN: verifyPrimitive on a cx/cy mismatch now names a reason + a detail carrying the requested vs. observed values and the row id -- the pre-fix shape named neither', () => {
  const liveOp = opOf({ intent: 'set_image_size', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, widthEmu: 1828800, heightEmu: 457200 });
  const liveBefore = { primary: primaryOf([groupRow(0, 914400, 914400)]) };
  const ok = img.verifyPrimitive(liveOp, liveBefore, { primary: primaryOf([groupRow(0, 1828800, 457200)]) });
  assert.equal(ok.ok, true);
  assert.equal(ok.evidence.reason, undefined); assert.equal(ok.evidence.detail, undefined, 'PASS carries neither key -- the RED shape named neither on FAILURE either, which was the bug');

  // the actual G1-shaped failure: the write persisted (measured independently, BRANCH_A/B), but
  // the fresh read the product's own L1 uses still reports the OLD value -- GREEN names it now.
  const stillOld = img.verifyPrimitive(liveOp, liveBefore, { primary: primaryOf([groupRow(0, 914400, 914400)]) });
  assert.equal(stillOld.ok, false);
  assert.equal(stillOld.evidence.reason, 'group-child-image-resize-mismatch');
  assert.match(stillOld.evidence.detail, /requestedWidthEmu=1828800;requestedHeightEmu=457200;observedWidthEmu=914400;observedHeightEmu=914400;groupChildIndex=0;rowId=/);
});

test('RED/GREEN: verifyPrimitive before-/after-target-not-found and -ambiguous now carry a detail too, not just a reason', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 457200, 457200)]) };
  const notFoundAfter = img.verifyPrimitive(op, before, { primary: primaryOf([]) });
  assert.equal(notFoundAfter.ok, false);
  assert.equal(notFoundAfter.evidence.reason, 'after-group-child-target-not-found');
  assert.match(notFoundAfter.evidence.detail, /groupChildIndex=0;paragraph=.*beforeWidthEmu=457200;beforeHeightEmu=457200/);
  const notFoundBefore = img.verifyPrimitive(op, { primary: primaryOf([]) }, before);
  assert.equal(notFoundBefore.evidence.reason, 'before-group-child-target-not-found');
  assert.match(notFoundBefore.evidence.detail, /groupChildIndex=0;paragraph=/);
});

test('RED/GREEN: verifyPreservation on a changed sibling now names a reason + detail too, a count change gets its own named reason, PASS carries neither key', () => {
  const op = opOf(STEP);
  const before = { primary: primaryOf([groupRow(0, 457200, 457200), groupRow(1, 457200, 457200)]) };
  const okAfter = { primary: primaryOf([groupRow(0, 1828800, 914400), groupRow(1, 457200, 457200)]) };
  const ok = img.verifyPreservation(op, before, okAfter);
  assert.equal(ok.ok, true); assert.equal(ok.evidence.reason, undefined); assert.equal(ok.evidence.detail, undefined);

  const siblingChanged = { primary: primaryOf([groupRow(0, 1828800, 914400), groupRow(1, 999999, 999999)]) };
  const sc = img.verifyPreservation(op, before, siblingChanged);
  assert.equal(sc.evidence.reason, 'group-child-image-other-child-changed');
  assert.match(sc.evidence.detail, /changedChildren=\[.+\];countBefore=2;countAfter=2/);

  const countChanged = { primary: primaryOf([groupRow(0, 1828800, 914400)]) };
  const cc = img.verifyPreservation(op, before, countChanged);
  assert.equal(cc.evidence.reason, 'group-child-image-count-changed');
  assert.match(cc.evidence.detail, /countBefore=2;countAfter=1/);
});
