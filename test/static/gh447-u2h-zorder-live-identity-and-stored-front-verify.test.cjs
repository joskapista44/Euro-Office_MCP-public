'use strict';

/**
 * GH #447 U2h (the dev-lead's own design -- the fix for the U2f LIVE symptom U2g's
 * own identity-check did NOT touch): `verifyPrimitive` no longer reads relativeHeight at all.
 *
 * ROOT CAUSE (LIVE evidence, the dev-lead's own U447L1 DIAG2/DIAG3, no new LIVE round needed to find it):
 * the saved package's relativeHeight stayed at its PRE-dispatch value for 12520 ms after dispatch
 * returned, in the SAME session, every poll tick -- a structural consequence of TWO independently
 * correct, deliberate decisions colliding: GH #448 proved relativeHeight is reachable ONLY through
 * the SAVED package (no live fallback exists); `core/persistence/verified-writes.cjs`'s
 * `decidePersistence` (an owner-level safety policy) only force-saves AFTER `verifyPrimitive`
 * already reports `verified:true` ("the framework never forceSaves solely for a mutation whose
 * correctness is unproven"). A same-session, relativeHeight-dependent L1 therefore could NEVER
 * pass on the FIRST call: it needs the save, and the save needs it to have already passed.
 *
 * THE FIX, two independently provable halves:
 *   L1 (`verifyPrimitive`, this file's first half): proves ONLY what is LIVE-provable, in-session
 *      -- the pre-dispatch target's own content now exists EXACTLY ONCE among this op's kind
 *      (`liveIdentityMatch`). This alone earns `verified:true`, which (unchanged) triggers the
 *      forcesave.
 *   post-save (`storedFrontVerify`, this file's second half): called from write-tools.cjs AFTER
 *      the save (the SAME `runXxxStoredVerify` pattern GH #445/#453 already use), reads
 *      relativeHeight from the NOW-SAVED package and confirms the "at front" claim -- zipped
 *      POSITIONALLY against the L1 evidence's own `positionInFamily`/`liveFamilyCount`.
 *
 * RED (a): the live-identity half alone, missing/ambiguous/not-found -- never verified.
 * RED (b): after save, the target is NOT at the document max -- MISMATCH, never a silent pass.
 * (c), the harness-shaped expectation (first round APPLIED + zOrderStored VERIFIED), is a LIVE
 * acceptance claim and is NOT testable offline -- see this file's own closing note.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const zOrder = require('../../src/adapters/docx/families/z-order.cjs');

// ---- liveIdentityMatch / verifyPrimitive (L1) ----------------------------------------------------

const IMAGE_A = { widthEmu: 100, heightEmu: 200, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, part: 'body' };
const IMAGE_B = { widthEmu: 500, heightEmu: 600, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 700, vRel: 'page', vAlign: null, vOffset: 800, part: 'body' };
const beforeImage = { primary: { document: { images: [
  { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
  { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_B },
] } } };
const imageOp = { kind: 'image', selector: { paragraph: 'HOST', ordinal: 1 } };

test('RED (a) -- liveIdentityMatch: the target content is not found anywhere among this kind -- a named miss, never a guess', () => {
  const after = { primary: { document: { images: [{ index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_B }] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImage, after);
  assert.equal(out.ok, false);
  assert.equal(out.evidence.reason, 'z-order-live-identity-not-found');
});

test('RED (a) -- liveIdentityMatch: the target content matches MORE THAN ONE row -- ambiguous, a named miss, never a guess among several', () => {
  const after = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImage, after);
  assert.equal(out.ok, false);
  assert.equal(out.evidence.reason, 'z-order-live-identity-ambiguous');
});

test('RED (a) -- liveIdentityMatch: an unreadable `document.images` is a named miss, never a crash', () => {
  const out = zOrder.liveIdentityMatch({ document: {} }, 'image', 'anything');
  assert.equal(out.ok, false);
  assert.equal(out.reason, 'z-order-live-rows-unreadable');
});

test('verifyPrimitive (L1): the common case PASSES on content identity alone, carrying positionInFamily/liveFamilyCount forward for the post-save check -- never relativeHeight', () => {
  const after = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_B },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImage, after);
  assert.equal(out.ok, true);
  assert.deepEqual(out.evidence, { index: 0, positionInFamily: 0, liveFamilyCount: 2 });
});

test('verifyPrimitive (L1): a THIRD, unrelated floating image elsewhere does not change positionInFamily/liveFamilyCount for a target that is still first in document order', () => {
  const after = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_B },
    { index: 2, paragraph: 'ELSEWHERE', placement: 'floating', widthEmu: 1, heightEmu: 1, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 0, vRel: 'page', vAlign: null, vOffset: 0, part: 'body' },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImage, after);
  assert.equal(out.ok, true);
  assert.equal(out.evidence.liveFamilyCount, 3);
  assert.equal(out.evidence.positionInFamily, 0);
});

test('verifyPrimitive (L1): an inline (non-floating) image carrying the SAME content as the target is excluded from the scan (rowsOfKind only counts body+floating) -- no false ambiguity', () => {
  const after = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
    { index: 1, paragraph: 'ELSEWHERE', placement: 'inline', ...IMAGE_A },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImage, after);
  assert.equal(out.ok, true);
  assert.equal(out.evidence.liveFamilyCount, 1);
});

// ---- storedFrontVerify (post-save, stored-package-only) -----------------------------------------
//
// storedAnchorZOrder (image-shape-zorder-xml.cjs) reads EVERY <wp:anchor>'s relativeHeight + family
// off the raw document.xml text, in document order -- the fixtures below are minimal, hand-built
// XML fragments carrying just that shape (relativeHeight attribute + a pic:pic/wps:wsp marker to
// name the family), the SAME contract attachZOrder's own tests already use.
function anchorXml(relativeHeight, family) {
  const marker = family === 'image' ? '<pic:pic/>' : '<wps:wsp/>';
  return `<wp:anchor relativeHeight="${relativeHeight}">${marker}</wp:anchor>`;
}
function docXml(anchors) {
  return `<w:document><w:body>${anchors.map(a => anchorXml(a.relativeHeight, a.family)).join('')}</w:body></w:document>`;
}

const zOrderOp = { kind: 'image' };

test('storedFrontVerify: VERIFIED -- the target (by its carried-forward position) is now at the document max among EVERY floating object, cross-family', () => {
  // two images (target at position 0) + one shape, document order -- target's relativeHeight (999) is the overall max.
  const xml = docXml([{ relativeHeight: 999, family: 'image' }, { relativeHeight: 100, family: 'image' }, { relativeHeight: 500, family: 'shape' }]);
  const out = zOrder.storedFrontVerify(zOrderOp, { positionInFamily: 0, liveFamilyCount: 2 }, xml);
  assert.equal(out.status, 'VERIFIED');
  assert.equal(out.relativeHeight, 999);
  assert.equal(out.targetRelativeHeight, 999);
});

test('RED (b): post-save, the target is NOT at the document max (another floating object, cross-family, is higher) -- MISMATCH, never a silent pass', () => {
  const xml = docXml([{ relativeHeight: 200, family: 'image' }, { relativeHeight: 100, family: 'image' }, { relativeHeight: 500, family: 'shape' }]);
  const out = zOrder.storedFrontVerify(zOrderOp, { positionInFamily: 0, liveFamilyCount: 2 }, xml);
  assert.equal(out.status, 'MISMATCH');
  assert.equal(out.relativeHeight, 200);
  assert.equal(out.targetRelativeHeight, 500);
});

test('storedFrontVerify: NOT_MEASURED -- the L1 evidence itself is missing (no positionInFamily/liveFamilyCount to zip against)', () => {
  const xml = docXml([{ relativeHeight: 999, family: 'image' }]);
  assert.equal(zOrder.storedFrontVerify(zOrderOp, null, xml).status, 'NOT_MEASURED');
  assert.equal(zOrder.storedFrontVerify(zOrderOp, {}, xml).status, 'NOT_MEASURED');
});

test('storedFrontVerify: NOT_MEASURED -- the saved package\'s document.xml could not be read at all', () => {
  const out = zOrder.storedFrontVerify(zOrderOp, { positionInFamily: 0, liveFamilyCount: 1 }, null);
  assert.equal(out.status, 'NOT_MEASURED');
  assert.equal(out.failureReason, 'saved-package-document-xml-unreadable');
});

test('storedFrontVerify: NOT_MEASURED -- the saved family count differs from what L1 saw live (something else changed the floating population between dispatch and save) -- never a guessed position', () => {
  const xml = docXml([{ relativeHeight: 999, family: 'image' }]); // only 1 image now, L1 saw 2
  const out = zOrder.storedFrontVerify(zOrderOp, { positionInFamily: 0, liveFamilyCount: 2 }, xml);
  assert.equal(out.status, 'NOT_MEASURED');
  assert.match(out.failureReason, /stored-family-count-changed/);
});

test('storedFrontVerify: NOT_MEASURED -- the carried-forward position does not land on a readable row (defensive; should not occur if the count check above already passed)', () => {
  const xml = docXml([{ relativeHeight: 999, family: 'shape' }]); // 1 shape, 0 images
  const out = zOrder.storedFrontVerify(zOrderOp, { positionInFamily: 0, liveFamilyCount: 0 }, xml);
  // liveFamilyCount 0 means mine.length (0, no images) === 0: passes the count check, then position
  // 0 on a zero-length array is undefined -- named, not a crash.
  assert.equal(out.status, 'NOT_MEASURED');
  assert.equal(out.failureReason, 'z-order-stored-target-relativeheight-unreadable');
});

test('storedFrontVerify: shape kind reads the SAME way, cross-family max (an image can legitimately be the overall max even when verifying a shape target)', () => {
  const xml = docXml([{ relativeHeight: 999, family: 'image' }, { relativeHeight: 100, family: 'shape' }]);
  const out = zOrder.storedFrontVerify({ kind: 'shape' }, { positionInFamily: 0, liveFamilyCount: 1 }, xml);
  assert.equal(out.status, 'MISMATCH');
  assert.equal(out.relativeHeight, 100);
  assert.equal(out.targetRelativeHeight, 999);
});

/*
 * (c), the harness-shaped claim (the RELEASE-ACCEPTANCE harness's FIRST round reaches APPLIED,
 * with a `zOrderStored: VERIFIED` entry in the receipt's persistence block) is NOT testable here:
 * it depends on write-tools.cjs actually calling `storedFrontVerify` post-save (the wiring the
 * dev-lead's own comment names, `runZOrderStoredVerify`/`applyZOrderStoredVerify`, mirrored on
 * `runDrawingGroupStoredVerify`/`applyDrawingGroupStoredVerify`) AND on a real DS round-trip
 * (dispatch -> forcesave -> saved-package read) this author has no LIVE access to run. This file
 * proves the TWO HALVES are each individually sound; wiring them together end-to-end and proving
 * it on production DS is the acceptance harness's own job, unchanged from before this patch.
 */
