'use strict';

/**
 * GH #447 U2g (the dev-lead's own LIVE review of U2f): `verifyPrimitive`'s PRIMARY path
 * (`targetRowFor(after, op)` succeeding) used to trust a re-resolution of the operation's OWN
 * selector against the AFTER observation outright -- "found a row, and it is at the document max"
 * was read as "verified", even though `Copy()+AddDrawing()+Delete()` can shift the SAME
 * chain/ordinal the selector is keyed on. Test 1 below reproduces that PRE-U2g code verbatim and
 * proves the gap was real (`ok:true` on a row that is NOT the one this op moved).
 *
 * U2g's OWN fix (an identity check layered ON TOP of the chain re-walk, still gated on
 * relativeHeight) is SUPERSEDED by GH #447 U2h: `verifyPrimitive` no longer
 * re-resolves the operation's selector/chain against `after` AT ALL, and no longer reads
 * relativeHeight at all (a SEPARATE, structural reason -- see z-order.cjs's own module header and
 * `test/static/gh447-u2h-zorder-live-identity-and-stored-front-verify.test.cjs`). It now scans
 * EVERY row of this op's kind for a content-identity match against `before`'s own exact lookup --
 * which makes the chain-shift scenario below a NON-ISSUE by construction: content is found
 * wherever it lives, never by re-walking a chain that may have moved. Tests 2-7 below, on the SAME
 * fixtures U2g originally used, now demonstrate that the CURRENT code resolves correctly despite
 * the shift (the live-identity scan is immune to it), not that it refuses it.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const zOrder = require('../../src/adapters/docx/families/z-order.cjs');

function enrichmentWith(imageByIndex, shapeByIndex = {}) {
  return { zOrder: { reconciled: true, imageByIndex, shapeByIndex } };
}

// ---- IMAGE fixtures: two images sharing the SAME anchor paragraph, distinct content -------------

const IMAGE_CONTENT_A = { widthEmu: 100, heightEmu: 200, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, part: 'body' };
const IMAGE_CONTENT_B = { widthEmu: 500, heightEmu: 600, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 700, vRel: 'page', vAlign: null, vOffset: 800, part: 'body' };

/** BEFORE: ordinal 1 at HOST is content A (OUR target), ordinal 2 is content B (never touched). */
const beforeImageFixture = { primary: { document: { images: [
  { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_A },
  { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_B },
] } } };

/** AFTER, SHIFTED: Copy()+AddDrawing()+Delete() re-ordered the two images sharing 'HOST' -- the
 * SAME selector (paragraph:'HOST', ordinal:1) now resolves to content B's row, not content A's.
 * Content B's row is (adversarially, matching U2g's own fixture) given the document's max
 * relativeHeight -- irrelevant to the CURRENT code, which never reads relativeHeight here at all. */
const afterImageShifted = { primary: { document: { images: [
  { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_B },
  { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_A },
] } }, enrichment: enrichmentWith({ 0: 999, 1: 100 }) };

const imageOp = { kind: 'image', selector: { paragraph: 'HOST', ordinal: 1 } };

test('RED: reproducing the PRE-U2g primary path verbatim (no identity check, relativeHeight-gated) on shifted data reports a FALSE ok:true -- proves the ORIGINAL gap was real', () => {
  // the exact pre-U2g body: trust targetRowFor(after) outright once it succeeds.
  function preU2gVerifyPrimitive(op, after) {
    const t = zOrder.targetRowFor(after && after.primary, op);
    if (!t.ok) return { ok: false, evidence: { reason: `after-${t.reason}` } };
    const z = zOrder.zOrderOf(after && after.enrichment, op.kind, t.row.index);
    if (!z.ok) return { ok: false, evidence: { reason: z.reason } };
    return { ok: z.mine === z.max, evidence: { index: t.row.index, relativeHeight: z.mine, targetRelativeHeight: z.max } };
  }
  const out = preU2gVerifyPrimitive(imageOp, afterImageShifted);
  assert.equal(out.ok, true); // the false positive U2g (then U2h) fixed
  assert.equal(out.evidence.index, 0); // content B's row -- NOT the row this op actually moved
});

test('U2h: the SAME shifted input now resolves CORRECTLY -- the live-identity scan finds content A wherever it lives, immune to the chain shift that fooled the pre-U2g code', () => {
  const out = zOrder.verifyPrimitive(imageOp, beforeImageFixture, afterImageShifted);
  assert.equal(out.ok, true);
  assert.equal(out.evidence.index, 1); // content A's row in the SHIFTED data -- found by content, not by re-walking the selector
  assert.equal(out.evidence.reason, undefined);
});

test('U2h: the common, UNSHIFTED case is unaffected -- the live-identity scan finds the same row the selector would have', () => {
  const afterUnshifted = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_B },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImageFixture, afterUnshifted);
  assert.equal(out.ok, true);
  assert.equal(out.evidence.index, 0);
  assert.equal(out.evidence.positionInFamily, 0);
  assert.equal(out.evidence.liveFamilyCount, 2);
});

test('U2h: the target\'s content is genuinely GONE from `after` (no row anywhere matches) -- a named miss, never a crash or a guessed row', () => {
  const afterGone = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_B },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImageFixture, afterGone);
  assert.equal(out.ok, false);
  assert.equal(out.evidence.reason, 'z-order-live-identity-not-found');
});

test('U2h: the target\'s content matches MORE THAN ONE row in `after` (e.g. a duplicate) -- ambiguous, a named miss, never a guess among several', () => {
  const afterDuplicated = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_CONTENT_A },
  ] } } };
  const out = zOrder.verifyPrimitive(imageOp, beforeImageFixture, afterDuplicated);
  assert.equal(out.ok, false);
  assert.equal(out.evidence.reason, 'z-order-live-identity-ambiguous');
});

test('U2h: when `before` itself cannot be re-resolved, verify refuses named (never silently trusts an unconfirmed after-row)', () => {
  const brokenBefore = { primary: { document: { images: [] } } };
  const out = zOrder.verifyPrimitive(imageOp, brokenBefore, afterImageShifted);
  assert.equal(out.ok, false);
  assert.equal(out.evidence.reason, 'z-order-verify-identity-unconfirmed');
  assert.equal(typeof out.evidence.identityReason, 'string');
});

// ---- SHAPE: the SAME gap, reproduced on the shape kind. -----------------------------------------

const SHAPE_CONTENT_A = { widthEmu: 100, heightEmu: 200, drawingType: 'anchor', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, preset: 'rect', fill: 'FILL-A', stroke: 'STROKE-A', text: null };
const SHAPE_CONTENT_B = { widthEmu: 500, heightEmu: 600, drawingType: 'anchor', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 700, vRel: 'page', vAlign: null, vOffset: 800, preset: 'ellipse', fill: 'FILL-B', stroke: 'STROKE-B', text: null };
const shapeOp = { kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };

const beforeShapeFixture = { primary: {
  blocks: [{ kind: 'paragraph', text: 'ANCHOR' }],
  document: { shapes: [
    { index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_CONTENT_A },
    { index: 1, previous: 'OTHER', paragraph: '', ...SHAPE_CONTENT_B },
  ] },
} };

test('U2h SHAPE: the chain-shifted data (the exact selector-based lookup would land on the WRONG shape) is resolved CORRECTLY, by content -- the SAME gap, same fix, other kind', () => {
  // the chain shifted: content B now claims 'ANCHOR' -- the OLD, selector-re-walk-based lookup
  // would land on content B (confirmed below); the CURRENT code never consults it for identity.
  const afterShiftedShape = { primary: {
    blocks: [{ kind: 'paragraph', text: 'ANCHOR' }],
    document: { shapes: [
      { index: 0, previous: 'OTHER', paragraph: '', ...SHAPE_CONTENT_A },
      { index: 1, previous: 'ANCHOR', paragraph: '', ...SHAPE_CONTENT_B },
    ] },
  } };
  const exact = zOrder.targetRowFor(afterShiftedShape.primary, shapeOp);
  assert.equal(exact.ok, true); // confirms the chain-walk really does succeed, unambiguously, on this data
  assert.equal(exact.row.index, 1); // and would have landed on content B -- NOT the row this op moved
  const out = zOrder.verifyPrimitive(shapeOp, beforeShapeFixture, afterShiftedShape);
  assert.equal(out.ok, true);
  assert.equal(out.evidence.index, 0); // content A, found by content -- not content B, which the chain walk would have given
});

test('U2h SHAPE: the common, unshifted case is unaffected', () => {
  const afterUnshiftedShape = { primary: {
    blocks: [{ kind: 'paragraph', text: 'ANCHOR' }],
    document: { shapes: [
      { index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_CONTENT_A },
      { index: 1, previous: 'OTHER', paragraph: '', ...SHAPE_CONTENT_B },
    ] },
  } };
  const out = zOrder.verifyPrimitive(shapeOp, beforeShapeFixture, afterUnshiftedShape);
  assert.equal(out.ok, true);
  assert.equal(out.evidence.index, 0);
});
