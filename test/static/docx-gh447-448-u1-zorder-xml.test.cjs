'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { storedAnchorZOrder, attachZOrder, anchorFamilyOf } = require('../../src/adapters/docx/image-shape-zorder-xml.cjs');

/**
 * GH #447/#448 U1: `relativeHeight` -- the real OOXML wp:anchor attribute for a
 * floating object's sibling stacking order. LIVE-measured (U1 probe, prod, 2026-11-23): reachable
 * ONLY through the stored package, no live ToJSON field exposes it. This module is the z-order
 * sibling of image-shape-placement-align-xml.cjs's own attachFloatingAlign -- same mechanism
 * (document-order token-scan, positional zip, fail-closed on a count mismatch), own file.
 *
 * kor4 (GH #448 U2 release-acceptance LIVE, prod, 2026-11-23 -- #ref): a REAL product bug, found
 * by a maintainer's own release-acceptance harness, not a probe artifact -- the count check compared the
 * FAMILY-filtered live subset (images only, or shapes only) against the document's TOTAL
 * top-level <wp:anchor> count (every family combined), so EVERY mixed document (a floating image
 * sharing a document with a floating shape) failed the count check on BOTH calls, leaving every
 * relativeHeight null. Fixed by tagging each stored anchor with its own `family` and filtering to
 * the caller's family before the count check -- see the module's own header for the full
 * reasoning (why the first drawing-content marker is reliable, why group/unclassifiable anchors
 * are excluded from both family counts).
 */

const DOC = (...anchors) => `<w:document><w:body><w:p><w:r>${anchors.join('</w:r></w:p><w:p><w:r>')}</w:r></w:p></w:body></w:document>`;
// GH #447/#448 kor4: every default-family ANCHOR fixture below carries a `<pic:pic/>` marker (an
// IMAGE anchor), since storedAnchorZOrder/attachZOrder now require a matching `family` before the
// count check -- see anchorFamilyOf's own tests below for the family classification itself.
const ANCHOR = (relativeHeight, extra = '', family = '<a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic>') => `<wp:anchor${relativeHeight === null ? '' : ` relativeHeight="${relativeHeight}"`}${extra}><wp:posOffset>0</wp:posOffset>${family}</wp:anchor>`;

test('storedAnchorZOrder: reads relativeHeight off the wp:anchor OPENING TAG, in document order; an absent attribute is null, never a default; tags each anchor\'s own family', () => {
  const xml = DOC(ANCHOR(251658240), ANCHOR(null), ANCHOR(5120));
  const out = storedAnchorZOrder(xml);
  assert.deepEqual(out, [{ relativeHeight: 251658240, family: 'image' }, { relativeHeight: null, family: 'image' }, { relativeHeight: 5120, family: 'image' }]);
});

test('storedAnchorZOrder: ignores attributes of the SAME name elsewhere in the body (e.g. a different element), only the wp:anchor open tag counts; a nested wp:anchor (defensive, not expected per OOXML) is not double-counted; no drawing-content marker at all -> family null, named, never guessed', () => {
  const xml = `<w:document><w:body><w:p><w:r><wp:anchor relativeHeight="100"><wp:inner relativeHeight="999"/></wp:anchor></w:r></w:p></w:body></w:document>`;
  assert.deepEqual(storedAnchorZOrder(xml), [{ relativeHeight: 100, family: null }]);
});

test('storedAnchorZOrder: a non-string / empty input is zero anchors, never a throw', () => {
  assert.deepEqual(storedAnchorZOrder(null), []);
  assert.deepEqual(storedAnchorZOrder(''), []);
  assert.deepEqual(storedAnchorZOrder(undefined), []);
});

test('attachZOrder: zips the live rows with the stored relativeHeight, positionally, in document order -- EVERY row is a NEW frozen object (unlike attachFloatingAlign, there is no live value to short-circuit against)', () => {
  const xml = DOC(ANCHOR(4096), ANCHOR(5120), ANCHOR(6144));
  const live = [{ index: 0, vAlign: 'top' }, { index: 1, vAlign: 'center' }, { index: 2, vAlign: 'bottom' }];
  const rec = attachZOrder(live, xml, null, 'image');
  assert.equal(rec.reconciled, true);
  assert.equal(rec.count, 3);
  assert.deepEqual(rec.rows.map(r => r.relativeHeight), [4096, 5120, 6144]);
  assert.equal(rec.rows[0].vAlign, 'top', 'every other field is carried through unchanged');
  assert.notEqual(rec.rows[0], live[0], 'a NEW object -- never mutates the caller\'s own row');
});

test('attachZOrder: a count mismatch leaves EVERY row\'s relativeHeight null, named, never a guess', () => {
  const xml = DOC(ANCHOR(4096));
  const live = [{ index: 0 }, { index: 1 }];
  const rec = attachZOrder(live, xml, null, 'image');
  assert.equal(rec.reconciled, false);
  assert.match(rec.reason, /live-document-differs-from-stored-package/);
  assert.deepEqual(rec.rows.map(r => r.relativeHeight), [null, null]);
});

test('attachZOrder: no document.xml (unavailableReason set) -- every row\'s relativeHeight null, the reason passed through unchanged', () => {
  const rec = attachZOrder([{ index: 0 }], null, 'stored-read-unavailable: no broker package source configured', 'image');
  assert.equal(rec.reconciled, false);
  assert.equal(rec.reason, 'stored-read-unavailable: no broker package source configured');
  assert.equal(rec.rows[0].relativeHeight, null);
});

test('attachZOrder: an empty live-rows array reconciles trivially (0 == 0), never a mismatch', () => {
  const rec = attachZOrder([], '<w:document/>', null, 'image');
  assert.equal(rec.reconciled, true);
  assert.deepEqual(rec.rows, []);
});

test('RED CONTROL: storedAnchorZOrder does NOT match a relativeHeight-shaped attribute on a sibling element outside any wp:anchor at all', () => {
  const xml = `<w:document><w:body><w:p relativeHeight="999"><w:r><w:t>plain text, no anchor</w:t></w:r></w:p></w:body></w:document>`;
  assert.deepEqual(storedAnchorZOrder(xml), []);
});

// ---- anchorFamilyOf (kor4: the per-anchor family classifier itself) --------------------------------

test('anchorFamilyOf: pic:pic -> image, wps:wsp -> shape, wpg:wgp -> group, none of the three -> null (never guessed)', () => {
  assert.equal(anchorFamilyOf('<a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic>'), 'image');
  assert.equal(anchorFamilyOf('<a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic>'), 'shape');
  assert.equal(anchorFamilyOf('<a:graphic><a:graphicData><wpg:wgp/></a:graphicData></a:graphic>'), 'group');
  assert.equal(anchorFamilyOf('<wp:posOffset>0</wp:posOffset>'), null);
});

test('anchorFamilyOf: takes the FIRST marker only -- an embedded drawing nested inside a text box\'s own w:txbxContent (a DIFFERENT, inner anchor\'s content) never overrides the anchor\'s own, outer family', () => {
  const shapeWithEmbeddedImage = '<a:graphic><a:graphicData><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic>';
  assert.equal(anchorFamilyOf(shapeWithEmbeddedImage), 'shape');
});

test('anchorFamilyOf: a word-boundary match -- does not false-positive on a longer tag name that merely starts with the same prefix', () => {
  assert.equal(anchorFamilyOf('<wps:wspFoo/>'), null);
  assert.equal(anchorFamilyOf('<pic:picFrame/>'), null);
});

// ---- the kor4 regression itself: a MIXED document must reconcile BOTH families independently ------

test('attachZOrder: a MIXED document (one image anchor, one shape anchor) reconciles each family independently -- the kor4 fix for the real product bug (#ref, #448 release-acceptance)', () => {
  const imgAnchor = ANCHOR(4096);
  const shpAnchor = ANCHOR(5120, '', '<a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic>');
  const xml = DOC(imgAnchor, shpAnchor);
  const imgLive = [{ index: 0 }];
  const shpLive = [{ index: 0 }];

  // HOTFIX (dev-lead decision): a missing `family` used to silently filter to zero
  // (the OLD RED CONTROL this replaces) -- the exact shape adapter.cjs's own missed 4th-argument
  // attachFloatingAlign call site produced. `family` is now REQUIRED, validated first, named throw.
  assert.throws(() => attachZOrder(imgLive, xml, null), /family must be one of image\/shape/, 'a missing family must throw, named, never silently filter to reconciled:false');

  const imgRec = attachZOrder(imgLive, xml, null, 'image');
  assert.equal(imgRec.reconciled, true, JSON.stringify(imgRec));
  assert.equal(imgRec.rows[0].relativeHeight, 4096);

  const shpRec = attachZOrder(shpLive, xml, null, 'shape');
  assert.equal(shpRec.reconciled, true, JSON.stringify(shpRec));
  assert.equal(shpRec.rows[0].relativeHeight, 5120);
});

test('attachZOrder: a group anchor in the same mixed document is excluded from BOTH family counts -- a named gap, matching the live side already excluding group wrappers from both images[] and shapes[] (docx-images-read.cjs/docx-shapes-read.cjs)', () => {
  const imgAnchor = ANCHOR(4096);
  const groupAnchor = ANCHOR(9999, '', '<a:graphic><a:graphicData><wpg:wgp/></a:graphicData></a:graphic>');
  const xml = DOC(imgAnchor, groupAnchor);
  const imgRec = attachZOrder([{ index: 0 }], xml, null, 'image');
  assert.equal(imgRec.reconciled, true, 'the group anchor must not inflate the image-family stored count');
  assert.equal(imgRec.rows[0].relativeHeight, 4096);
});
