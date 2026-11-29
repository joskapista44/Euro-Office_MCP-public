'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { classify, verifyPrimitive, wholeTaskChecks, reconciledAlignOf, POSITION_H_ALIGN, POSITION_V_ALIGN, plan } = require('../../src/adapters/docx/families/image.cjs');
const { attachFloatingAlign, storedAnchorAligns } = require('../../src/adapters/docx/image-shape-placement-align-xml.cjs');

/**
 * GH #440 U2 kor4 (a LIVE finding, prod): the 45-row kor3 table
 * showed TWO independent defects on a FLOATING image's align:
 *   (A) 'inside' / 'outside' is never stored -- the setter returns true, but the engine silently
 *       writes a DIFFERENT value instead (H: 'left', V: 'center', 12/12 measured).
 *   (B) a VALID stored align ('top') can read back as a DIFFERENT value through the live ToJSON
 *       getter ('outside', measured 3/3 on every relativeFrom frame).
 * a maintainer's decision: (A) removed from the schema entirely (both axes); (B) fixed by reading
 * hAlign/vAlign from the STORED package, reconciled positionally with the live floating rows,
 * for set_image_position's own classify/verifyPrimitive -- never a forward/reverse lookup table
 * (a document genuinely set to 'outside' by some other tool would look identical).
 */

test('decision A: inside/outside is not offered on EITHER axis', () => {
  assert.equal(POSITION_H_ALIGN.includes('inside'), false);
  assert.equal(POSITION_H_ALIGN.includes('outside'), false);
  assert.equal(POSITION_V_ALIGN.includes('inside'), false);
  assert.equal(POSITION_V_ALIGN.includes('outside'), false);
  assert.deepEqual([...POSITION_H_ALIGN], ['left', 'center', 'right']);
  assert.deepEqual([...POSITION_V_ALIGN], ['top', 'center', 'bottom']);
});

test('decision A: plan() refuses a set_image_position step asking for inside/outside, on either axis, named', () => {
  const base = { intent: 'set_image_position', selector: { paragraph: 'p', ordinal: 1 } };
  const hInside = plan({ ...base, horizontal: { relativeTo: 'margin', align: 'inside' }, vertical: { relativeTo: 'page', offsetEmu: 10000 } }, 0);
  assert.equal(hInside.ok, false, JSON.stringify(hInside));
  assert.match(hInside.detail, /horizontal\.align must be one of left, center, right/);

  const vOutside = plan({ ...base, horizontal: { relativeTo: 'margin', offsetEmu: 10000 }, vertical: { relativeTo: 'page', align: 'outside' } }, 0);
  assert.equal(vOutside.ok, false, JSON.stringify(vOutside));
  assert.match(vOutside.detail, /vertical\.align must be one of top, center, bottom/);
});

// ---- attachFloatingAlign / storedAnchorAligns (the pure reconciliation module) ------------------

// GH #447/#448 kor4: every ANCHOR fixture below now carries a `<pic:pic/>` marker -- these tests
// exercise the IMAGE call site (image.cjs / set_image_position), and attachFloatingAlign/
// storedAnchorAligns now tag each anchor with its own `family` and require the caller's family
// to match before the count check (image-shape-placement-align-xml.cjs's own header; the
// mixed-document regression itself lives in docx-gh447-448-u1-zorder-xml.test.cjs, shared with
// the z-order sibling module).
const ANCHOR = (hAlign, vAlign, hRel = 'margin', vRel = 'page') => {
  const h = hAlign !== null ? `<wp:align>${hAlign}</wp:align>` : '<wp:posOffset>12700</wp:posOffset>';
  const v = vAlign !== null ? `<wp:align>${vAlign}</wp:align>` : '<wp:posOffset>25400</wp:posOffset>';
  return `<wp:anchor><wp:positionH relativeFrom="${hRel}">${h}</wp:positionH><wp:positionV relativeFrom="${vRel}">${v}</wp:positionV><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor>`;
};
const DOC = (...anchors) => `<w:document><w:body><w:p><w:r>${anchors.join('</w:r></w:p><w:p><w:r>')}</w:r></w:p></w:body></w:document>`;

test('storedAnchorAligns: reads top-level wp:anchor align in document order, align-null for an offset-based axis, and the anchor\'s own family', () => {
  const xml = DOC(ANCHOR('right', 'bottom'), ANCHOR(null, 'top'));
  const out = storedAnchorAligns(xml);
  assert.deepEqual(out, [{ hAlign: 'right', vAlign: 'bottom', family: 'image' }, { hAlign: null, vAlign: 'top', family: 'image' }]);
});

test('attachFloatingAlign: reproduces the kor3 LIVE finding -- stored "top" overrides a live "outside", offset fields untouched', () => {
  const xml = DOC(ANCHOR(null, 'top', 'column', 'margin'));
  const liveRows = [{ index: 7, hAlign: null, vAlign: 'outside', hRel: 'column', vRel: 'margin', hOffset: 180000, vOffset: null }];
  const rec = attachFloatingAlign(liveRows, xml, null, 'image');
  assert.equal(rec.reconciled, true, JSON.stringify(rec));
  assert.equal(rec.rows[0].vAlign, 'top');
  assert.equal(rec.rows[0].hAlign, null);
  assert.equal(rec.rows[0].hOffset, 180000, 'offset fields are never touched by this reconciliation');
});

test('attachFloatingAlign: a count mismatch leaves every row on its live value, named, never a guess', () => {
  const xml = DOC(ANCHOR('left', 'top'));
  const liveRows = [
    { index: 0, hAlign: 'left', vAlign: 'top', hRel: 'margin', vRel: 'page', hOffset: null, vOffset: null },
    { index: 1, hAlign: 'right', vAlign: 'outside', hRel: 'margin', vRel: 'margin', hOffset: null, vOffset: null },
  ];
  const rec = attachFloatingAlign(liveRows, xml, null, 'image');
  assert.equal(rec.reconciled, false);
  assert.match(rec.reason, /live-document-differs-from-stored-package/);
  assert.deepEqual(rec.rows, liveRows, 'unreconciled -> rows returned byte-identical, never guessed');
});

test('attachFloatingAlign: no document.xml (unavailableReason set) -- same fallback, reason passed through', () => {
  const rec = attachFloatingAlign([{ index: 0, hAlign: 'outside', vAlign: 'top' }], null, 'stored-read-unavailable: no broker package source configured', 'image');
  assert.equal(rec.reconciled, false);
  assert.equal(rec.reason, 'stored-read-unavailable: no broker package source configured');
});

// ---- GH #447/#448 kor4 own regression: a mixed document (image + shape) must reconcile BOTH, independently ----

test('attachFloatingAlign: a MIXED document (one image anchor, one shape anchor) reconciles each family independently -- the kor4 fix for the real product bug', () => {
  const imgAnchor = `<wp:anchor><wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH><wp:positionV relativeFrom="page"><wp:align>top</wp:align></wp:positionV><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:anchor>`;
  const shpAnchor = `<wp:anchor><wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:align>bottom</wp:align></wp:positionV><a:graphic><a:graphicData><wps:wsp/></a:graphicData></a:graphic></wp:anchor>`;
  const xml = DOC(imgAnchor, shpAnchor);
  const imgLive = [{ index: 0, hAlign: null, vAlign: 'outside', hRel: 'margin', vRel: 'page' }];
  const shpLive = [{ index: 0, hAlign: null, vAlign: 'outside', hRel: 'column', vRel: 'paragraph' }];

  // HOTFIX (dev-lead decision): a missing `family` used to silently return
  // reconciled:false (the OLD RED CONTROL this replaces) -- exactly the shape adapter.cjs's own
  // missed 4th-argument call site produced, LOOKING like a normal count mismatch rather than a
  // caller bug. `family` is now REQUIRED and validated first: a missing/unknown value throws,
  // named, instead of degrading silently.
  assert.throws(() => attachFloatingAlign(imgLive, xml, null), /family must be one of image\/shape/, 'a missing family must throw, named, never silently filter to reconciled:false');

  const imgRec = attachFloatingAlign(imgLive, xml, null, 'image');
  assert.equal(imgRec.reconciled, true, JSON.stringify(imgRec));
  assert.equal(imgRec.rows[0].hAlign, 'left');
  assert.equal(imgRec.rows[0].vAlign, 'top');

  const shpRec = attachFloatingAlign(shpLive, xml, null, 'shape');
  assert.equal(shpRec.reconciled, true, JSON.stringify(shpRec));
  assert.equal(shpRec.rows[0].hAlign, 'right');
  assert.equal(shpRec.rows[0].vAlign, 'bottom');
});

// ---- reconciledAlignOf (the image.cjs-side consumer) ---------------------------------------------

test('reconciledAlignOf: overrides hAlign/vAlign from a reconciled enrichment, by row.index, leaves every other field untouched', () => {
  const row = Object.freeze({ index: 3, hAlign: null, vAlign: 'outside', hRel: 'column', vRel: 'margin', hOffset: 180000, vOffset: null, placement: 'floating' });
  const enrichment = { imagePlacementAlign: { reconciled: true, reason: null, count: 1, byIndex: { 3: { hAlign: null, vAlign: 'top' } } } };
  const out = reconciledAlignOf(row, enrichment);
  assert.notEqual(out, row);
  assert.equal(out.vAlign, 'top');
  assert.equal(out.hAlign, null);
  assert.equal(out.hOffset, 180000);
  assert.equal(out.placement, 'floating');
});

test('reconciledAlignOf: no enrichment, unreconciled enrichment, or a different row.index -- returns the SAME row reference, never a guess', () => {
  const row = Object.freeze({ index: 3, hAlign: null, vAlign: 'outside' });
  assert.equal(reconciledAlignOf(row, undefined), row);
  assert.equal(reconciledAlignOf(row, null), row);
  assert.equal(reconciledAlignOf(row, { imagePlacementAlign: { reconciled: false, byIndex: { 3: { hAlign: null, vAlign: 'top' } } } }), row);
  assert.equal(reconciledAlignOf(row, { imagePlacementAlign: { reconciled: true, byIndex: { 9: { hAlign: null, vAlign: 'top' } } } }), row);
});

// ---- classify / verifyPrimitive / wholeTaskChecks, with ctx.enrichment ---------------------------

const FLOATING_BASE = Object.freeze({
  index: 5, part: 'body', alt: null, title: null, placement: 'floating', wrap: 'square',
  widthEmu: 1143000, heightEmu: 914400, behindDoc: false,
  distT: null, distB: null, distL: null, distR: null,
  paragraph: 'kor4 host', paragraphIndex: null,
});
const row = over => Object.freeze({ ...FLOATING_BASE, ...over });
const primaryOf = r => Object.freeze({ document: { images: [r] }, blocks: [] });
const SELECTOR = Object.freeze({ paragraph: 'kor4 host', ordinal: 1 });
const OP = Object.freeze({ id: 's0', intent: 'set_image_position', selector: SELECTOR, hRel: 'column', hAlign: null, hOffsetEmu: 180000, vRel: 'margin', vAlign: 'top', vOffsetEmu: null });

test('classify: the kor3 scenario (live vAlign "outside", stored "top") reads SATISFIED only with the reconciled enrichment -- WITHOUT it, stays APPLY', () => {
  const liveRow = row({ hRel: 'column', hAlign: null, hOffset: 180000, vRel: 'margin', vAlign: 'outside', vOffset: null });

  const withoutEnrichment = classify(primaryOf(liveRow), OP);
  assert.equal(withoutEnrichment.state, 'APPLY', JSON.stringify(withoutEnrichment));

  const enrichment = { imagePlacementAlign: { reconciled: true, reason: null, count: 1, byIndex: { 5: { hAlign: null, vAlign: 'top' } } } };
  const withEnrichment = classify(primaryOf(liveRow), OP, { enrichment });
  assert.equal(withEnrichment.state, 'SATISFIED', JSON.stringify(withEnrichment));
  assert.equal(withEnrichment.evidence.vAlign, 'top');
});

test('verifyPrimitive (kor10): matches on the AFTER-side live row directly -- a DISAGREEING after.enrichment is never used for ok, only surfaced as evidence', () => {
  const beforeRow = row({ hRel: 'page', hAlign: null, hOffset: 70000, vRel: 'paragraph', vAlign: null, vOffset: 70000 });
  // GH #440 U2 kor9: docx-images-read.cjs now maps a live 'outside' vertical align to 'top' at
  // the row itself (the kor7 discriminator this test used to exercise through a raw 'outside'
  // row is removed) -- a row reaching verifyPrimitive never carries the raw 'outside' value
  // anymore, so the live-read row here is already 'top', matching directly.
  const liveAfterRow = row({ hRel: 'column', hAlign: null, hOffset: 180000, vRel: 'margin', vAlign: 'top', vOffset: null });
  // GH #440 U2 kor10: the kor9 LIVE run found `after.enrichment` carries a package read taken
  // BEFORE this op's own write landed -- for a genuinely-seeded 'outside' + requested 'top', it
  // substituted the stale stored 'outside' back over the already-correct live 'top', turning a
  // correct write's receipt into ok:false. This enrichment DISAGREES with the live row on
  // purpose, to prove it no longer decides `ok`.
  const staleEnrichment = { imagePlacementAlign: { reconciled: true, reason: null, count: 1, byIndex: { 5: { hAlign: null, vAlign: 'outside' } } } };

  const withoutEnrichment = verifyPrimitive(OP, { primary: primaryOf(beforeRow) }, { primary: primaryOf(liveAfterRow) });
  assert.equal(withoutEnrichment.ok, true, JSON.stringify(withoutEnrichment));
  assert.equal(withoutEnrichment.evidence.liveAlias, undefined, 'the alias field no longer exists -- the read-layer mapping makes the match direct');
  assert.equal(withoutEnrichment.evidence.afterEnrichmentVAlign, 'top', 'no enrichment present -- reconciledAlignOf returns the row unchanged, so this equals the live vAlign');

  const withStaleEnrichment = verifyPrimitive(OP, { primary: primaryOf(beforeRow) }, { primary: primaryOf(liveAfterRow), enrichment: staleEnrichment });
  assert.equal(withStaleEnrichment.ok, true, JSON.stringify(withStaleEnrichment), 'the disagreeing enrichment must NOT flip a correct live match to false');
  assert.equal(withStaleEnrichment.evidence.vAlign, 'top', 'the evidence vAlign is the LIVE row, not the enrichment');
  assert.equal(withStaleEnrichment.evidence.afterEnrichmentVAlign, 'outside', 'the stale value is still named in evidence, for diagnosis -- never used for ok');
});

test('wholeTaskChecks (kor10): matches on the live row directly -- a disagreeing finalObservation.enrichment does not flip the result', () => {
  const liveAfterRow = row({ hRel: 'column', hAlign: null, hOffset: 180000, vRel: 'margin', vAlign: 'top', vOffset: null });
  const staleEnrichment = { imagePlacementAlign: { reconciled: true, reason: null, count: 1, byIndex: { 5: { hAlign: null, vAlign: 'bottom' } } } };
  const checks = wholeTaskChecks(OP, { primary: primaryOf(liveAfterRow), enrichment: staleEnrichment });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true, JSON.stringify(checks), 'the live row already matches the request -- the disagreeing enrichment is ignored');
});

test('RED CONTROL: a genuinely wrong stored align is never masked as SATISFIED by the reconciliation', () => {
  const liveRow = row({ hRel: 'column', hAlign: null, hOffset: 180000, vRel: 'margin', vAlign: 'outside', vOffset: null });
  // the stored package says the image actually landed at 'bottom', not the requested 'top'
  const enrichment = { imagePlacementAlign: { reconciled: true, reason: null, count: 1, byIndex: { 5: { hAlign: null, vAlign: 'bottom' } } } };
  const c = classify(primaryOf(liveRow), OP, { enrichment });
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});
