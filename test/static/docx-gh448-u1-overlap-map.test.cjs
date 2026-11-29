'use strict';

// GH #448 U1a + U1b (offline): the RENDERED overlap map of `docx_rendered_objects` -- `paintOrder` and the stored `relativeHeight` / `behindDoc` on the picture / drawing records, `overlaps` (area, shares, renderedTop, storedTop, agreement), the NAMED left-outs, the thresholds and the limits. Fed with the REAL capture of the GH #448
// U0b run (test/fixtures/gh448-u1/<doc>/: the saved document.xml + rels, the real DS render's words and the paint list -- images and paths with their paint `order` -- of seven generated documents). Every expected AREA is derived HERE from the raw paint boxes (a local intersection), every expected TOP from the raw paint
// orders and the stored attributes in document.xml -- never from the code under test. The measured rule the code encodes (GH #448 U0b, prod): the behindDoc layer decides first, relativeHeight inside a layer, the document order does not matter.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { bodyOf, readFurniture } = require('../../src/server/docx-body-structure.cjs');
const { docxTablesOf } = require('../../src/server/docx-table-structure.cjs');
const { pairRendered, resolveThresholds } = require('../../src/server/docx-rendered-objects.cjs');
const { assemble, validateRequest } = require('../../src/server/docx-rendered-objects-tool.cjs');
const O = require('../../src/server/docx-overlap-map.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const FX = path.join(__dirname, '..', 'fixtures', 'gh448-u1');
const rd = (k, f) => fs.readFileSync(path.join(FX, k, f), 'utf8');
function pkgOf(k, edit = x => x) {
  const parts = { '[Content_Types].xml': 'x', '_rels/.rels': 'x' };
  for (const n of rd(k, 'parts.txt').split('\n').filter(Boolean)) parts[n] = rd(k, `part-${n.replace(/\//g, '__')}`);
  return zipParts(edit(parts));
}
const paint = k => JSON.parse(rd(k, 'paint.json')).pages;
const pagesOf = k => { const w = JSON.parse(rd(k, 'words.json')).pages; return paint(k).map((p, i) => ({ page: p.page, words: (w[i] || { words: [] }).words, images: p.elements.filter(e => e.type === 'image').map(e => ({ bboxPt: e.bboxPt, order: e.order })), paths: p.elements.filter(e => e.type === 'path').map(e => ({ bboxPt: e.bboxPt, shape: e.shape, closed: e.closed, order: e.order })) })); };
const run = (k, edit) => { const pkg = pkgOf(k, edit); return pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages: pagesOf(k) }); };
/** the independent oracle: the intersection area of two raw paint boxes */
const areaOf = (a, b) => { const w = Math.min(a[2], b[2]) - Math.max(a[0], b[0]); const h = Math.min(a[3], b[3]) - Math.max(a[1], b[1]); return w > 0 && h > 0 ? Math.round(w * h * 1e6) / 1e6 : 0; };
const boxByOrder = (k, order) => paint(k)[0].elements.find(e => e.order === order).bboxPt;
const byDocPr = r => Object.fromEntries([...r.pictures, ...r.drawings].map(o => [o.docPr, o]));

test('U1a: the records carry the rendered paintOrder AND the stored stacking (D3: document order B, A, C; relativeHeight 2, 1, 3 -> paint order 1, 0, 2)', () => {
  const o = byDocPr(run('ov_three_layers')); const RH = 251658240;
  assert.deepEqual([o[1].relativeHeight - RH, o[2].relativeHeight - RH, o[3].relativeHeight - RH], [1, 2, 3]); assert.deepEqual([o[1].behindDoc, o[2].behindDoc, o[3].behindDoc], [false, false, false]);
  assert.deepEqual([o[1].paintOrder, o[2].paintOrder, o[3].paintOrder], [0, 1, 2]); // A, B, C painted in relativeHeight order although the document lists B first
  const els = run('ov_three_layers').drawings.map(d => d.docPr); assert.deepEqual(els, [2, 1, 3]);
});

test('D1 two pictures: ONE overlap, the area of the raw boxes (10 000 pt^2), shareOf 1/3 each, rendered top = stored top = B, agreement true; the pairing-by-order flags are inherited', () => {
  const r = run('ov_two_images'); assert.equal(r.overlaps.length, 1); const ov = r.overlaps[0];
  assert.equal(ov.areaPt2, areaOf(boxByOrder('ov_two_images', 0), boxByOrder('ov_two_images', 1))); assert.equal(ov.areaPt2, 10000); assert.ok(Math.abs(ov.shareOfA - 1 / 3) < 1e-5 && Math.abs(ov.shareOfB - 1 / 3) < 1e-5);
  assert.deepEqual([ov.renderedTop, ov.storedTop, ov.agreement], ['b', 'b', true]); assert.deepEqual(ov.flags, ['ORDER_ONLY', 'SAME_SIZE_CANDIDATES']); assert.equal(ov.kind, 'picture-picture');
});

test('D2 the LAYER decides: a behindDoc rectangle with the LARGER relativeHeight is painted UNDER the picture -> both tops are the picture, agreement true (a relativeHeight-only rule would say the rectangle)', () => {
  const r = run('ov_image_shape_behind'); const o = byDocPr(r); assert.equal(r.overlaps.length, 1); const ov = r.overlaps[0];
  assert.ok(o[2].relativeHeight > o[1].relativeHeight && o[2].behindDoc === true && o[1].behindDoc === false);
  assert.equal(ov.areaPt2, areaOf(o[1].bboxPt, o[2].bboxPt)); assert.equal(ov.areaPt2, 15000); assert.equal(ov.a.docPr, 1); assert.deepEqual([ov.renderedTop, ov.storedTop, ov.agreement], ['a', 'a', true]);
});

test('D3 three layers: three overlaps (the raw-box areas 18 000 / 9 000 / 13 000), every renderedTop equals the storedTop and equals the one with the larger relativeHeight -- the DOCUMENT order does not matter', () => {
  const r = run('ov_three_layers'); const o = byDocPr(r); assert.equal(r.overlaps.length, 3);
  for (const ov of r.overlaps) { const A = o[ov.a.docPr]; const B = o[ov.b.docPr]; assert.equal(ov.areaPt2, areaOf(A.bboxPt, B.bboxPt)); const larger = A.relativeHeight > B.relativeHeight ? 'a' : 'b'; assert.deepEqual([ov.renderedTop, ov.storedTop, ov.agreement], [larger, larger, true]); }
  assert.deepEqual(r.overlaps.map(x => x.areaPt2).sort((p, q) => p - q), [9000, 13000, 18000]);
});

test('NEGATIVE: a deliberately SWAPPED relativeHeight (A and C exchanged in the stored package, the render untouched) -> the stored top flips, agreement is FALSE on exactly the pairs of A and C (A-C and B-A / B-C by their new order)', () => {
  const swap = p => ({ ...p, 'word/document.xml': p['word/document.xml'].replace('relativeHeight="251658241"', 'relativeHeight="@@"').replace('relativeHeight="251658243"', 'relativeHeight="251658241"').replace('relativeHeight="@@"', 'relativeHeight="251658243"') });
  const r = run('ov_three_layers', swap); const o = byDocPr(r); assert.equal(o[1].relativeHeight, 251658243); assert.equal(o[3].relativeHeight, 251658241);
  const ac = r.overlaps.find(x => [x.a.docPr, x.b.docPr].sort().join() === '1,3'); assert.equal(ac.agreement, false); assert.notEqual(ac.renderedTop, ac.storedTop);
  const bc = r.overlaps.find(x => [x.a.docPr, x.b.docPr].sort().join() === '2,3'); assert.equal(bc.agreement, false); // C is now BELOW B in the stored order, still ABOVE it in the render
});

test('D4 NEGATIVE: the 10 pt gap pair and the 0.45 pt^2 sub-threshold pair give NO overlap (the render itself reports 0 for the latter); nothing is left out', () => {
  const r = run('ov_disjoint'); assert.deepEqual(r.overlaps, []); assert.deepEqual(r.overlapsNotCompared, []);
});

test('D5 inline picture: the pairs with the INLINE member have storedTop null with the NAMED reason and the rendered top from the paint order (inline painted between the behind-text and the in-front rectangle); the two anchored rectangles agree', () => {
  const r = run('ov_inline_anchor'); const o = byDocPr(r); const inl = o[1]; assert.equal(inl.placement, 'inline'); assert.equal(inl.relativeHeight, null);
  const pairOf = (p, q) => r.overlaps.find(x => [x.a.docPr, x.b.docPr].sort().join() === [p, q].sort().join());
  const front = pairOf(1, 2); const behind = pairOf(1, 3); const both = pairOf(2, 3);
  for (const x of [front, behind]) { assert.equal(x.storedTop, null); assert.equal(x.agreement, null); assert.equal(x.agreementReason, 'INLINE_MEMBER_HAS_NO_STORED_STACKING'); assert.deepEqual(x.flags, ['INLINE_MEMBER']); }
  const top = (x, id) => (x.a.docPr === id ? 'a' : 'b'); assert.equal(front.renderedTop, top(front, 2)); assert.equal(behind.renderedTop, top(behind, 1)); // front over inline, inline over behind
  assert.equal(front.areaPt2, areaOf(inl.bboxPt, o[2].bboxPt)); assert.equal(behind.areaPt2, areaOf(inl.bboxPt, o[3].bboxPt));
  assert.deepEqual([both.renderedTop, both.storedTop, both.agreement], [top(both, 2), top(both, 2), true]);
});

test('D6 group: the members are PAIRED and compared member by member -- the picture inside the UNION box but touching no member gives NO overlap (the union-box overstatement is not reported); the group has a paint-order range', () => {
  const r = run('ov_group'); const o = byDocPr(r); assert.deepEqual(r.overlaps, []); assert.equal(o[1].kind, 'group'); assert.equal(o[1].status, 'PAIRED'); assert.ok(typeof o[1].paintOrder.min === 'number' && o[1].paintOrder.max >= o[1].paintOrder.min);
  assert.equal(areaOf(o[1].bboxPt, o[2].bboxPt), 4800); // the union box DOES cover it: that is the number a union-level map would have reported
});

test('D7 NEGATIVE of the pairing: two same-size rectangles stay AMBIGUOUS -> no overlap is reported and both are NAMED AMBIGUOUS_CANDIDATES (never a guessed pair)', () => {
  const r = run('ov_same_size'); assert.deepEqual(r.overlaps, []); assert.deepEqual(r.overlapsNotCompared.map(x => [x.docPr, x.why]), [[1, 'AMBIGUOUS_CANDIDATES'], [2, 'AMBIGUOUS_CANDIDATES']]);
});

// ---- the pure core ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
const P = (docPr, box, o = {}) => ({ element: docPr - 1, docPr, kind: 'shape', placement: 'anchor', status: 'PAIRED', page: 1, bboxPt: box, paintOrder: docPr, relativeHeight: docPr, behindDoc: false, flags: [], ...o });

test('overlapMap thresholds: a 0.45 pt^2 intersection is below the default 1 and listed at 0.1; maxObjectsPerPage truncates BY THE STABLE KEY and NAMES the page', () => {
  const objs = [P(1, [0, 0, 100, 100]), P(2, [99.995, 0, 200, 90])];
  assert.equal(O.overlapMap({ pictures: [], drawings: objs }).overlaps.length, 0); assert.equal(O.overlapMap({ pictures: [], drawings: objs, thresholds: { minOverlapPt2: 0.1 } }).overlaps.length, 1);
  const three = [P(1, [0, 0, 50, 50]), P(2, [10, 10, 60, 60]), P(3, [20, 20, 70, 70])]; const cut = O.overlapMap({ pictures: [], drawings: three, thresholds: { maxObjectsPerPage: 2 } });
  assert.deepEqual(cut.truncated, [{ page: 1, compared: 2, total: 3 }]); assert.equal(cut.overlaps.length, 1); assert.deepEqual([cut.overlaps[0].a.docPr, cut.overlaps[0].b.docPr], [1, 2]);
});

test('renderedTop: the higher order is on top; a missing order, equal orders and an UNSCANNED-rect placeholder against a scanned order are each NAMED, never a guess', () => {
  const o = n => ({ paintOrder: n });
  assert.deepEqual(O.renderedTop(o(1), o(2)), { top: 'b' }); assert.deepEqual(O.renderedTop(o(5), o(2)), { top: 'a' });
  assert.equal(O.renderedTop(o(null), o(2)).reason, 'PAINT_ORDER_MISSING'); assert.equal(O.renderedTop(o(3), o(3)).reason, 'PAINT_ORDER_EQUAL'); assert.equal(O.renderedTop(o(O.UNSCANNED + 1), o(2)).reason, 'PAINT_ORDER_NOT_COMPARABLE_UNSCANNED_RECT'); assert.deepEqual(O.renderedTop(o(O.UNSCANNED + 1), o(O.UNSCANNED + 2)), { top: 'b' });
});

test('storedTop: the behindDoc layer first, relativeHeight inside it; equal values, an inline object and an unread value are NAMED', () => {
  const s = (rh, behind, placement = 'anchor') => ({ ref: { placement }, stored: { relativeHeight: rh, behindDoc: behind } });
  assert.deepEqual(O.storedTop(s(1, true), s(9, false)), { top: 'b' }); assert.deepEqual(O.storedTop(s(9, true), s(1, true)), { top: 'a' }); assert.equal(O.storedTop(s(4, false), s(4, false)).reason, 'EQUAL_RELATIVE_HEIGHT');
  assert.equal(O.storedTop(s(null, null), s(1, false)).reason, 'STORED_STACKING_NOT_READ'); assert.equal(O.storedTop(s(1, false, 'inline'), s(2, false)).reason, 'INLINE_MEMBER_HAS_NO_STORED_STACKING');
});

test('a group is compared MEMBER BY MEMBER when every member is paired: a member that overlaps an outside picture IS reported (kind group-member-picture, GROUP_MEMBER_LEVEL, the group\'s stored stacking); two members of ONE group never pair; an unpaired member names the whole group NOT_COMPARABLE', () => {
  const grp = (kids, o = {}) => ({ element: 0, docPr: 1, kind: 'group', placement: 'anchor', status: 'PAIRED', relativeHeight: 5, behindDoc: false, children: kids, ...o });
  const kid = (box, order) => ({ page: 1, bboxPt: box, paintOrder: order, status: 'PAIRED' }); const pic = { element: 1, docPr: 2, placement: 'anchor', status: 'PAIRED', page: 1, bboxPt: [90, 90, 160, 160], paintOrder: 7, relativeHeight: 8, behindDoc: false, flags: [] };
  const ok = O.overlapMap({ pictures: [pic], drawings: [grp([kid([100, 100, 200, 160], 2), kid([100, 100, 150, 150], 3)])] }); // the two members overlap EACH OTHER too
  assert.equal(ok.overlaps.length, 2); assert.ok(ok.overlaps.every(x => x.kind === 'group-member-picture' && x.flags.includes('GROUP_MEMBER_LEVEL')));
  const bad = O.overlapMap({ pictures: [pic], drawings: [grp([kid([100, 100, 200, 160], 2), null])] }); assert.deepEqual(bad.overlaps, []); assert.deepEqual(bad.notCompared.map(x => x.why).filter(Boolean), ['NOT_COMPARABLE:GROUP_MEMBERS_NOT_PAIRED']);
});

test('the answer: pageIndex carries overlapCount; the thresholds are bounded and echoed; the limits name the box-not-ink and the text-cover gaps; `kinds` without picture / drawing and an `elements` selection narrow the reported overlaps', () => {
  const k = 'ov_three_layers'; const pkg = pkgOf(k); const core = pairRendered({ elements: bodyOf(pkg), furniture: readFurniture(pkg), pages: pagesOf(k) });
  assert.deepEqual(core.pageIndex.map(p => p.overlapCount), [3]);
  assert.equal(resolveThresholds({ minOverlapPt2: 5 }).thresholds.minOverlapPt2, 5); assert.equal(resolveThresholds({ minOverlapPt2: -1 }).ok, false); assert.equal(resolveThresholds({ maxObjectsPerPage: 1 }).ok, false); assert.equal(resolveThresholds().thresholds.minOverlapPt2, 1);
  const inv = paint(k).map(p => ({ status: 'EXTRACTED', frame: { heightPt: 792 }, elements: p.elements.map((e, i) => ({ ...e, id: `p${p.page}-${i}` })) })); const words = JSON.parse(rd(k, 'words.json')).pages;
  const ans = (args, extra = {}) => assemble({ v: validateRequest({ fileId: '7', ...args }), src: { sourceSha256: 'a', pdfSha256: 'b', pageCount: 1 }, body: bodyOf(pkg), furniture: readFurniture(pkg), docxTables: docxTablesOf(pkg) || [], words, inv, tgPages: [{ page: 1, tables: [], textColumns: [] }], engine: {}, ...extra });
  const all = ans({}); assert.equal(all.overlaps.length, 3); assert.ok(all.limits.includes('TEXT_COVER_NOT_MEASURED') && all.limits.includes('OVERLAP_IS_THE_RENDERED_BOX_INTERSECTION_NOT_THE_INK')); assert.equal(all.thresholdsEffective.minOverlapPt2, 1); assert.equal(all.thresholdsEffective.maxObjectsPerPage, 200);
  assert.equal(ans({ kinds: ['paragraph'] }).overlaps.length, 0); assert.equal(ans({ elements: [0] }).overlaps.length, 2); // element 0 (B) is a member of two of the three pairs
});
