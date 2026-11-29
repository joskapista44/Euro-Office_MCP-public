'use strict';

/**
 * GH #448 U1b (design: docs/GH448-U0-OVERLAP-MAP-DESIGN-20261125.md section 3, measured by the GH #448 U0b capture of 2026-11-25 on the real DS render): the PURE core of the rendered OVERLAP MAP of `docx_rendered_objects` -- which paired drawing covers which on a page, how much, and whether the RENDERED paint order
 * agrees with the STORED stacking. Arrays come in, plain objects go out; nothing is read from disk or the network.
 *
 * WHAT THE CAPTURE MEASURED (and this code stands on): the rendered paint order is the `order` of the matched image / path (ONE sequence per page across images and paths); the stored stacking rule is `behindDoc` layer FIRST (a behind-text object is below), `relativeHeight` inside a layer, and the DOCUMENT ORDER does not matter
 * (three rectangles written 2, 1, 3 painted 1, 2, 3; a behindDoc shape with the LARGER relativeHeight painted under the picture). Two SAME-SIZE shapes cannot be told apart by the size pairing: they stay AMBIGUOUS and are NAMED here, never guessed.
 *
 * Reported per overlapping pair: the intersection box and its area (pt^2), the share of each member's own area it covers, the object painted LATER by the render (`renderedTop`, 'a' | 'b' | null) and the one the stored stacking puts on top (`storedTop`), and `agreement` -- true / false when both are known, null (+ `agreementReason`) otherwise.
 * A comparison of two readings, never a verdict on which is right. The geometry is the RENDERED INK BOX of THIS engine: a rotated / diagonal / hollow shape's box overstates its cover (named in the limits); text cover is NOT measured.
 */

const r2 = v => Math.round(v * 100) / 100;
const r6 = v => Math.round(v * 1e6) / 1e6;
const UNSCANNED = 1000000; // an `order` >= this is the placeholder of a pattern-painted <rect> that the SVG scan does not number: it is NOT comparable with a scanned element's order
const INHERITED_FLAGS = ['ORDER_ONLY', 'SAME_SIZE_CANDIDATES', 'SIZE_MISMATCH', 'BY_ELIMINATION', 'ANCHOR_OFFSET', 'PICTURE_IN_TABLE_CELL'];
const area = b => Math.max(0, b[2] - b[0]) * Math.max(0, b[3] - b[1]);
const isBox = b => Array.isArray(b) && b.length === 4 && b.every(Number.isFinite);
function intersect(a, b) {
  const box = [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])];
  return box[2] - box[0] > 0 && box[3] - box[1] > 0 ? box : null;
}
const keyOf = o => `${o.ref.element}:${o.ref.docPr}:${o.ref.memberIndex === undefined ? -1 : o.ref.memberIndex}`;
const cmpKey = (a, b) => a.ref.element - b.ref.element || a.ref.docPr - b.ref.docPr || (a.ref.memberIndex === undefined ? -1 : a.ref.memberIndex) - (b.ref.memberIndex === undefined ? -1 : b.ref.memberIndex);

/** the comparable objects of the answer + the NAMED ones that are left out: pictures and drawings (a group is compared MEMBER BY MEMBER when every member is paired) -> { objects, notCompared } */
function objectsOf(pictures, drawings) {
  const objects = []; const notCompared = [];
  const why = (rec, fallback) => ((rec.flags || []).includes('AMBIGUOUS_CANDIDATES') || rec.status === 'AMBIGUOUS' ? 'AMBIGUOUS_CANDIDATES' : (rec.flags || []).includes('NOT_RENDERED') ? 'NOT_RENDERED' : fallback);
  const stored = rec => ({ relativeHeight: Number.isFinite(rec.relativeHeight) ? rec.relativeHeight : null, behindDoc: typeof rec.behindDoc === 'boolean' ? rec.behindDoc : null });
  const flagsOf = rec => (rec.flags || []).filter(f => INHERITED_FLAGS.includes(f));
  for (const p of pictures || []) {
    if (p.status === 'PAIRED' && isBox(p.bboxPt) && Number.isInteger(p.page)) objects.push({ ref: { element: p.element, docPr: p.docPr, kind: 'picture', placement: p.placement || null }, page: p.page, box: p.bboxPt, paintOrder: typeof p.paintOrder === 'number' ? p.paintOrder : null, stored: stored(p), flags: flagsOf(p), group: null });
    else notCompared.push({ element: p.element, docPr: p.docPr, kind: 'picture', status: p.status, why: why(p, `STATUS_${p.status}`) });
  }
  for (const d of drawings || []) {
    if (d.kind === 'group') {
      const kids = Array.isArray(d.children) ? d.children : [];
      const allPaired = d.status === 'PAIRED' && kids.length > 0 && kids.every(c => c && c.status === 'PAIRED' && isBox(c.bboxPt) && Number.isInteger(c.page));
      if (!allPaired) { notCompared.push({ element: d.element, docPr: d.docPr, kind: 'group', status: d.status, why: d.status === 'AMBIGUOUS' ? 'AMBIGUOUS_CANDIDATES' : 'NOT_COMPARABLE:GROUP_MEMBERS_NOT_PAIRED' }); continue; }
      kids.forEach((c, i) => objects.push({ ref: { element: d.element, docPr: d.docPr, kind: 'group-member', placement: d.placement || null, memberIndex: i }, page: c.page, box: c.bboxPt, paintOrder: typeof c.paintOrder === 'number' ? c.paintOrder : null, stored: stored(d), flags: ['GROUP_MEMBER_LEVEL'], group: `${d.element}:${d.docPr}` }));
      continue;
    }
    if (d.status === 'PAIRED' && isBox(d.bboxPt) && Number.isInteger(d.page)) objects.push({ ref: { element: d.element, docPr: d.docPr, kind: d.kind, placement: d.placement || null }, page: d.page, box: d.bboxPt, paintOrder: typeof d.paintOrder === 'number' ? d.paintOrder : null, stored: stored(d), flags: flagsOf(d), group: null });
    else notCompared.push({ element: d.element, docPr: d.docPr, kind: d.kind, status: d.status, why: why(d, `STATUS_${d.status}`) });
  }
  return { objects, notCompared };
}

/** which of two the RENDER paints later: { top: 'a' | 'b' | null, reason? } -- a missing order, equal orders, or an unscanned-rect placeholder against a scanned order is NAMED */
function renderedTop(a, b) {
  if (a.paintOrder === null || b.paintOrder === null) return { top: null, reason: 'PAINT_ORDER_MISSING' };
  if ((a.paintOrder >= UNSCANNED) !== (b.paintOrder >= UNSCANNED)) return { top: null, reason: 'PAINT_ORDER_NOT_COMPARABLE_UNSCANNED_RECT' };
  if (a.paintOrder === b.paintOrder) return { top: null, reason: 'PAINT_ORDER_EQUAL' };
  return { top: a.paintOrder > b.paintOrder ? 'a' : 'b' };
}
/** which of two the STORED stacking puts on top: the behindDoc layer first, relativeHeight inside a layer; an inline object / a missing value / equal values is NAMED */
function storedTop(a, b) {
  const sa = a.stored; const sb = b.stored;
  if (a.ref.placement === 'inline' || b.ref.placement === 'inline') return { top: null, reason: 'INLINE_MEMBER_HAS_NO_STORED_STACKING' };
  if (sa.relativeHeight === null || sb.relativeHeight === null || sa.behindDoc === null || sb.behindDoc === null) return { top: null, reason: 'STORED_STACKING_NOT_READ' };
  if (sa.behindDoc !== sb.behindDoc) return { top: sa.behindDoc ? 'b' : 'a' };
  if (sa.relativeHeight === sb.relativeHeight) return { top: null, reason: 'EQUAL_RELATIVE_HEIGHT' };
  return { top: sa.relativeHeight > sb.relativeHeight ? 'a' : 'b' };
}

/**
 * overlapMap({ pictures, drawings, thresholds: { minOverlapPt2, maxObjectsPerPage } }) -> { overlaps, notCompared, truncated }
 * `overlaps` is ordered by page, then by the stable key (element, docPr, member) of `a` then `b` -- never by paint order, so the SAME document gives the SAME list. A page with more objects than `maxObjectsPerPage` compares the first N (by the stable key) and is named in `truncated`.
 */
function overlapMap({ pictures, drawings, thresholds }) {
  const th = { minOverlapPt2: 1, maxObjectsPerPage: 200, ...(thresholds || {}) };
  const { objects, notCompared } = objectsOf(pictures, drawings);
  const overlaps = []; const truncated = [];
  const pages = [...new Set(objects.map(o => o.page))].sort((x, y) => x - y);
  for (const page of pages) {
    const all = objects.filter(o => o.page === page).sort(cmpKey); const on = all.slice(0, th.maxObjectsPerPage);
    if (all.length > on.length) truncated.push({ page, compared: on.length, total: all.length });
    for (let i = 0; i < on.length; i += 1) for (let j = i + 1; j < on.length; j += 1) {
      const a = on[i]; const b = on[j]; if (a.group !== null && a.group === b.group) continue;
      const ix = intersect(a.box, b.box); if (!ix) continue; const areaPt2 = r6(area(ix)); if (areaPt2 < th.minOverlapPt2) continue;
      const rt = renderedTop(a, b); const st = storedTop(a, b);
      const rec = { page, kind: [a.ref.kind, b.ref.kind].sort().join('-'), a: { ...a.ref, ...a.stored, paintOrder: a.paintOrder }, b: { ...b.ref, ...b.stored, paintOrder: b.paintOrder }, intersectionPt: ix.map(r2), areaPt2, shareOfA: r6(areaPt2 / area(a.box)), shareOfB: r6(areaPt2 / area(b.box)), renderedTop: rt.top, storedTop: st.top, agreement: rt.top !== null && st.top !== null ? rt.top === st.top : null };
      if (rec.agreement === null) rec.agreementReason = rt.top === null ? rt.reason : st.reason;
      const flags = [...new Set([...a.flags, ...b.flags, ...(a.ref.placement === 'inline' || b.ref.placement === 'inline' ? ['INLINE_MEMBER'] : [])])]; if (flags.length) rec.flags = flags;
      overlaps.push(rec);
    }
  }
  return { overlaps, notCompared, truncated };
}

module.exports = { overlapMap, objectsOf, renderedTop, storedTop, intersect, UNSCANNED };
