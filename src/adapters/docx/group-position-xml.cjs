'use strict';

/**
 * GH #466 U1-G4: the STORED side of set_group_position. A drawing GROUP is a w:drawing whose graphic data carries a <wpg:wgp>; floating, it is a <wp:anchor> with the same extent / wrap / positionH / positionV every anchored drawing has.
 * The live observation carries NO row for a group (a group is structurally absent from GetAllImages / GetAllShapes, GH #446), so the SAVED package is the only proof, judged on the document-order list of EVERY w:drawing before and
 * after the write (chart-position-xml.cjs storedChartDrawings, the SAME reader): the target group -- found by its position in that list, resolved from the BEFORE package by the stored chain walk (chart-chain-xml.cjs) --
 * holds the requested wrap / position / size, every OTHER drawing and every body text is unchanged by VALUE, the drawing count did not move.
 *
 * The group frame and its MEMBERS are separate facts: SetSize changes the frame's extent; whether the member shapes scale with it (their own child extents) is RECORDED in `stored.memberExtents`, never judged here --
 * the render, not the XML, says whether the members look proportional (GH #466 U1-G4 LIVE finding G1). Pure, no I/O.
 */

const { storedChartDrawings, holdsRequest } = require('./chart-position-xml.cjs');

const SIZE_TOLERANCE_EMU = 1;
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);

/** every a:ext of one <w:drawing> beyond the first (the first is the group's own frame): [[cx, cy], ...] -- evidence only */
function memberExtentsOf(drawingXml) {
  return [...String(drawingXml).matchAll(/<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/g)].slice(1).map(m => [Number(m[1]), Number(m[2])]);
}
/**
 * the group's OWN frame transform, from its first <wpg:grpSpPr><a:xfrm>: { off, ext, chOff, chExt } (each [x, y] | null). The members live in the CHILD coordinate system: their displayed size is member-extent * (ext / chExt) --
 * so whether a resize scales the members is decided by what happens to chExt, and the verify RECORDS it (stored.xfrm / xfrmBefore / childScale), never judges it.
 */
function frameOf(drawingXml) {
  const g = /<wpg:grpSpPr\b[\s\S]*?<\/wpg:grpSpPr>/.exec(String(drawingXml)); if (!g) return null;
  const xf = /<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/.exec(g[0]); if (!xf) return null;
  const pair = (tag, a, b) => { const m = new RegExp(`<a:${tag}\\b[^>]*\\b${a}="(-?\\d+)"[^>]*\\b${b}="(-?\\d+)"`).exec(xf[1]); return m ? [Number(m[1]), Number(m[2])] : null; };
  return { off: pair('off', 'x', 'y'), ext: pair('ext', 'cx', 'cy'), chOff: pair('chOff', 'x', 'y'), chExt: pair('chExt', 'cx', 'cy') };
}
/** ext / chExt per axis (the members' display scale), or null when either is missing / zero */
const childScaleOf = f => (f && f.ext && f.chExt && f.chExt[0] > 0 && f.chExt[1] > 0 ? [f.ext[0] / f.chExt[0], f.ext[1] / f.chExt[1]] : null);

/** storedChartDrawings + each group drawing's memberExtents and frame */
function storedGroupDrawings(documentXml) {
  const base = storedChartDrawings(documentXml);
  const raw = [...String(documentXml || '').matchAll(/<w:drawing\b[\s\S]*?<\/w:drawing>/g)].map(m => m[0]);
  return { ...base, drawings: base.drawings.map((d, i) => (d.group ? { ...d, memberExtents: memberExtentsOf(raw[i] || ''), xfrm: frameOf(raw[i] || '') } : d)) };
}

const sizeHolds = (d, size) => !!d.extent && Math.abs(d.extent[0] - size.widthEmu) <= SIZE_TOLERANCE_EMU && Math.abs(d.extent[1] - size.heightEmu) <= SIZE_TOLERANCE_EMU;

/**
 * VERIFIED | MISMATCH | NOT_MEASURED. `req` = { wrap?, horizontal?, vertical?, size?: { widthEmu, heightEmu } }, `drawingIndex` = the target group's position among all drawings (from the BEFORE package). `stored` = the target as the saved
 * package holds it: { wrap, horizontal, vertical, extent, memberExtents } (+ memberExtentsBefore).
 */
function storedGroupPositionVerify(req, drawingIndex, before, after) {
  const ok = x => x && Array.isArray(x.drawings) && Array.isArray(x.texts);
  if (!ok(before) || !ok(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-drawings-unreadable', stored: null };
  if (!Number.isInteger(drawingIndex) || !before.drawings[drawingIndex]) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'target-drawing-index-unknown', stored: null };
  if (!before.drawings[drawingIndex].group) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'target-is-not-a-group-in-the-before-package', stored: null };
  if (after.drawings.length !== before.drawings.length) return { status: 'MISMATCH', mismatches: [{ part: 'drawing-count', want: before.drawings.length, have: after.drawings.length }], failureReason: null, stored: null };
  const mismatches = [];
  const t = after.drawings[drawingIndex]; const t0 = before.drawings[drawingIndex];
  if (!t.group) mismatches.push({ part: 'target-is-still-a-group', want: true, have: false });
  for (const diff of holdsRequest(t, { wrap: req.wrap, horizontal: req.horizontal, vertical: req.vertical })) mismatches.push({ part: 'target', want: 'the requested wrap / position', have: diff });
  if (req.size !== undefined && !sizeHolds(t, req.size)) mismatches.push({ part: 'target-size', want: [req.size.widthEmu, req.size.heightEmu], have: t.extent });
  if (req.size === undefined && !same(t.extent, t0.extent)) mismatches.push({ part: 'target-extent-changed-unrequested', want: t0.extent, have: t.extent });
  if (req.wrap === undefined && t.wrap !== t0.wrap) mismatches.push({ part: 'target-wrap-changed-unrequested', want: t0.wrap, have: t.wrap });
  after.drawings.forEach((d, i) => { if (i !== drawingIndex && !same(d, before.drawings[i])) mismatches.push({ part: `drawing[${i}] (must not change)`, want: before.drawings[i], have: d }); });
  if (!same(before.texts, after.texts)) mismatches.push({ part: 'body-text', want: 'unchanged', have: 'changed' });
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: { wrap: t.wrap, horizontal: t.h, vertical: t.v, extent: t.extent, memberExtents: t.memberExtents || [], memberExtentsBefore: t0.memberExtents || [], xfrm: t.xfrm || null, xfrmBefore: t0.xfrm || null, childScale: childScaleOf(t.xfrm), childScaleBefore: childScaleOf(t0.xfrm) } };
}

module.exports = { storedGroupDrawings, storedGroupPositionVerify, memberExtentsOf, frameOf, childScaleOf, SIZE_TOLERANCE_EMU };
