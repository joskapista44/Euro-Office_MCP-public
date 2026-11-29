'use strict';

/**
 * GH #444 U2: pure helpers over the STORED word/document.xml facts of a LINE / straight CONNECTOR -- its endpoints and its attachment topology (wps:cNvCnPr > a:stCxn / a:endCxn). The engine does not see
 * the attachment (GH #444 U1 LIVE: no connect name on the Api or the shape, no cxn data in ToJSON) and drops it when it saves, so the STORED package is the only source.
 *
 * ENDPOINTS: begin = the corner the flips select (no flip: top-left; flipH: the right edge; flipV: the bottom edge), end = the opposite corner; both rotated about the box centre by the stored a:xfrm rot
 * (60000ths of a degree, clockwise), then placed at the frame origin (wp:anchor positionH / positionV posOffset, plus the xfrm off). An INLINE shape has no frame origin and an align-positioned one has no
 * numeric offset: a NAMED gap, never an invented origin.
 * CONNECTION: each stored id is resolved against EVERY stored shape through the drawing-level wp:docPr id and the shape-level wps:cNvPr id -- docPr | cNvPr | docPr+cNvPr (the same shape) | AMBIGUOUS
 * (two different shapes own it) | DANGLING (none) -- and reported with the INDEX and TEXT of the target; nothing is guessed.
 */

const LINE_PRESETS = Object.freeze(['line', 'straightConnector1']);
const isLinePreset = prst => LINE_PRESETS.includes(prst);
const roundPt = p => ({ xEmu: Math.round(p.x), yEmu: Math.round(p.y) });

/** geom { anchorKind: 'inline' | 'anchor', posH, posV ({ relativeFrom, align, posOffset }), off { x, y }, ext { cx, cy }, flipH, flipV, rot } -> { endpoints } | { gap } */
function endpointsOf(geom) {
  if (!geom || !geom.ext || geom.ext.cx === null || geom.ext.cx === undefined || geom.ext.cy === null || geom.ext.cy === undefined) return { gap: 'extent-unreadable' };
  const w = geom.ext.cx; const h = geom.ext.cy; const fh = geom.flipH === true; const fv = geom.flipV === true;
  let b = { x: fh ? w : 0, y: fv ? h : 0 }; let e = { x: fh ? 0 : w, y: fv ? 0 : h };
  const rot = typeof geom.rot === 'number' ? geom.rot : 0;
  if (rot % 21600000 !== 0) {
    const rad = (rot / 60000) * Math.PI / 180; const cx = w / 2; const cy = h / 2;
    const rt = p => ({ x: cx + (p.x - cx) * Math.cos(rad) - (p.y - cy) * Math.sin(rad), y: cy + (p.x - cx) * Math.sin(rad) + (p.y - cy) * Math.cos(rad) });
    b = rt(b); e = rt(e);
  }
  if (geom.anchorKind === 'inline') return { gap: 'inline-no-frame-origin' };
  const okAxis = p => !!p && p.align === null && typeof p.posOffset === 'number' && typeof p.relativeFrom === 'string';
  if (geom.anchorKind !== 'anchor' || !okAxis(geom.posH) || !okAxis(geom.posV)) return { gap: 'position-by-align-or-unreadable' };
  const ox = geom.posH.posOffset + (geom.off && geom.off.x ? geom.off.x : 0); const oy = geom.posV.posOffset + (geom.off && geom.off.y ? geom.off.y : 0);
  return { endpoints: { begin: roundPt({ x: ox + b.x, y: oy + b.y }), end: roundPt({ x: ox + e.x, y: oy + e.y }), frame: { h: geom.posH.relativeFrom, v: geom.posV.relativeFrom } } };
}

/** a stored connection id -> which stored shapes own it (boxes[i].ids { docPrId, cNvPrId }) */
function resolveId(boxes, id) {
  if (id === null || id === undefined) return { resolution: 'NO-ID', targetIndex: null };
  const byDocPr = boxes.map((b, i) => (b.ids && b.ids.docPrId === id ? i : -1)).filter(i => i >= 0);
  const byCnv = boxes.map((b, i) => (b.ids && b.ids.cNvPrId === id ? i : -1)).filter(i => i >= 0);
  if (!byDocPr.length && !byCnv.length) return { resolution: 'DANGLING', targetIndex: null };
  if (byDocPr.length === 1 && !byCnv.length) return { resolution: 'docPr', targetIndex: byDocPr[0] };
  if (byCnv.length === 1 && !byDocPr.length) return { resolution: 'cNvPr', targetIndex: byCnv[0] };
  if (byDocPr.length === 1 && byCnv.length === 1 && byDocPr[0] === byCnv[0]) return { resolution: 'docPr+cNvPr', targetIndex: byDocPr[0] };
  return { resolution: 'AMBIGUOUS', targetIndex: null, candidates: [...new Set([...byDocPr, ...byCnv])].sort((a, b) => a - b) };
}

/** the connection of boxes[i]: { kind, start, end, dangling[] } -- kind by what is STORED (both | one | none), each end with its idx + the resolved target; dangling lists the ends whose id owns no shape */
function connectionOf(boxes, i) {
  const cxn = boxes[i] && boxes[i].cxn ? boxes[i].cxn : { st: null, end: null };
  const side = (c, name, dangling) => {
    if (!c) return null;
    const r = resolveId(boxes, c.id);
    if (r.resolution === 'DANGLING') dangling.push({ end: name, id: c.id });
    const target = r.targetIndex !== null && boxes[r.targetIndex] ? boxes[r.targetIndex] : null;
    const out = { idx: c.idx, targetIndex: r.targetIndex, targetText: target && target.hasTextBox && target.paragraphs && target.paragraphs.length ? target.paragraphs[0] : null, resolution: r.resolution };
    if (r.candidates) out.candidates = r.candidates;
    return out;
  };
  const dangling = [];
  const start = side(cxn.st, 'start', dangling); const end = side(cxn.end, 'end', dangling);
  return { kind: start && end ? 'ATTACHED-BOTH' : (start || end ? 'HALF-ATTACHED' : 'DETACHED'), start, end, dangling };
}

module.exports = { LINE_PRESETS, isLinePreset, endpointsOf, resolveId, connectionOf };
