'use strict';

/**
 * GH #438 U1 (design: docs/GH438-U0-PDF-CHART-DIAGRAM-DESIGN-20261124.md sections 2-5, 7): the PURE core of `pdf_chart_semantics` -- chart marks (bars, polylines, pie slices, areas, dots, pyramid bands), the value / x axis scale and the READ values, the legend,
 * and flow-diagram nodes / connectors / arrowheads INFERRED from the two landed outputs: the vector elements of `scanPageSvg(svg, { detail: 'geometry' })` (src/server/pdf-graphics-svg.cjs, #436) and the word boxes of `pdftotext -bbox` (`parseBboxXml`, #435), both in the SAME
 * frame (PDF points, top-left, y down, rotation applied). NO process is spawned and nothing is read from disk or the network: arrays come in, plain objects go out.
 *
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)` (U0c measured what these tolerances do on KNOWN synthetic charts, nothing about a real PDF); the thresholds are ALWAYS echoed and overridable within BOUNDS -- never silently.
 * MEASURED facts this code stands on (U0c C1-C11): a value is READ off a linear fit of the tick labels (exact from tick MARKS, 0.47 units off from label CENTRES alone); equally spaced ticks that fit only on a log10 axis are `LOG10`; a bar is a filled rect on a shared bottom
 * edge, its series the fill colour, its name the words right of a same-colour legend swatch; a gridline is a thin pale full-width rule; a pie slice is a filled curve path whose first vertex is the SHARED centre (a donut has none); a dot is a small closed curve; a pyramid is
 * stacked symmetric 4-vertex polygons; a connector's direction comes ONLY from an arrowhead (a filled triangle, or two short strokes meeting at its end); an end touching no node is never snapped to the nearest one; an image chart has a readable scale and NO vector marks.
 * A value is `valueKind: 'READ'` -- read off a fitted scale, never an exact source datum; with no scale it is null (never invented from a pt height).
 */

const crypto = require('node:crypto');

const DEFAULT_THRESHOLDS = Object.freeze({
  clusterPt: 1.5,        // (start) right-aligned labels / collinear rules within this are ONE
  tickMatchPt: 6,        // (start) a tick MARK within this of a label centre is that label's tick
  baselinePt: 1.0,       // (start) bars whose bottom edges are within this share a baseline
  residualPt: 1.0,       // (start) a scale fit with a larger max residual is not LINEAR
  snapPt: 2.5,           // (start) a connector end / vertex within this of an edge, centre or arrowhead touches it
  arrowPt: 14,           // (start) an arrowhead is at most this big; a connector is longer
  swatchPt: 14,          // (start) a legend swatch rect is at most this big
  swatchLinePt: 30,      // (start) a legend line swatch is at most this long
  minBarPt: 1.0,         // (start) a bar is at least this wide
  minTickLabels: 3,      // (start) a scale needs this many right-aligned numeric labels
  dotMaxPt: 12,          // (start) a closed curve up to this size is a dot, a bigger one a slice candidate
  minSeriesPoints: 3,    // (start) a polyline / a scatter needs this many vertices / dots
  minSlices: 2,          // (start) a pie needs this many slices
  minDonutSlices: 3,     // (start) NO_SHARED_VERTEX is raised from this many slice candidates
  rasterMinPt: 100,      // (start) an image at least this big in both directions can be an image chart
  categoryBandPt: 24,    // (start) category labels lie within this below the baseline
  gridPaleMin: 200,      // (start) a rule whose channels are all >= this (0..255) is pale
  colourNearTol: 12,     // (start) series fills within this (max channel difference) may be ONE series drawn in two shades
  pieSumTolPct: 2,       // (start) pie percents sum to 100 within this
  maxMarksPerChart: 5000, // (start)
});
const BOUNDS = Object.freeze({
  clusterPt: [0.1, 10], tickMatchPt: [1, 30], baselinePt: [0.1, 10], residualPt: [0.05, 10], snapPt: [0.1, 10], arrowPt: [4, 50], swatchPt: [2, 50], swatchLinePt: [4, 100], minBarPt: [0.1, 20], minTickLabels: [2, 20],
  dotMaxPt: [2, 50], minSeriesPoints: [2, 100], minSlices: [2, 50], minDonutSlices: [2, 50], rasterMinPt: [20, 1000], categoryBandPt: [4, 100], gridPaleMin: [128, 255], colourNearTol: [0, 128], pieSumTolPct: [0.1, 20], maxMarksPerChart: [10, 100000],
});
const INTEGER_KEYS = new Set(['minTickLabels', 'minSeriesPoints', 'minSlices', 'minDonutSlices', 'maxMarksPerChart']);
/** { ok, thresholds } | { ok:false, reason } -- an unknown key, a non-number or an out-of-bounds value is a refusal (BAD_REQUEST upstream), never clamped */
function resolveThresholds(overrides) {
  const out = { ...DEFAULT_THRESHOLDS };
  if (overrides === undefined || overrides === null) return { ok: true, thresholds: Object.freeze(out) };
  if (typeof overrides !== 'object' || Array.isArray(overrides)) return { ok: false, reason: 'thresholds must be an object' };
  for (const [k, v] of Object.entries(overrides)) {
    if (!Object.prototype.hasOwnProperty.call(BOUNDS, k)) return { ok: false, reason: `thresholds.${k} is not a known threshold` };
    const [lo, hi] = BOUNDS[k];
    if (typeof v !== 'number' || !Number.isFinite(v) || v < lo || v > hi) return { ok: false, reason: `thresholds.${k} must be a number ${lo}..${hi}` };
    if (INTEGER_KEYS.has(k) && !Number.isInteger(v)) return { ok: false, reason: `thresholds.${k} must be an integer` };
    out[k] = v;
  }
  return { ok: true, thresholds: Object.freeze(out) };
}

const r2 = v => Math.round(v * 100) / 100;
const r3 = v => Math.round(v * 1000) / 1000;
const near = (a, b, t) => Math.abs(a - b) <= t;
const rgbKey = c => (c ? c.join(',') : null);
const wordCentre = w => [(w.xMin + w.xMax) / 2, (w.yMin + w.yMax) / 2];
const union = bs => [Math.min(...bs.map(b => b[0])), Math.min(...bs.map(b => b[1])), Math.max(...bs.map(b => b[2])), Math.max(...bs.map(b => b[3]))];
const sizeOf = b => [b[2] - b[0], b[3] - b[1]];
const pointsOf = e => (e.geometry || []).filter(c => c[0] === 'M' || c[0] === 'L').map(c => [c[1], c[2]]);
const endPointsOf = e => { const out = []; for (const c of e.geometry || []) { if (c[0] === 'M' || c[0] === 'L') out.push([c[1], c[2]]); else if (c[0] === 'C') out.push([c[5], c[6]]); } return out; };
const rgbNear = (a, b, tol) => a && b && a.every((v, i) => Math.abs(v - b[i]) <= tol);
const isPale = (rgb, th) => !!rgb && rgb.every(v => v >= th.gridPaleMin);

/** `12`, `-3.5`, `2,5`, `50%`, `-4` (unicode minus too) -> the number, else null */
function numberOf(text) {
  const m = /^([-−]?\d+(?:[.,]\d+)?)%?$/.exec(String(text).trim());
  return m ? Number(m[1].replace('−', '-').replace(',', '.')) : null;
}

// ---- the scale ------------------------------------------------------------------------------------------------------------------------------------------------------------

function regress(xs, ys) {
  const n = xs.length; const mx = xs.reduce((a, b) => a + b, 0) / n; const my = ys.reduce((a, b) => a + b, 0) / n;
  const sxx = xs.reduce((a, x) => a + (x - mx) * (x - mx), 0); const sxy = xs.reduce((a, x, i) => a + (x - mx) * (ys[i] - my), 0);
  const slope = sxx ? sxy / sxx : 0; const intercept = my - slope * mx;
  return { slope, intercept, maxResidual: Math.max(...xs.map((x, i) => Math.abs(slope * x + intercept - ys[i]))) };
}

/**
 * the value axis scale (axis 'y': right-aligned numeric labels, horizontal tick marks) or the x scale (axis 'x': numeric labels sharing a baseline, vertical tick marks) from the numeric words: the largest aligned set, >= minTickLabels.
 * `ticks` = [{ pt }] tick-mark positions along the axis. -> { ok:true, axis, n, kind: 'LINEAR'|'LOG10'|'NONLINEAR_UNKNOWN', source: 'TICK_MARKS'|'MIXED'|'LABEL_CENTRES', ticks:[{ value, pt, source }], linear, log, fit, words, alignPt } | { ok:false, status: 'SCALE_UNKNOWN', reason }
 */
function fitScale(words, ticks, th, axis = 'y', exclude = null) {
  const alignOf = axis === 'y' ? w => w.xMax : w => w.yMax;
  const centreOf = axis === 'y' ? w => (w.yMin + w.yMax) / 2 : w => (w.xMin + w.xMax) / 2;
  const nums = words.filter(w => numberOf(w.text) !== null && !(exclude && exclude.has(w))); const groups = [];
  for (const w of nums) { const g = groups.find(x => near(x.align, alignOf(w), th.clusterPt)); if (g) g.ws.push(w); else groups.push({ align: alignOf(w), ws: [w] }); }
  groups.sort((a, b) => b.ws.length - a.ws.length); const g = groups[0];
  if (!g || g.ws.length < th.minTickLabels) return { ok: false, status: 'SCALE_UNKNOWN', reason: g ? `only ${g.ws.length} aligned numeric label(s) (need ${th.minTickLabels})` : 'no numeric words' };
  const pts = g.ws.map(w => { const c = centreOf(w); const tk = ticks.filter(t => near(t.pt, c, th.tickMatchPt)).sort((a, b) => Math.abs(a.pt - c) - Math.abs(b.pt - c))[0]; return { v: numberOf(w.text), pt: tk ? tk.pt : c, marked: !!tk }; });
  if (new Set(pts.map(p => p.v)).size < 2) return { ok: false, status: 'SCALE_UNKNOWN', reason: 'the aligned labels carry one distinct value' };
  const lin = regress(pts.map(p => p.v), pts.map(p => p.pt));
  const lg = pts.every(p => p.v > 0) ? regress(pts.map(p => Math.log10(p.v)), pts.map(p => p.pt)) : null;
  const marked = pts.filter(p => p.marked).length;
  let kind = 'LINEAR'; let fit = lin;
  if (lin.maxResidual > th.residualPt) { if (lg && lg.maxResidual <= th.residualPt) { kind = 'LOG10'; fit = lg; } else kind = 'NONLINEAR_UNKNOWN'; }
  return { ok: true, axis, n: pts.length, kind, source: marked === pts.length ? 'TICK_MARKS' : marked ? 'MIXED' : 'LABEL_CENTRES', alignPt: r2(g.align),
    ticks: pts.map(p => ({ value: p.v, pt: r2(p.pt), source: p.marked ? 'TICK_MARK' : 'LABEL_CENTRE' })), linear: { slope: r3(lin.slope), intercept: r2(lin.intercept), maxResidualPt: r3(lin.maxResidual) }, log: lg ? { maxResidualPt: r3(lg.maxResidual) } : null, fit, words: g.ws };
}
/** pt -> value on a fitted scale; null when the scale is unusable (SCALE_UNKNOWN / NONLINEAR_UNKNOWN) -- a value is never invented */
const valueAt = (scale, pt) => (scale && scale.ok && scale.kind !== 'NONLINEAR_UNKNOWN' && scale.fit.slope ? r2(scale.kind === 'LOG10' ? 10 ** ((pt - scale.fit.intercept) / scale.fit.slope) : (pt - scale.fit.intercept) / scale.fit.slope) : null);
const axisObject = scale => (scale.ok ? { kind: scale.kind, source: scale.source, ticks: scale.ticks, slopePtPerUnit: scale.linear.slope, interceptPt: scale.linear.intercept, maxResidualPt: scale.linear.maxResidualPt, ...(scale.log ? { logMaxResidualPt: scale.log.maxResidualPt } : {}) }
  : { kind: 'SCALE_UNKNOWN', source: null, ticks: [], reason: scale.reason });

// ---- the marks ------------------------------------------------------------------------------------------------------------------------------------------------------------

/** #436 elements -> the families a chart cares about (images and anything else are counted, never guessed) */
function classify(elements) {
  const m = { filledRects: [], strokedRects: [], lines: [], polylines: [], polygons: [], curves: [], images: [], other: 0, geometryMissing: 0 };
  for (const e of elements) {
    if (e.type === 'image') { m.images.push(e); continue; }
    if (e.type !== 'path') { m.other += 1; continue; }
    const needsGeometry = e.shape === 'polyline' || e.shape === 'polygon' || e.shape === 'curve' || e.shape === 'line';
    if (needsGeometry && (!e.geometry || e.geometryTruncated)) m.geometryMissing += 1;
    if (e.shape === 'rect') { if (e.fill && e.fill.rgb) m.filledRects.push(e); else if (e.stroke) m.strokedRects.push(e); else m.other += 1; } else if (e.shape === 'line') { if (e.stroke) m.lines.push(e); else m.other += 1; } else if (e.shape === 'polyline') { if (e.stroke && e.stroke.rgb) m.polylines.push(e); else m.other += 1; } else if (e.shape === 'polygon') { if (e.fill && e.fill.rgb) m.polygons.push(e); else m.other += 1; } else if (e.shape === 'curve') { if (e.fill && e.fill.rgb) m.curves.push(e); else m.other += 1; } else m.other += 1;
  }
  return m;
}
const lineLen = e => Math.hypot(e.bboxPt[2] - e.bboxPt[0], e.bboxPt[3] - e.bboxPt[1]);
const isHorizontalThin = (e, th) => e.shape === 'line' && e.bboxPt[3] - e.bboxPt[1] <= th.clusterPt / 2;
const isVerticalThin = (e, th) => e.shape === 'line' && e.bboxPt[2] - e.bboxPt[0] <= th.clusterPt / 2;
/** the words immediately RIGHT of a rect / a line (same row), chained while the gap stays small: the legend name */
function labelRightOf(words, bbox) {
  const row = words.filter(w => w.xMin >= bbox[2] - 1 && near(wordCentre(w)[1], (bbox[1] + bbox[3]) / 2, 6)).sort((a, b) => a.xMin - b.xMin);
  if (!row.length || row[0].xMin - bbox[2] > 24) return null;
  const out = [row[0]]; for (const w of row.slice(1)) { if (w.xMin - out[out.length - 1].xMax > 6) break; out.push(w); }
  return { text: out.map(w => w.text).join(' '), words: out };
}

/** legend swatches: a small filled rect, or a short horizontal stroked line, with words to its right */
function findSwatches(m, words, th) {
  const out = [];
  for (const e of m.filledRects) { const [w, h] = sizeOf(e.bboxPt); if (w <= th.swatchPt && h <= th.swatchPt) { const l = labelRightOf(words, e.bboxPt); if (l) out.push({ colour: rgbKey(e.fill.rgb), name: l.text, bboxPt: e.bboxPt, el: e, kind: 'rect' }); } }
  for (const e of m.lines) { if (isHorizontalThin(e, th) && lineLen(e) <= th.swatchLinePt && e.stroke.rgb) { const l = labelRightOf(words, e.bboxPt); if (l) out.push({ colour: rgbKey(e.stroke.rgb), name: l.text, bboxPt: e.bboxPt, el: e, kind: 'line' }); } }
  return out;
}

/** bars: filled rects (not swatches, not labelled boxes) sharing the most common bottom edge; series = fill colour */
function recoverBars(rects, scale, th) {
  const cand = rects.filter(e => { const [w, h] = sizeOf(e.bboxPt); return w >= th.minBarPt && h >= 0.5; });
  if (cand.length < 2) return null;
  const bottoms = cand.map(e => e.bboxPt[3]);
  const mode = [...bottoms].sort((a, b) => bottoms.filter(v => near(v, b, th.baselinePt)).length - bottoms.filter(v => near(v, a, th.baselinePt)).length)[0];
  const on = cand.filter(e => near(e.bboxPt[3], mode, th.baselinePt));
  if (on.length < 2) return null;
  const series = new Map();
  for (const e of [...on].sort((a, b) => a.bboxPt[0] - b.bboxPt[0])) { const k = rgbKey(e.fill.rgb); if (!series.has(k)) series.set(k, []); series.get(k).push(e); }
  return { baselinePt: mode, notOnBaseline: cand.length - on.length, series: [...series.entries()].map(([colour, es]) => ({ colour, marks: es.map(e => ({ kind: 'bar', bboxPt: e.bboxPt.map(r2), heightPt: r2(e.bboxPt[3] - e.bboxPt[1]), valueKind: valueAt(scale, e.bboxPt[1]) === null ? null : 'READ', value: valueAt(scale, e.bboxPt[1]) })) })), used: on };
}

/** coloured polylines (>= minSeriesPoints vertices) are series; thin pale full-width horizontal rules are gridlines (counted, never series) */
function recoverLines(m, scale, th) {
  const series = []; let gridlines = 0;
  for (const e of m.lines) if (isHorizontalThin(e, th) && e.stroke.rgb && isPale(e.stroke.rgb, th) && lineLen(e) > th.swatchLinePt) gridlines += 1;
  for (const e of m.polylines) { const pts = pointsOf(e); if (pts.length >= th.minSeriesPoints) series.push({ colour: rgbKey(e.stroke.rgb), el: e, pts, marks: pts.map(p => { const v = valueAt(scale, p[1]); return { kind: 'point', xPt: r2(p[0]), yPt: r2(p[1]), valueKind: v === null ? null : 'READ', value: v }; }) }); }
  return { series, gridlines };
}

/** pie: filled curve paths bigger than a dot whose FIRST vertex is one shared point; sweep = the summed signed angle step along the on-curve points */
function recoverPie(curves, th) {
  const cand = curves.filter(e => { const [w, h] = sizeOf(e.bboxPt); return (w > th.dotMaxPt || h > th.dotMaxPt) && e.geometry; }).map(e => ({ e, pts: endPointsOf(e) })).filter(s => s.pts.length >= 3);
  if (cand.length < th.minSlices) return { status: 'NO_SLICES', candidates: cand.length };
  const centre = cand[0].pts[0]; const shared = cand.every(s => near(s.pts[0][0], centre[0], th.snapPt) && near(s.pts[0][1], centre[1], th.snapPt));
  if (!shared) return cand.length >= th.minDonutSlices ? { status: 'NO_SHARED_VERTEX', candidates: cand.map(s => ({ colour: rgbKey(s.e.fill.rgb), bboxPt: s.e.bboxPt.map(r2) })), used: cand.map(s => s.e) } : { status: 'NO_SLICES', candidates: cand.length };
  const ang = p => Math.atan2(p[0] - centre[0], -(p[1] - centre[1])) * 180 / Math.PI;
  const slices = cand.map(s => { let sweep = 0; let a = ang(s.pts[1]); const start = a; for (let i = 2; i < s.pts.length; i += 1) { const b = ang(s.pts[i]); let d = b - a; while (d > 180) d -= 360; while (d <= -180) d += 360; sweep += d; a = b; } return { colour: rgbKey(s.e.fill.rgb), bboxPt: s.e.bboxPt.map(r2), startDeg: r2(((start % 360) + 360) % 360), sweepDeg: r2(sweep), percent: r2(Math.abs(sweep) / 360 * 100) }; });
  return { status: 'PIE', centrePt: centre.map(r2), slices, used: cand.map(s => s.e) };
}

/** a pyramid: >= 2 filled 4-vertex polygons whose edges meet and which share one vertical axis */
function recoverPyramid(polys, words, th) {
  const quads = polys.filter(e => pointsOf(e).length === 4 && e.geometry);
  if (quads.length < 2) return null;
  const bands = quads.map(e => { const pts = pointsOf(e); const ys = [...new Set(pts.map(p => r2(p[1])))].sort((a, b) => a - b); const top = pts.filter(p => near(p[1], ys[0], 0.5)); const bot = pts.filter(p => near(p[1], ys[ys.length - 1], 0.5)); const w = ps => Math.max(...ps.map(p => p[0])) - Math.min(...ps.map(p => p[0]));
    return { e, colour: rgbKey(e.fill.rgb), yTop: ys[0], yBottom: ys[ys.length - 1], topWidth: w(top), bottomWidth: w(bot), axisX: (Math.min(...pts.map(p => p[0])) + Math.max(...pts.map(p => p[0]))) / 2 }; }).sort((a, b) => a.yTop - b.yTop);
  const stacked = bands.every((b, i) => i === 0 || near(b.yTop, bands[i - 1].yBottom, th.clusterPt / 2 + 0.5)); const sameAxis = bands.every(b => near(b.axisX, bands[0].axisX, th.clusterPt));
  if (!stacked || !sameAxis) return null;
  return { bands: bands.map((b, i) => ({ order: i, colour: b.colour, bboxPt: b.e.bboxPt.map(r2), topWidthPt: r2(b.topWidth), bottomWidthPt: r2(b.bottomWidth), label: (() => { const ws = words.filter(w => { const [cx, cy] = wordCentre(w); return cx >= b.e.bboxPt[0] && cx <= b.e.bboxPt[2] && cy >= b.yTop && cy <= b.yBottom; }).sort((p, q) => p.xMin - q.xMin); return ws.length ? ws.map(w => w.text).join(' ') : null; })() })), used: bands.map(b => b.e) };
}

/** an area: a filled polygon of >= 4 vertices with >= 2 vertices on its bottom edge; the vertices above are the top edge */
function recoverAreas(polys, scale, th) {
  const out = [];
  for (const e of polys) {
    const pts = pointsOf(e); if (pts.length < 4 || !e.geometry) continue; const base = e.bboxPt[3]; const onBase = pts.filter(p => near(p[1], base, th.baselinePt)); const top = pts.filter(p => p[1] < base - th.baselinePt);
    if (onBase.length < 2 || !top.length) continue;
    out.push({ colour: rgbKey(e.fill.rgb), el: e, baselinePt: base, marks: top.map(p => { const v = valueAt(scale, p[1]); return { kind: 'vertex', xPt: r2(p[0]), yPt: r2(p[1]), valueKind: v === null ? null : 'READ', value: v }; }) });
  }
  return out;
}

/** dots: small filled closed curves; the centre is the exact bbox centre. A dot sitting on a polyline vertex is a MARKER of that line, not a scatter dot. */
function recoverDots(curves, lineSeries, th) {
  const dots = []; let markers = 0;
  for (const e of curves) {
    const [w, h] = sizeOf(e.bboxPt); if (w > th.dotMaxPt || h > th.dotMaxPt) continue;
    const c = [(e.bboxPt[0] + e.bboxPt[2]) / 2, (e.bboxPt[1] + e.bboxPt[3]) / 2];
    if (lineSeries.some(s => s.pts.some(p => Math.hypot(p[0] - c[0], p[1] - c[1]) <= th.snapPt + Math.max(w, h) / 2))) { markers += 1; continue; }
    dots.push({ el: e, colour: rgbKey(e.fill.rgb), c, r: Math.max(w, h) / 2 });
  }
  return { dots, markers };
}

// ---- the diagram ----------------------------------------------------------------------------------------------------------------------------------------------------------

/** nodes: stroked rects with a word centred inside that contain no other candidate; connectors: stroked lines / polylines longer than arrowPt; ends snap to a node EDGE within snapPt or stay free; direction only from an arrowhead */
function recoverDiagram(m, words, th) {
  const rects = [...m.strokedRects, ...m.filledRects.filter(e => e.stroke)];
  const cand = rects.map(e => { const [x0, y0, x1, y1] = e.bboxPt; const inside = words.filter(w => { const [cx, cy] = wordCentre(w); return cx > x0 && cx < x1 && cy > y0 && cy < y1; }); return { e, bbox: e.bboxPt, inside }; }).filter(c => c.inside.length);
  const nodes = cand.filter(c => !cand.some(o => o !== c && o.bbox[0] >= c.bbox[0] - 0.5 && o.bbox[1] >= c.bbox[1] - 0.5 && o.bbox[2] <= c.bbox[2] + 0.5 && o.bbox[3] <= c.bbox[3] + 0.5))
    .sort((a, b) => a.bbox[1] - b.bbox[1] || a.bbox[0] - b.bbox[0]).map((c, i) => ({ id: `n${i}`, label: c.inside.sort((a, b) => a.yMin - b.yMin || a.xMin - b.xMin).map(w => w.text).join(' '), bboxPt: c.bbox.map(r2), bbox: c.bbox }));
  if (nodes.length < 2) return null;
  const touch = p => { let best = null; for (const n of nodes) { const [x0, y0, x1, y1] = n.bbox; const d = Math.hypot(Math.max(x0 - p[0], 0, p[0] - x1), Math.max(y0 - p[1], 0, p[1] - y1)); const onEdge = near(p[0], x0, th.snapPt) || near(p[0], x1, th.snapPt) || near(p[1], y0, th.snapPt) || near(p[1], y1, th.snapPt); if (onEdge && d <= th.snapPt && (!best || d < best.d)) best = { id: n.id, d }; } return best ? best.id : null; };
  const tris = m.polygons.filter(e => e.geometry && pointsOf(e).length >= 3 && sizeOf(e.bboxPt).every(v => v <= th.arrowPt));
  const shorts = m.lines.filter(e => e.geometry && lineLen(e) <= th.arrowPt);
  const arrowAt = p => { if (tris.some(e => pointsOf(e).some(q => Math.hypot(q[0] - p[0], q[1] - p[1]) <= th.snapPt))) return 'TRIANGLE'; return shorts.filter(e => pointsOf(e).some(q => Math.hypot(q[0] - p[0], q[1] - p[1]) <= th.snapPt)).length >= 2 ? 'CHEVRON' : null; };
  const conns = [...m.lines.filter(e => e.geometry && lineLen(e) > th.arrowPt).map(e => ({ e, pts: pointsOf(e) })), ...m.polylines.filter(e => e.geometry).map(e => ({ e, pts: pointsOf(e) }))];
  const edges = []; const usedEls = [];
  for (const c of conns) {
    const a = c.pts[0]; const b = c.pts[c.pts.length - 1]; const na = touch(a); const nb = touch(b);
    if (!na && !nb) continue; // a connector touching NO node at either end is not part of this diagram (a rule, a chart axis)
    const ha = arrowAt(a); const hb = arrowAt(b);
    let from = na; let to = nb; let ptsFrom = a; let ptsTo = b; let direction = 'NONE'; let arrowhead = hb || ha;
    if (ha && hb) direction = 'BOTH'; else if (hb) direction = 'A_TO_B'; else if (ha) { direction = 'A_TO_B'; from = nb; to = na; ptsFrom = b; ptsTo = a; }
    edges.push({ from, to, direction, arrowhead, vertices: c.pts.length, endpoints: [{ ptX: r2(ptsFrom[0]), ptY: r2(ptsFrom[1]), attachedTo: from }, { ptX: r2(ptsTo[0]), ptY: r2(ptsTo[1]), attachedTo: to }], unattachedEnd: !na || !nb });
    usedEls.push(c.e);
  }
  if (!edges.length) return null;
  const label = id => (nodes.find(n => n.id === id) || {}).label || null;
  edges.sort((x, y) => x.endpoints[0].ptY - y.endpoints[0].ptY || x.endpoints[0].ptX - y.endpoints[0].ptX);
  edges.forEach((e, i) => { e.id = `e${i}`; e.fromLabel = label(e.from); e.toLabel = label(e.to); });
  const flags = []; if (edges.some(e => e.unattachedEnd)) flags.push('UNATTACHED_CONNECTOR_END');
  return { nodes: nodes.map(n => ({ id: n.id, label: n.label, bboxPt: n.bboxPt })), edges, flags, usedEls: [...usedEls, ...tris, ...shorts], arrowShapes: { filledTriangles: tris.length, shortStrokes: shorts.length } };
}

// ---- assembling a chart ------------------------------------------------------------------------------------------------------------------------------------------------

const keyOf = (page, type, plot, series) => crypto.createHash('sha256').update([page, type, plot.map(v => v.toFixed(2)).join(','), series.map(s => `${s.colour}:${s.marks.length}`).join(';')].join('|')).digest('hex').slice(0, 12);

/** categorical (design 3.9): HIGH = a scale from tick marks (LINEAR) or none needed, every series named (or one series), nothing flagged; MEDIUM = label-centre / mixed scale or an unnamed series; LOW = any flag from the LOW set */
const LOW_FLAGS = new Set(['SCALE_UNKNOWN', 'NONLINEAR_UNKNOWN', 'NO_SHARED_VERTEX', 'UNKNOWN_CHART', 'MIXED_MARK_KINDS', 'SERIES_COLOUR_MERGED', 'GEOMETRY_TRUNCATED', 'OUTLINE_TEXT_POSSIBLE', 'PIE_SUM_NOT_100', 'BARS_NOT_ON_BASELINE']);
function confidenceOf(chart, scale) {
  const basis = []; const low = chart.flags.filter(f => LOW_FLAGS.has(f));
  if (low.length) return { confidence: 'LOW', confidenceBasis: low.map(f => `flag ${f}`) };
  let med = false;
  if (scale && scale.ok) { basis.push(`scale ${scale.kind} from ${scale.source}`); if (scale.source !== 'TICK_MARKS') med = true; } else if (chart.type !== 'PIE' && chart.type !== 'PYRAMID') med = true;
  if (chart.series.length > 1 && chart.series.some(s => !s.name)) { basis.push('an unnamed series'); med = true; }
  if (chart.flags.includes('LEGEND_UNMATCHED')) { basis.push('a legend swatch matches no series'); med = true; }
  return { confidence: med ? 'MEDIUM' : 'HIGH', confidenceBasis: basis.length ? basis : ['marks recovered'] };
}

/** category labels: word groups below the baseline within the band, chained while the gap stays small */
function categoryLabels(words, baselinePt, xRange, th, exclude) {
  const ws = words.filter(w => !exclude.has(w) && w.yMin >= baselinePt - 1 && w.yMin <= baselinePt + th.categoryBandPt && wordCentre(w)[0] >= xRange[0] - th.clusterPt && wordCentre(w)[0] <= xRange[1] + th.clusterPt).sort((a, b) => a.xMin - b.xMin);
  const out = []; for (const w of ws) { const last = out[out.length - 1]; if (last && w.xMin - last.xMax <= 6 && near(wordCentre(w)[1], last.yc, 3)) { last.text += ` ${w.text}`; last.xMax = w.xMax; last.xc = (last.xMin + w.xMax) / 2; } else out.push({ text: w.text, xMin: w.xMin, xMax: w.xMax, xc: wordCentre(w)[0], yc: wordCentre(w)[1] }); }
  return out.map(o => ({ text: o.text, xPt: r2(o.xc) }));
}

/**
 * ONE page: { page, elements (#436 scanPageSvg elements WITH geometry), words (parseBboxXml words), thresholds, region? [x0,y0,x1,y1] } -> { charts, diagrams, unsupported, counts } -- the page body of the contract (design section 2).
 * A page with nothing found is `charts: [], diagrams: []` (a measured zero). An ambiguous plot gets the AMBIGUITY and the evidence, NEVER guessed values.
 */
function analyzePage({ page = 1, elements = [], words: allWords = [], thresholds = DEFAULT_THRESHOLDS, region = null }) {
  const th = thresholds; const unsupported = []; const flagPage = (flag, detail) => { if (!unsupported.some(u => u.flag === flag)) unsupported.push({ flag, detail }); };
  const inRegion = b => !region || (b[0] >= region[0] - th.clusterPt && b[1] >= region[1] - th.clusterPt && b[2] <= region[2] + th.clusterPt && b[3] <= region[3] + th.clusterPt);
  const els = elements.filter(e => inRegion(e.bboxPt)); const words = allWords.filter(w => inRegion([w.xMin, w.yMin, w.xMax, w.yMax]));
  const m = classify(els);
  if (!words.length && (els.length || allWords.length === 0) && els.some(e => e.type === 'path')) flagPage('NO_TEXT_LAYER', 'the page (region) has no text layer: scales, legends and labels cannot be read');
  if (m.geometryMissing) flagPage('GEOMETRY_TRUNCATED', `${m.geometryMissing} path(s) have no (or truncated) geometry: their vertices cannot be read`);

  // ---- the diagram first: its nodes / connectors / arrowheads are not chart marks
  const dg = recoverDiagram(m, words, th); const diagrams = [];
  const taken = new Set(); if (dg) { for (const e of dg.usedEls) taken.add(e); for (const e of m.strokedRects.concat(m.filledRects.filter(x => x.stroke))) if (dg.nodes.some(n => n.bboxPt.every((v, i) => Math.abs(v - e.bboxPt[i]) <= 0.01))) taken.add(e); }
  if (dg) {
    const bbox = union([...dg.nodes.map(n => n.bboxPt), ...dg.edges.map(e => [Math.min(...e.endpoints.map(p => p.ptX)), Math.min(...e.endpoints.map(p => p.ptY)), Math.max(...e.endpoints.map(p => p.ptX)), Math.max(...e.endpoints.map(p => p.ptY))])]);
    const flags = [...dg.flags]; const unattached = dg.edges.filter(e => e.unattachedEnd).length;
    const d = { id: null, key: crypto.createHash('sha256').update([page, dg.nodes.map(n => `${n.label}@${n.bboxPt.join(',')}`).join(';'), dg.edges.map(e => `${e.from}>${e.to}:${e.direction}`).join(';')].join('|')).digest('hex').slice(0, 12), bboxPt: bbox.map(r2),
      nodes: dg.nodes, edges: dg.edges.map(e => ({ id: e.id, from: e.from, to: e.to, fromLabel: e.fromLabel, toLabel: e.toLabel, direction: e.direction, arrowhead: e.arrowhead, vertices: e.vertices, endpoints: e.endpoints, unattachedEnd: e.unattachedEnd })), unattachedConnectors: unattached, arrowheadShapes: dg.arrowShapes, flags };
    Object.assign(d, { confidence: unattached ? 'MEDIUM' : 'HIGH', confidenceBasis: unattached ? [`${unattached} connector(s) with an end touching no node`] : ['every connector end touches a node edge'] });
    diagrams.push(d);
  }
  const pool = { ...m, strokedRects: m.strokedRects.filter(e => !taken.has(e)), filledRects: m.filledRects.filter(e => !taken.has(e)), lines: m.lines.filter(e => !taken.has(e)), polylines: m.polylines.filter(e => !taken.has(e)), polygons: m.polygons.filter(e => !taken.has(e)) };

  // ---- the chart families
  const swatches = findSwatches(pool, words, th); const swatchEls = new Set(swatches.map(s => s.el));
  const tickY = [...pool.lines.filter(e => isHorizontalThin(e, th) && e.bboxPt[2] - e.bboxPt[0] <= 8).map(e => ({ pt: (e.bboxPt[1] + e.bboxPt[3]) / 2 }))];
  const tickX = [...pool.lines.filter(e => isVerticalThin(e, th) && e.bboxPt[3] - e.bboxPt[1] <= 8).map(e => ({ pt: (e.bboxPt[0] + e.bboxPt[2]) / 2 }))];
  const yScale = fitScale(words, tickY, th, 'y');
  const lines = recoverLines({ ...pool, lines: pool.lines.filter(e => !swatchEls.has(e)) }, yScale, th);
  const barRects = pool.filledRects.filter(e => !swatchEls.has(e));
  const bars = recoverBars(barRects, yScale, th);
  const pie = recoverPie(pool.curves, th);
  const pyramid = recoverPyramid(pool.polygons.filter(e => sizeOf(e.bboxPt).some(v => v > th.arrowPt)), words, th);
  const areas = pyramid ? [] : recoverAreas(pool.polygons.filter(e => sizeOf(e.bboxPt).some(v => v > th.arrowPt)), yScale, th);
  const dotInfo = recoverDots(pool.curves, lines.series, th);
  const xScale = dotInfo.dots.length >= th.minSeriesPoints ? fitScale(words, tickX, th, 'x', yScale.ok ? new Set(yScale.words) : null) : null;

  const families = [];
  if (bars) families.push('BAR'); if (lines.series.length) families.push('LINE'); if (areas.length) families.push('AREA'); if (pie.status === 'PIE') families.push('PIE'); if (pyramid) families.push('PYRAMID'); if (dotInfo.dots.length >= th.minSeriesPoints) families.push('SCATTER');
  const noSharedVertex = pie.status === 'NO_SHARED_VERTEX';
  const charts = [];
  if (families.length || noSharedVertex) {
    const flags = []; const evidence = [];
    const series = [];
    const mkSeries = (colour, marks, extra = {}) => { const sw = swatches.find(s => s.colour === colour); series.push({ colour, name: sw ? sw.name : null, nameSource: sw ? 'LEGEND' : 'NONE', marks, ...extra }); };
    if (bars) { for (const s of bars.series) mkSeries(s.colour, s.marks, { kind: 'bar' }); evidence.push(`${bars.series.length} series of bars on one baseline (${bars.series.reduce((a, s) => a + s.marks.length, 0)} bars)`); if (bars.notOnBaseline) { flags.push('BARS_NOT_ON_BASELINE'); evidence.push(`${bars.notOnBaseline} filled rect(s) not on the common baseline`); } }
    for (const s of lines.series) mkSeries(s.colour, s.marks, { kind: 'line' }); if (lines.series.length) evidence.push(`${lines.series.length} polyline series (${lines.gridlines} gridline(s) kept out)`);
    for (const a of areas) mkSeries(a.colour, a.marks, { kind: 'area' }); if (areas.length) evidence.push(`${areas.length} filled area polygon(s)`);
    if (pie.status === 'PIE') { for (const s of pie.slices) mkSeries(s.colour, [{ kind: 'slice', bboxPt: s.bboxPt, startDeg: s.startDeg, sweepDeg: s.sweepDeg, percent: s.percent, valueKind: 'READ' }], { kind: 'slice' }); evidence.push(`${pie.slices.length} slices sharing the vertex ${pie.centrePt.join(',')}`); const sum = pie.slices.reduce((a, s) => a + s.percent, 0); if (Math.abs(sum - 100) > th.pieSumTolPct) { flags.push('PIE_SUM_NOT_100'); evidence.push(`the slice percents sum to ${r2(sum)}`); } }
    if (noSharedVertex) { for (const c of pie.candidates) mkSeries(c.colour, [{ kind: 'slice-candidate', bboxPt: c.bboxPt, valueKind: null }], { kind: 'slice' }); flags.push('NO_SHARED_VERTEX'); evidence.push(`${pie.candidates.length} filled curve paths with no shared vertex (a donut, an exploded pie or arc-only)`); }
    if (pyramid) { for (const b of pyramid.bands) mkSeries(b.colour, [{ kind: 'band', order: b.order, label: b.label, bboxPt: b.bboxPt, topWidthPt: b.topWidthPt, bottomWidthPt: b.bottomWidthPt, valueKind: null }], { kind: 'band' }); evidence.push(`${pyramid.bands.length} stacked symmetric bands`); }
    if (families.includes('SCATTER')) { const groups = new Map(); for (const d of dotInfo.dots) { if (!groups.has(d.colour)) groups.set(d.colour, []); groups.get(d.colour).push(d); } for (const [colour, ds] of groups) mkSeries(colour, ds.sort((p, q) => p.c[0] - q.c[0]).map(d => { const vy = valueAt(yScale, d.c[1]); const vx = xScale ? valueAt(xScale, d.c[0]) : null; return { kind: 'dot', xPt: r2(d.c[0]), yPt: r2(d.c[1]), radiusPt: r2(d.r), valueKind: vy === null ? null : 'READ', value: vy, xValue: vx }; }), { kind: 'dot' }); evidence.push(`${dotInfo.dots.length} dots (${dotInfo.markers} line marker(s) kept out)`); }
    for (const s of series) if (s.kind === 'band' && !s.name && s.marks[0].label) { s.name = s.marks[0].label; s.nameSource = 'LABEL'; }
    const type = families.length === 1 ? families[0] : 'UNKNOWN_CHART';
    if (families.length > 1) { flags.push('MIXED_MARK_KINDS', 'UNKNOWN_CHART'); evidence.push(`competing mark kinds: ${families.join(' + ')}`); }
    if (!families.length && noSharedVertex) flags.push('UNKNOWN_CHART');
    const usesScale = families.some(f => ['BAR', 'LINE', 'AREA', 'SCATTER'].includes(f));
    if (usesScale) { if (!yScale.ok) flags.push('SCALE_UNKNOWN'); else if (yScale.kind === 'NONLINEAR_UNKNOWN') flags.push('NONLINEAR_UNKNOWN'); }
    // the legend
    const seriesColours = new Set(series.map(s => s.colour)); const unmatched = swatches.filter(s => !seriesColours.has(s.colour));
    if (unmatched.length) flags.push('LEGEND_UNMATCHED');
    const cols = [...seriesColours]; for (let i = 0; i < cols.length; i += 1) for (let j = i + 1; j < cols.length; j += 1) { const a = cols[i].split(',').map(Number); const b = cols[j].split(',').map(Number); if (rgbNear(a, b, th.colourNearTol)) { flags.push('SERIES_COLOUR_MERGED'); break; } }
    if (m.geometryMissing) flags.push('GEOMETRY_TRUNCATED');
    let nMarks = 0; for (const s of series) nMarks += s.marks.length; if (nMarks > th.maxMarksPerChart) { flagPage('TOO_MANY_MARKS', `${nMarks} marks exceed ${th.maxMarksPerChart}`); }
    // plot area, category axis
    const markBoxes = []; if (bars) for (const e of bars.used) markBoxes.push(e.bboxPt); for (const s of lines.series) markBoxes.push(s.el.bboxPt); for (const a of areas) markBoxes.push(a.el.bboxPt); if (pie.status === 'PIE' || noSharedVertex) for (const e of pie.used) markBoxes.push(e.bboxPt); if (pyramid) for (const e of pyramid.used) markBoxes.push(e.bboxPt); for (const d of dotInfo.dots) markBoxes.push(d.el.bboxPt);
    const plot = union(markBoxes);
    let categoryAxis = null; const baseline = bars ? bars.baselinePt : (areas[0] ? areas[0].baselinePt : (lines.series.length && yScale.ok ? Math.max(...yScale.ticks.map(t => t.pt)) : null));
    if (baseline !== null && usesScale && !families.includes('SCATTER')) { const excl = new Set(yScale.ok ? yScale.words : []); for (const s of swatches) for (const w of words) if (w.xMin >= s.bboxPt[2] - 1 && near(wordCentre(w)[1], (s.bboxPt[1] + s.bboxPt[3]) / 2, 6)) excl.add(w); categoryAxis = { labels: categoryLabels(words, baseline, [plot[0], plot[2]], th, excl) }; if (!categoryAxis.labels.length) categoryAxis = null; }
    // outline text: marks but no words anywhere near the plot
    const near40 = words.filter(w => w.xMax >= plot[0] - 40 && w.xMin <= plot[2] + 40 && w.yMax >= plot[1] - 40 && w.yMin <= plot[3] + 40).length;
    if (words.length && !near40) flags.push('OUTLINE_TEXT_POSSIBLE');
    const chart = { id: null, key: keyOf(page, type, plot, series), type, typeEvidence: evidence, plotAreaPt: plot.map(r2), valueAxis: usesScale ? axisObject(yScale) : null, ...(families.includes('SCATTER') ? { xAxis: xScale ? axisObject(xScale) : { kind: 'SCALE_UNKNOWN', source: null, ticks: [], reason: 'fewer than the needed aligned numeric labels under the dots' } } : {}),
      categoryAxis, series, legend: swatches.length ? { swatches: swatches.map(s => ({ colour: s.colour, name: s.name, bboxPt: s.bboxPt.map(r2) })), unmatched: unmatched.length } : null, gridlines: lines.gridlines, flags: [...new Set(flags)] };
    Object.assign(chart, confidenceOf(chart, usesScale ? yScale : null));
    charts.push(chart);
  } else if (pool.images.some(e => sizeOf(e.bboxPt).every(v => v >= th.rasterMinPt)) && yScale.ok) {
    const img = pool.images.filter(e => sizeOf(e.bboxPt).every(v => v >= th.rasterMinPt)).sort((a, b) => (b.bboxPt[2] - b.bboxPt[0]) * (b.bboxPt[3] - b.bboxPt[1]) - (a.bboxPt[2] - a.bboxPt[0]) * (a.bboxPt[3] - a.bboxPt[1]))[0];
    flagPage('RASTER_CHART_NOT_ANALYSABLE', `an image ${img.bboxPt.map(r2).join(',')} lies next to a readable ${yScale.kind} value axis and the page has 0 vector marks: the marks are pixels (no OCR / pixel reading)`);
  }
  charts.forEach((c, i) => { c.id = `p${page}-c${i}`; }); diagrams.forEach((d, i) => { d.id = `p${page}-d${i}`; });
  return { charts, diagrams, unsupported, counts: { charts: charts.length, diagrams: diagrams.length, swatches: swatches.length, gridlines: lines.gridlines, markers: dotInfo.markers, images: m.images.length } };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, numberOf, regress, fitScale, valueAt, classify, findSwatches, recoverBars, recoverLines, recoverPie, recoverPyramid, recoverAreas, recoverDots, recoverDiagram, confidenceOf, analyzePage };
