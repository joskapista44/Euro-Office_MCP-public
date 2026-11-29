'use strict';

/**
 * GH #437 U1 (design: docs/GH437-U0-PDF-TABLE-GEOMETRY-DESIGN-20261124.md sections 2-5, 7): the PURE core of `pdf_table_geometry` -- tables, cells, merges, row / column boundaries, box regions and borderless columns INFERRED from the two landed
 * outputs: the vector elements of `scanPageSvg` (src/server/pdf-graphics-svg.cjs, #436) and the word boxes of `pdftotext -bbox` (`parseBboxXml`, #435), both in the SAME frame (PDF points, top-left, y down, rotation applied; MEASURED T8). NO process is spawned, nothing
 * is read from disk or the network: arrays come in, plain objects go out.
 *
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)` (U0c measured what these tolerances do on KNOWN synthetic tables, nothing about a real PDF); the thresholds are ALWAYS echoed and overridable within BOUNDS -- never silently.
 * MEASURED facts this code stands on (U0c T1-T14): a ruled grid is exact on clean input however the border is drawn (lines | stroked cell rects | thin filled rects | outer rect + inner lines); a merge is a MISSING inner edge; without rules a column boundary is a GUTTER
 * (its midpoint is NOT a cell edge, up to 28 pt away); text LINES are not ROWS; baseline alignment alone does not separate text columns from a table; a lone rule is not a table; a 1x1 box is a region; a border of many short strokes is invisible to the
 * rule reader (named, counted); an inner grid that shares the cell edges merges into the outer one.
 */

const crypto = require('node:crypto');

const DEFAULT_THRESHOLDS = Object.freeze({
  clusterPt: 1.0,           // (start) rule positions within this are ONE line
  axisPt: 0.6,              // (start) a line is horizontal / vertical when its other extent is within this
  minRuleLenPt: 8,          // (start) a shorter rule is not read (and is COUNTED: short-segment borders)
  ruleMaxThicknessPt: 2.0,  // (start) a filled rect thinner than this is a RULE, a thicker one is SHADING
  edgeCoverage: 0.9,        // (start) a shared edge covered less than this is NOT an edge (-> a merge); the frame needs it too
  touchPt: 1.5,             // (start) a vertical rule touches a horizontal one within this
  gutterMinPt: 8,           // (start) an empty x-run at least this wide is a column gutter
  gutterEmptyShare: 0.1,    // (start) a gutter run is covered by at most this share of the text lines
  lineTolPt: 3,             // (start) word centres within this are ONE text line
  blockGapFactor: 3,        // (start) a vertical gap above this many median line pitches ends a text block
  minBlockLines: 3,         // (start) a borderless block needs this many text lines
  shortSegmentFlagMin: 8,   // (start) this many dropped short collinear segments raise SHORT_SEGMENT_BORDERS_POSSIBLE
  maxTablesPerPage: 50,     // (start)
  maxCellsPerTable: 5000,   // (start)
});
const BOUNDS = Object.freeze({
  clusterPt: [0.1, 5], axisPt: [0.05, 5], minRuleLenPt: [1, 200], ruleMaxThicknessPt: [0.1, 10], edgeCoverage: [0.5, 1], touchPt: [0, 10], gutterMinPt: [1, 100], gutterEmptyShare: [0, 0.5], lineTolPt: [0.5, 20],
  blockGapFactor: [1.5, 20], minBlockLines: [2, 100], shortSegmentFlagMin: [1, 100000], maxTablesPerPage: [1, 500], maxCellsPerTable: [4, 50000],
});
const INTEGER_KEYS = new Set(['minBlockLines', 'shortSegmentFlagMin', 'maxTablesPerPage', 'maxCellsPerTable']);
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
const median = a => { if (!a.length) return null; const s = [...a].sort((x, y) => x - y); const k = s.length >> 1; return s.length % 2 ? s[k] : (s[k - 1] + s[k]) / 2; };
const wordCentre = w => [(w.xMin + w.xMax) / 2, (w.yMin + w.yMax) / 2];

// ---- rules ------------------------------------------------------------------------------------------------------------------------------------------------------------------

/**
 * #436 elements -> { h: [{ y, x0, x1, w }], v: [{ x, y0, y1, w }], shading: [{ bbox, rgb }], ignored, droppedShort }.
 * A stroked `line` is a rule; a filled `rect` thinner than ruleMaxThicknessPt is a rule (drawn as a rect); a stroked `rect` is four edges; a thicker filled `rect` is SHADING; a rule shorter than minRuleLenPt is dropped AND counted.
 */
function ruleSegments(elements, th = DEFAULT_THRESHOLDS) {
  const out = { h: [], v: [], shading: [], ignored: 0, droppedShort: 0 };
  for (const e of elements) {
    if (!e || e.type !== 'path' || !Array.isArray(e.bboxPt)) { out.ignored += 1; continue; }
    const [x0, y0, x1, y1] = e.bboxPt; const w = x1 - x0; const h = y1 - y0;
    if (e.shape === 'line' && e.stroke) {
      const sw = e.stroke.widthPt || 0;
      if (h <= th.axisPt) { if (w >= th.minRuleLenPt) out.h.push({ y: (y0 + y1) / 2, x0, x1, w: sw }); else out.droppedShort += 1; } else if (w <= th.axisPt) { if (h >= th.minRuleLenPt) out.v.push({ x: (x0 + x1) / 2, y0, y1, w: sw }); else out.droppedShort += 1; } else out.ignored += 1;
      continue;
    }
    if (e.shape === 'rect' && e.stroke) { const sw = e.stroke.widthPt || 0; out.h.push({ y: y0, x0, x1, w: sw }, { y: y1, x0, x1, w: sw }); out.v.push({ x: x0, y0, y1, w: sw }, { x: x1, y0, y1, w: sw }); continue; }
    if (e.shape === 'rect' && e.fill && !e.stroke) {
      const thick = Math.min(w, h); const len = Math.max(w, h);
      if (thick <= th.ruleMaxThicknessPt) { if (len >= th.minRuleLenPt) { if (w > h) out.h.push({ y: (y0 + y1) / 2, x0, x1, w: thick }); else out.v.push({ x: (x0 + x1) / 2, y0, y1, w: thick }); } else out.droppedShort += 1; } else out.shading.push({ bbox: e.bboxPt, rgb: e.fill.rgb || null });
      continue;
    }
    out.ignored += 1;
  }
  return out;
}

/** sorted cluster centres of numbers (a gap above tol starts a new cluster) */
function clusterValues(vals, tol) { const s = [...vals].sort((a, b) => a - b); const cl = []; for (const v of s) { const last = cl[cl.length - 1]; if (last && v - last.max <= tol) { last.vals.push(v); last.max = v; } else cl.push({ vals: [v], max: v }); } return cl.map(c => c.vals.reduce((a, b) => a + b, 0) / c.vals.length); }
/** the fraction of [a, b] covered by the union of the [s0, s1] intervals (overlaps counted once; an interval ending within tol of the start counts) */
function covered(segs, a, b, tol) { const iv = segs.map(s => [Math.max(a, s[0]), Math.min(b, s[1])]).filter(x => x[1] > x[0] - tol).sort((p, q) => p[0] - q[0]); let reach = a; let tot = 0; for (const [s0, s1] of iv) { if (s1 <= reach) continue; tot += s1 - Math.max(s0, reach); reach = s1; } return b > a ? tot / (b - a) : 1; }

// ---- ruled grids -------------------------------------------------------------------------------------------------------------------------------------------------------------

/**
 * connected components of the rules; a component with >= 2 row lines AND >= 2 column lines is a grid -> { grids, looseH, looseV }.
 * A grid: { xs, ys, rows, cols, bbox, cells: [{ r0, c0, rowSpan, colSpan, bbox, fill }], frameEdges, rowBoundaries, colBoundaries, flags }. A cell = the box between adjacent lines; adjacent cells are MERGED when their shared edge is covered
 * less than edgeCoverage (T2); a merge group must be a rectangle (else NON_RECTANGULAR_MERGE).
 */
function gridFromRules(rules, th = DEFAULT_THRESHOLDS, shading = []) {
  const segs = [...rules.h.map(s => ({ ...s, k: 'h' })), ...rules.v.map(s => ({ ...s, k: 'v' }))]; const parent = segs.map((_s, i) => i);
  const find = i => { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
  for (let i = 0; i < segs.length; i += 1) for (let j = i + 1; j < segs.length; j += 1) {
    const a = segs[i]; const b = segs[j];
    // U5b (the real DS render): a border drawn PER CELL leaves a merged header's top edge in pieces, and the middle piece touches no vertical (the verticals start BELOW the header) -- collinear segments that overlap or touch are ONE rule
    if (a.k === b.k) { const [p0, p1, q0, q1, pos] = a.k === 'h' ? [a.x0, a.x1, b.x0, b.x1, Math.abs(a.y - b.y)] : [a.y0, a.y1, b.y0, b.y1, Math.abs(a.x - b.x)]; if (pos <= th.clusterPt && p0 <= q1 + th.touchPt && q0 <= p1 + th.touchPt) parent[find(i)] = find(j); continue; }
    const h = a.k === 'h' ? a : b; const v = a.k === 'h' ? b : a;
    if (v.x >= h.x0 - th.touchPt && v.x <= h.x1 + th.touchPt && h.y >= v.y0 - th.touchPt && h.y <= v.y1 + th.touchPt) parent[find(i)] = find(j);
  }
  const groups = new Map(); segs.forEach((s, i) => { const k = find(i); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(s); });
  const grids = []; const looseH = []; const looseV = [];
  for (const g of groups.values()) {
    const hs = g.filter(s => s.k === 'h'); const vs = g.filter(s => s.k === 'v'); const ys = clusterValues(hs.map(s => s.y), th.clusterPt); const xs = clusterValues(vs.map(s => s.x), th.clusterPt);
    if (ys.length < 2 || xs.length < 2) { looseH.push(...hs); looseV.push(...vs); continue; }
    // rules that run PAST the outermost line of the other direction mean the frame is OPEN there: the extent becomes an implicit boundary (kind 'rule-extent', no rule, coverage 0 -> the frame edge is reported open)
    const virt = { x0: false, x1: false, y0: false, y1: false }; const ex0 = Math.min(...hs.map(s => s.x0)); const ex1 = Math.max(...hs.map(s => s.x1)); const ey0 = Math.min(...vs.map(s => s.y0)); const ey1 = Math.max(...vs.map(s => s.y1));
    if (ex0 < xs[0] - th.touchPt) { xs.unshift(ex0); virt.x0 = true; } if (ex1 > xs[xs.length - 1] + th.touchPt) { xs.push(ex1); virt.x1 = true; } if (ey0 < ys[0] - th.touchPt) { ys.unshift(ey0); virt.y0 = true; } if (ey1 > ys[ys.length - 1] + th.touchPt) { ys.push(ey1); virt.y1 = true; }
    const R = ys.length - 1; const C = xs.length - 1; const flags = []; if (virt.x0 || virt.x1 || virt.y0 || virt.y1) flags.push('RULES_EXTEND_BEYOND_GRID');
    if (R * C > th.maxCellsPerTable) { grids.push({ xs, ys, rows: R, cols: C, bbox: [xs[0], ys[0], xs[C], ys[R]], cells: [], flags: ['TOO_MANY_CELLS'], tooMany: true }); continue; }
    const hAt = y => hs.filter(s => Math.abs(s.y - y) <= th.clusterPt).map(s => [s.x0, s.x1]); const vAt = x => vs.filter(s => Math.abs(s.x - x) <= th.clusterPt).map(s => [s.y0, s.y1]);
    const wAt = (list, key, pos) => Math.max(0, ...list.filter(s => Math.abs(s[key] - pos) <= th.clusterPt).map(s => s.w || 0));
    const id = Array.from({ length: R * C }, (_v, i) => i); const f = i => { while (id[i] !== i) { id[i] = id[id[i]]; i = id[i]; } return i; };
    for (let r = 0; r < R; r += 1) for (let c = 0; c < C; c += 1) {
      if (c + 1 < C && covered(vAt(xs[c + 1]), ys[r], ys[r + 1], th.touchPt) < th.edgeCoverage) id[f(r * C + c)] = f(r * C + c + 1);
      if (r + 1 < R && covered(hAt(ys[r + 1]), xs[c], xs[c + 1], th.touchPt) < th.edgeCoverage) id[f(r * C + c)] = f((r + 1) * C + c);
    }
    const spans = new Map(); for (let r = 0; r < R; r += 1) for (let c = 0; c < C; c += 1) { const k = f(r * C + c); if (!spans.has(k)) spans.set(k, []); spans.get(k).push([r, c]); }
    const cells = []; let nonRect = false;
    for (const m of spans.values()) {
      const r0 = Math.min(...m.map(x => x[0])); const r1 = Math.max(...m.map(x => x[0])); const c0 = Math.min(...m.map(x => x[1])); const c1 = Math.max(...m.map(x => x[1])); if ((r1 - r0 + 1) * (c1 - c0 + 1) !== m.length) nonRect = true;
      const bbox = [xs[c0], ys[r0], xs[c1 + 1], ys[r1 + 1]]; const sh = shading.find(s => s.bbox[0] <= bbox[0] + th.clusterPt && s.bbox[1] <= bbox[1] + th.clusterPt && s.bbox[2] >= bbox[2] - th.clusterPt && s.bbox[3] >= bbox[3] - th.clusterPt);
      cells.push({ r0, c0, rowSpan: r1 - r0 + 1, colSpan: c1 - c0 + 1, bbox, fill: sh ? sh.rgb : null });
    }
    cells.sort((a, b) => a.r0 - b.r0 || a.c0 - b.c0);
    if (nonRect) flags.push('NON_RECTANGULAR_MERGE');
    const frameEdges = { top: covered(hAt(ys[0]), xs[0], xs[C], th.touchPt), bottom: covered(hAt(ys[R]), xs[0], xs[C], th.touchPt), left: covered(vAt(xs[0]), ys[0], ys[R], th.touchPt), right: covered(vAt(xs[C]), ys[0], ys[R], th.touchPt) };
    const grid = { xs, ys, rows: R, cols: C, bbox: [xs[0], ys[0], xs[C], ys[R]], cells, frameEdges, flags,
      rowBoundaries: ys.map((y, i) => ((i === 0 && virt.y0) || (i === R && virt.y1) ? { ptY: r2(y), kind: 'rule-extent' } : { ptY: r2(y), kind: 'rule', ruleWidthPt: r2(wAt(hs, 'y', y)) })), colBoundaries: xs.map((x, i) => ((i === 0 && virt.x0) || (i === C && virt.x1) ? { ptX: r2(x), kind: 'rule-extent' } : { ptX: r2(x), kind: 'rule', ruleWidthPt: r2(wAt(vs, 'x', x)) })) };
    const nested = nestedBlock(grid); if (nested) { grid.flags.push('NESTED_OR_REFINED_GRID'); grid.nestedBlockBbox = nested; }
    grids.push(grid);
  }
  return { grids, looseH, looseV };
}
/** an UNMERGED contiguous block of >= 2 x 2 cells whose every outside neighbour is a MERGED cell -- the shape an inner grid sharing the cell edges leaves (T9); a legit table can look like this, so it is a flag, never a verdict. -> bbox | null */
function nestedBlock(g) {
  const grid = Array.from({ length: g.rows }, () => new Array(g.cols).fill(null)); g.cells.forEach((c, i) => { for (let r = c.r0; r < c.r0 + c.rowSpan; r += 1) for (let k = c.c0; k < c.c0 + c.colSpan; k += 1) grid[r][k] = i; });
  const single = (r, c) => { const x = g.cells[grid[r][c]]; return x.rowSpan === 1 && x.colSpan === 1; };
  for (let r = 0; r + 1 < g.rows; r += 1) for (let c = 0; c + 1 < g.cols; c += 1) {
    let r1 = r; let c1 = c; while (r1 + 1 < g.rows && single(r1 + 1, c)) r1 += 1; while (c1 + 1 < g.cols && single(r, c1 + 1)) c1 += 1;
    for (let rr = r; rr <= r1; rr += 1) for (let cc = c; cc <= c1; cc += 1) if (!single(rr, cc)) { c1 = cc - 1; break; }
    if (r1 - r < 1 || c1 - c < 1) continue;
    if (r1 - r + 1 >= g.rows || c1 - c + 1 >= g.cols) continue; // U5: a block spanning ALL rows or ALL columns is the table BODY (a merged header / totals row / first column beside it), not an inner grid -- an inner grid sits inside ONE outer cell, strictly smaller than the table
    let ok = true; let any = false;
    for (let rr = r - 1; rr <= r1 + 1 && ok; rr += 1) for (let cc = c - 1; cc <= c1 + 1 && ok; cc += 1) { if (rr >= r && rr <= r1 && cc >= c && cc <= c1) continue; if (rr < 0 || cc < 0 || rr >= g.rows || cc >= g.cols) continue; if (rr !== r - 1 && rr !== r1 + 1 && cc !== c - 1 && cc !== c1 + 1) continue; if ((rr < r || rr > r1) && (cc < c || cc > c1)) continue; any = true; if (single(rr, cc)) ok = false; }
    if (ok && any) return [g.xs[c], g.ys[r], g.xs[c1 + 1], g.ys[r1 + 1]];
  }
  return null;
}

// ---- words -------------------------------------------------------------------------------------------------------------------------------------------------------------------

/**
 * every word gets the cell its CENTRE falls in (or null) AND an `overflow` flag when its box leaves that cell HORIZONTALLY (T11). U5b (the first real DS render, measured on its raster): the word box of `pdftotext -bbox` is the FONT box, not the ink -- on a 12 pt row it
 * is 18.6 pt tall (ink 6.75 pt, fully inside the cell) -- so a VERTICAL overshoot of the font box is NOT an overflow (it flagged every word of a plain table); it is reported as `verticalSlackPt` [top, bottom], a diagnostic, never a flag. A genuine
 * vertical spill of the INK is not detectable from font boxes (NEM-MERT, design 6).
 */
function assignWords(words, cells, th = DEFAULT_THRESHOLDS) {
  return words.map(w => { const [cx, cy] = wordCentre(w); const i = cells.findIndex(c => cx >= c.bbox[0] && cx <= c.bbox[2] && cy >= c.bbox[1] && cy <= c.bbox[3]);
    if (i < 0) return { cell: null, overflow: false };
    const b = cells[i].bbox; const over = [b[0] - w.xMin, b[1] - w.yMin, w.xMax - b[2], w.yMax - b[3]].map(v => Math.max(0, r2(v)));   // how far the word box leaves the cell: left, top, right, bottom (pt, >= 0)
    return { cell: i, overflow: !(w.xMin >= b[0] - 0.5 && w.xMax <= b[2] + 0.5), overflowPt: over, verticalSlackPt: [over[1], over[3]] };
  });
}
/** text lines: word centres within lineTolPt are one line; sorted top to bottom */
function textLines(words, th = DEFAULT_THRESHOLDS) { const s = [...words].sort((a, b) => (a.yMin + a.yMax) - (b.yMin + b.yMax)); const lines = []; for (const w of s) { const yc = (w.yMin + w.yMax) / 2; const l = lines.find(x => Math.abs(x.yc - yc) <= th.lineTolPt); if (l) { l.words.push(w); l.yc = (l.yc * (l.words.length - 1) + yc) / l.words.length; } else lines.push({ yc, words: [w] }); } return lines.sort((a, b) => a.yc - b.yc); }
/** borderless columns: the x-coverage over the text lines; a gutter is a run covered by <= gutterEmptyShare of the lines and >= gutterMinPt wide (T3). A boundary is the gutter MIDPOINT, never a cell edge. */
function columnsFromWords(words, th = DEFAULT_THRESHOLDS) {
  const lines = textLines(words, th); if (lines.length < 2) return { lines: lines.length, columns: 1, gutters: [], boundaries: [] };
  const x0 = Math.min(...words.map(w => w.xMin)); const x1 = Math.max(...words.map(w => w.xMax)); const step = 0.5; const n = Math.ceil((x1 - x0) / step) + 1; const cov = new Array(n).fill(0);
  for (const l of lines) { const mark = new Array(n).fill(false); for (const w of l.words) for (let i = Math.floor((w.xMin - x0) / step); i <= Math.ceil((w.xMax - x0) / step); i += 1) mark[i] = true; mark.forEach((m, i) => { if (m) cov[i] += 1; }); }
  const thr = Math.floor(lines.length * th.gutterEmptyShare); const gutters = []; let start = null;
  for (let i = 0; i <= n; i += 1) { const empty = i < n && cov[i] <= thr; if (empty && start === null) start = i; if (!empty && start !== null) { const a = x0 + start * step; const b = x0 + i * step; if (b - a >= th.gutterMinPt && start > 0 && i < n) gutters.push([r2(a), r2(b)]); start = null; } }
  return { lines: lines.length, columns: gutters.length + 1, gutters, boundaries: gutters.map(g => r2((g[0] + g[1]) / 2)) };
}
const spread = a => (a.length ? Math.max(...a) - Math.min(...a) : null);
/** per column: left | right | centre when that edge's spread over the lines is <= 1 pt (and clearly the smallest), else ragged (T3) */
function alignmentOf(words, boundaries, th = DEFAULT_THRESHOLDS) {
  const lines = textLines(words, th); const cuts = [-Infinity, ...boundaries, Infinity]; const out = [];
  for (let c = 0; c < cuts.length - 1; c += 1) {
    const L = []; const Rr = []; const Cc = [];
    for (const l of lines) { const ws = l.words.filter(w => wordCentre(w)[0] > cuts[c] && wordCentre(w)[0] <= cuts[c + 1]); if (!ws.length) continue; const a = Math.min(...ws.map(w => w.xMin)); const b = Math.max(...ws.map(w => w.xMax)); L.push(a); Rr.push(b); Cc.push((a + b) / 2); }
    const sp = { left: spread(L), right: spread(Rr), centre: spread(Cc) }; if (sp.left === null) { out.push('empty'); continue; }
    const order = Object.entries(sp).sort((p, q) => p[1] - q[1]); const best = order[0];
    out.push(best[1] <= 1.0 && (order[1][1] - best[1] > 0.5 || best[0] === 'left') ? best[0] : 'ragged');
  }
  return out;
}

// ---- the page ------------------------------------------------------------------------------------------------------------------------------------------------------------------

const within = (a, b, tol = 0.5) => a[0] >= b[0] - tol && a[1] >= b[1] - tol && a[2] <= b[2] + tol && a[3] <= b[3] + tol;
const keyOf = (page, bbox, rows, cols, ys, xs) => crypto.createHash('sha256').update([page, bbox.map(v => v.toFixed(2)).join(','), `${rows}x${cols}`, ys.map(v => v.toFixed(2)).join(','), xs.map(v => v.toFixed(2)).join(',')].join('|')).digest('hex').slice(0, 12);

/** categorical, rule-derived (design 3.10): HIGH = ruled, all four frame edges >= edgeCoverage, no non-rectangular merge, no overflow word, no nested-block flag; MEDIUM = ruled with an open frame / a nested-block flag / overflow, RULED_ROWS_ONLY, banded ALIGNMENT; LOW = ALIGNMENT alone */
function confidenceOf(t, th) {
  if (t.source === 'RULED') {
    const open = Object.entries(t.frameEdges).filter(([, v]) => v < th.edgeCoverage).map(([k]) => k); const basis = ['ruled grid']; const bad = [];
    if (open.length) bad.push(`open frame edge(s): ${open.join(', ')}`); if (t.flags.includes('NON_RECTANGULAR_MERGE')) bad.push('non-rectangular merge'); if (t.flags.includes('NESTED_OR_REFINED_GRID')) bad.push('nested or refined grid possible'); if (t.flags.includes('WORD_OVERFLOW')) bad.push('a word overflows its cell');
    return bad.length ? { confidence: open.length > 1 || t.flags.includes('NON_RECTANGULAR_MERGE') ? 'LOW' : 'MEDIUM', confidenceBasis: [...basis, ...bad] } : { confidence: 'HIGH', confidenceBasis: [...basis, 'all four frame edges covered', 'no ambiguity flag'] };
  }
  if (t.source === 'RULED_ROWS_ONLY') return { confidence: 'MEDIUM', confidenceBasis: ['row boundaries are rules', 'column boundaries are gutter midpoints (not cell edges)'] };
  return t.banded ? { confidence: 'MEDIUM', confidenceBasis: ['alignment', 'regular shading bands give the row extents'] } : { confidence: 'LOW', confidenceBasis: ['alignment only: no rule, no regular fill'] };
}

/**
 * ONE page: { page, elements (#436 scanPageSvg elements), words (parseBboxXml words), thresholds } ->
 * { tables, regions, regionRows, textColumns, unsupported, counts } -- the page body of the contract (design section 2). A page with nothing found is `tables: []` etc. (a measured zero). An ambiguous region gets the AMBIGUITY, never a guessed grid.
 */
function analyzePage({ page = 1, elements = [], words = [], thresholds = DEFAULT_THRESHOLDS }) {
  const th = thresholds; const rules = ruleSegments(elements, th); const unsupported = [];
  if (rules.droppedShort >= th.shortSegmentFlagMin) unsupported.push({ flag: 'SHORT_SEGMENT_BORDERS_POSSIBLE', detail: `${rules.droppedShort} short axis-aligned segments (< ${th.minRuleLenPt} pt) were not read as rules` });
  const { grids, looseH } = gridFromRules(rules, th, rules.shading);
  const tables = []; const regions = []; const used = new Set();
  const wordsOf = (bbox, extra = 0) => words.map((w, i) => [w, i]).filter(([w]) => { const [cx, cy] = wordCentre(w); return cx >= bbox[0] - extra && cx <= bbox[2] + extra && cy >= bbox[1] - extra && cy <= bbox[3] + extra; });
  for (const g of grids) {
    if (g.tooMany) { unsupported.push({ flag: 'TOO_MANY_CELLS', detail: `${g.rows} x ${g.cols} cells exceed ${th.maxCellsPerTable}` }); continue; }
    const inside = wordsOf(g.bbox, 0.5); inside.forEach(([, i]) => used.add(i)); const assigned = assignWords(inside.map(x => x[0]), g.cells, th);
    const cells = g.cells.map((c, ci) => ({ id: null, r0: c.r0, c0: c.c0, rowSpan: c.rowSpan, colSpan: c.colSpan, bboxPt: c.bbox.map(r2), fill: c.fill, words: [], textLines: 0, _i: ci }));
    inside.forEach(([w], k) => { const a = assigned[k]; if (a.cell !== null) cells[a.cell].words.push({ text: w.text, bboxPt: [w.xMin, w.yMin, w.xMax, w.yMax].map(r2), overflow: a.overflow, ...(a.overflow ? { overflowPt: a.overflowPt } : {}), ...(a.verticalSlackPt[0] > 0.5 || a.verticalSlackPt[1] > 0.5 ? { verticalSlackPt: a.verticalSlackPt } : {}) }); });
    const flags = [...g.flags]; const ow = cells.flatMap(c => c.words.filter(w => w.overflow)); if (ow.length) flags.push('WORD_OVERFLOW');
    const overflowMaxPt = ow.length ? { x: Math.max(...ow.map(w => Math.max(w.overflowPt[0], w.overflowPt[2]))), y: Math.max(...ow.map(w => Math.max(w.overflowPt[1], w.overflowPt[3]))), words: ow.length } : null;
    const slack = cells.flatMap(c => c.words.filter(w => w.verticalSlackPt)); const fontBoxSlackMaxPt = slack.length ? { top: Math.max(...slack.map(w => w.verticalSlackPt[0])), bottom: Math.max(...slack.map(w => w.verticalSlackPt[1])), words: slack.length } : null;
    cells.forEach(c => { c.textLines = textLines(c.words.map(w => ({ yMin: w.bboxPt[1], yMax: w.bboxPt[3], xMin: w.bboxPt[0], xMax: w.bboxPt[2] })), th).length; });
    if (g.cells.length < 2) { regions.push({ kind: 'BOX', bboxPt: g.bbox.map(r2), textLines: cells[0] ? cells[0].textLines : 0, words: cells[0] ? cells[0].words : [] }); continue; }
    tables.push({ source: 'RULED', bbox: g.bbox, rows: g.rows, cols: g.cols, rowBoundaries: g.rowBoundaries, colBoundaries: g.colBoundaries, frameEdges: Object.fromEntries(Object.entries(g.frameEdges).map(([k, v]) => [k, r2(v)])), cells, alignment: null, flags, parentCell: null, ...(g.nestedBlockBbox ? { nestedBlockBboxPt: g.nestedBlockBbox.map(r2) } : {}), ...(overflowMaxPt ? { overflowMaxPt } : {}), ...(fontBoxSlackMaxPt ? { fontBoxSlackMaxPt } : {}), ys: g.ys, xs: g.xs });
  }
  // rows from rules only (T5): >= 2 horizontal rules of about the same extent that belong to no grid, with a multi-column text block between them
  const byExtent = []; for (const s of looseH) { const grp = byExtent.find(x => Math.abs(x.x0 - s.x0) <= 2 * th.clusterPt && Math.abs(x.x1 - s.x1) <= 2 * th.clusterPt); if (grp) grp.segs.push(s); else byExtent.push({ x0: s.x0, x1: s.x1, segs: [s] }); }
  for (const grp of byExtent) {
    const ys = clusterValues(grp.segs.map(s => s.y), th.clusterPt); if (ys.length < 2) continue;
    const bbox = [grp.x0, ys[0], grp.x1, ys[ys.length - 1]]; const inside = wordsOf([bbox[0], bbox[1] - th.lineTolPt * 4, bbox[2], bbox[3]], 0).filter(([w]) => wordCentre(w)[1] >= bbox[1] - 1 && wordCentre(w)[1] <= bbox[3] + 1); if (inside.length < 2) continue;
    const ws = inside.map(x => x[0]); const col = columnsFromWords(ws, th); if (col.columns < 2 || col.lines < 2) continue;
    inside.forEach(([, i]) => used.add(i));
    const xsB = [grp.x0, ...col.boundaries, grp.x1]; const cells = []; const wa = ws.map(w => ({ w, r: ys.findIndex((y, k) => k < ys.length - 1 && wordCentre(w)[1] >= y && wordCentre(w)[1] <= ys[k + 1]), c: xsB.findIndex((x, k) => k < xsB.length - 1 && wordCentre(w)[0] >= x && wordCentre(w)[0] <= xsB[k + 1]) }));
    for (let r = 0; r < ys.length - 1; r += 1) for (let c = 0; c < xsB.length - 1; c += 1) { const cw = wa.filter(x => x.r === r && x.c === c).map(x => ({ text: x.w.text, bboxPt: [x.w.xMin, x.w.yMin, x.w.xMax, x.w.yMax].map(r2), overflow: false })); cells.push({ id: null, r0: r, c0: c, rowSpan: 1, colSpan: 1, bboxPt: [xsB[c], ys[r], xsB[c + 1], ys[r + 1]].map(r2), fill: null, words: cw, textLines: textLines(cw.map(w => ({ yMin: w.bboxPt[1], yMax: w.bboxPt[3], xMin: w.bboxPt[0], xMax: w.bboxPt[2] })), th).length }); }
    tables.push({ source: 'RULED_ROWS_ONLY', bbox, rows: ys.length - 1, cols: xsB.length - 1, rowBoundaries: ys.map(y => ({ ptY: r2(y), kind: 'rule', ruleWidthPt: r2(Math.max(...grp.segs.filter(s => Math.abs(s.y - y) <= th.clusterPt).map(s => s.w || 0))) })),
      colBoundaries: [{ ptX: r2(grp.x0), kind: 'rule-extent' }, ...col.boundaries.map((b, k) => ({ ptX: b, kind: 'gutter-midpoint', gutterPt: col.gutters[k] })), { ptX: r2(grp.x1), kind: 'rule-extent' }], frameEdges: null, cells, alignment: alignmentOf(ws, col.boundaries, th), flags: ['ROW_BOUNDARIES_FROM_RULES_ONLY', ...(col.lines > ys.length - 1 ? ['ROW_BOUNDARY_AMBIGUOUS'] : [])], parentCell: null, ys, xs: xsB });
  }
  // borderless blocks (T3, T4, T6, T13): the words that belong to no ruled table / box, split into vertical blocks
  const textColumns = []; const rest = words.map((w, i) => [w, i]).filter(([, i]) => !used.has(i)); const lines = textLines(rest.map(x => x[0]), th);
  const pitch = median(lines.slice(1).map((l, i) => l.yc - lines[i].yc)); const blocks = []; let cur = [];
  lines.forEach((l, i) => { if (i > 0 && pitch && l.yc - lines[i - 1].yc > th.blockGapFactor * pitch) { blocks.push(cur); cur = []; } cur.push(l); }); if (cur.length) blocks.push(cur);
  for (const blk of blocks) {
    if (blk.length < th.minBlockLines) continue; const ws = blk.flatMap(l => l.words); const col = columnsFromWords(ws, th); if (col.columns < 2) continue;
    const bbox = [Math.min(...ws.map(w => w.xMin)), Math.min(...ws.map(w => w.yMin)), Math.max(...ws.map(w => w.xMax)), Math.max(...ws.map(w => w.yMax))];
    const bands = rules.shading.filter(s => s.bbox[3] > bbox[1] && s.bbox[1] < bbox[3] && s.bbox[2] - s.bbox[0] >= 0.8 * (bbox[2] - bbox[0]));
    const centres = bands.map(b => (b.bbox[1] + b.bbox[3]) / 2).sort((a, b) => a - b); const gaps = centres.slice(1).map((c, i) => c - centres[i]);
    const regular = bands.length >= 2 && gaps.every(g => Math.abs(g - gaps[0]) <= th.clusterPt * 2) && blk.every(l => bands.some(b => l.yc >= b.bbox[1] && l.yc <= b.bbox[3]) || (gaps[0] && [...centres.slice(1).map((c, i) => (c + centres[i]) / 2), centres[0] - gaps[0] / 2, centres[centres.length - 1] + gaps[0] / 2].some(m => Math.abs(l.yc - m) <= th.lineTolPt)));
    const alignment = alignmentOf(ws, col.boundaries, th);
    const colB = col.boundaries.map((b, k) => ({ ptX: b, kind: 'gutter-midpoint', gutterPt: col.gutters[k] }));
    const A = ws.filter(w => wordCentre(w)[0] < col.boundaries[0]); const Bw = ws.filter(w => wordCentre(w)[0] > col.boundaries[0]); const la = textLines(A, th); const lb = textLines(Bw, th);
    const evidence = { baselineMatch: r2(la.filter(x => lb.some(y => Math.abs(y.yc - x.yc) <= 1.0)).length / Math.max(1, la.length)), wordsPerLine: r2(ws.length / blk.length / col.columns), textLines: blk.length };
    if (bands.length >= 2 && regular) {
      tables.push({ source: 'ALIGNMENT', banded: true, bbox, rows: blk.length, cols: col.columns, rowBoundaries: bands.flatMap(b => [{ ptY: r2(b.bbox[1]), kind: 'band-edge' }, { ptY: r2(b.bbox[3]), kind: 'band-edge' }]), colBoundaries: colB, frameEdges: null, cells: [], alignment, flags: ['ROW_BOUNDARY_AMBIGUOUS'], parentCell: null, bandsPt: bands.map(b => [b.bbox[1], b.bbox[3]].map(r2)), ys: [], xs: [] });
      rest.forEach(([w, i]) => { if (ws.includes(w)) used.add(i); });
    } else textColumns.push({ bboxPt: bbox.map(r2), columns: col.columns, gutters: col.gutters, boundaries: colB, alignment, kind: 'AMBIGUOUS_TABLE_OR_COLUMNS', evidence, flags: blk.length > 1 ? ['ROW_BOUNDARY_AMBIGUOUS'] : [] });
  }
  // reading order, ids, nesting, confidence, keys
  tables.sort((a, b) => a.bbox[1] - b.bbox[1] || a.bbox[0] - b.bbox[0]);
  tables.forEach((t, k) => { t.id = `p${page}-t${k}`; });
  for (const t of tables) for (const p of tables) { if (p === t || p.source !== 'RULED') continue; const c = p.cells.find(x => within(t.bbox, x.bboxPt, th.clusterPt)); if (c && (p.bbox[2] - p.bbox[0]) > (t.bbox[2] - t.bbox[0])) { t.parentCell = { table: p.id, cell: `${p.id}-c${p.cells.indexOf(c)}` }; } }
  for (const t of tables) { t.cells.forEach((c, i) => { c.id = `${t.id}-c${i}`; delete c._i; }); Object.assign(t, confidenceOf(t, th)); t.key = keyOf(page, t.bbox, t.rows, t.cols, t.ys, t.xs); t.bboxPt = t.bbox.map(r2); delete t.bbox; delete t.ys; delete t.xs; delete t.banded; }
  regions.sort((a, b) => a.bboxPt[1] - b.bboxPt[1] || a.bboxPt[0] - b.bboxPt[0]); regions.forEach((r, k) => { r.id = `p${page}-b${k}`; });
  const regionRows = []; const placed = new Set();
  for (const r of regions) { if (placed.has(r.id)) continue; const row = regions.filter(o => !placed.has(o.id) && Math.abs(o.bboxPt[1] - r.bboxPt[1]) <= th.clusterPt && Math.abs(o.bboxPt[3] - r.bboxPt[3]) <= th.clusterPt); if (row.length >= 2) { row.forEach(o => placed.add(o.id)); regionRows.push({ regions: row.sort((a, b) => a.bboxPt[0] - b.bboxPt[0]).map(o => o.id), topPt: r.bboxPt[1], bottomPt: r.bboxPt[3] }); } }
  if (tables.length > th.maxTablesPerPage) { unsupported.push({ flag: 'TOO_MANY_TABLES', detail: `${tables.length} tables exceed ${th.maxTablesPerPage}` }); tables.length = th.maxTablesPerPage; }
  return { tables, regions, regionRows, textColumns, unsupported, counts: { tables: tables.length, regions: regions.length, textColumns: textColumns.length, rulesH: rules.h.length, rulesV: rules.v.length, shadingBands: rules.shading.length, droppedShortSegments: rules.droppedShort } };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, ruleSegments, clusterValues, covered, gridFromRules, nestedBlock, assignWords, textLines, columnsFromWords, alignmentOf, confidenceOf, analyzePage };
