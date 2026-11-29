'use strict';

/**
 * GH #462 U1 (design: docs/GH462-U0-VISUAL-DIFF-DESIGN-20261123.md sections 2-4, 7): the PURE core of `pdf_compare_pages` -- page pairing, the page frame check, the raster mismatch, blocks -> regions,
 * the region kinds, a POSITION-tie-broken word LCS, the page-offset estimate, the two-pass (identity + aligned) comparison, the colour difference, the categorical confidence, the verdicts and the human
 * diff image. NO process is spawned, nothing is read from disk or the network: rasters (readPnm results) and word lists (`pdftotext -bbox-layout` words, pt, y down) come in, plain objects go out.
 *
 * Every number marked (start) in DEFAULT_THRESHOLDS is a PROPOSAL (design 0.2 / 6): the synthetic U0c probe bounds what the machinery does on KNOWN single alterations; the noise floor of a REAL
 * DOCX-render-vs-reference pair is the dispatcher's DS step. The thresholds are always ECHOED in the result and can be overridden within the bounds below -- never silently.
 *
 * Measured facts this code stands on (U0c, poppler 26.01.0): the pure raster path has a ZERO noise floor on an identical pair; a one-line edit is only ~0.1-0.2 % of a page, so a page verdict is NEVER a
 * ratio threshold (it is "regions exist or the text differs"); a plain LCS leaves a `moved` false positive on repeated words (P9) -> the pairing is tie-broken by POSITION; the median of the matched
 * word-centre deltas recovers a page offset exactly (P6).
 */

const DEFAULT_THRESHOLDS = Object.freeze({
  sizeTolPt: 0.5,          // (start) page size difference still comparable
  pixelTol: 24,            // (start) per-pixel max channel delta above which a pixel mismatches (0..255)
  blockPt: 8,              // (start) the block edge, pt
  blockTol: 0.04,          // (start) mismatching-pixel fraction above which a block is different
  mergeGapBlocks: 1,       // (start) blocks bridged when merging into regions
  minRegionBlocks: 2,      // (start) a smaller region is dropped AND counted in droppedSpecks
  posTolPt: 1.0,           // (start) a matched word moved by more than this (offset removed) is `moved`
  wordCap: 2000,           // (start) words per page side (the LCS is O(n*m): 2000 x 2000 ~ 24 MB; the design's 5000 would need ~150 MB -- a U1 finding)
  listCap: 200,            // (start) entries per text list in the result
  colourTolE: 6,           // (start) deltaE76 above which two ink colours differ
  inkWhiteTol: 24,         // (start) a pixel is INK when its darkest channel is below 255 - this
  minAnchors: 8,           // (start) matched word pairs needed to estimate the page offset
  madTolPt: 1.5,           // (start) the largest MAD of the offset still called ESTIMABLE
  noiseRatio: 0,           // the mismatch-ratio noise floor; 0 until the real-pair LIVE step measures it
  maxDroppedSpecks: 0,     // (start) specks tolerated before a page stops being MATCH_WITHIN_NOISE
  allowUnpaired: false,
});
const BOUNDS = Object.freeze({
  sizeTolPt: [0, 10], pixelTol: [0, 255], blockPt: [2, 64], blockTol: [0, 1], mergeGapBlocks: [0, 4], minRegionBlocks: [1, 100], posTolPt: [0, 50], wordCap: [1, 5000], listCap: [1, 5000],
  colourTolE: [0, 100], inkWhiteTol: [0, 254], minAnchors: [2, 1000], madTolPt: [0, 50], noiseRatio: [0, 1], maxDroppedSpecks: [0, 100000],
});
/** { ok, thresholds } | { ok:false, reason } -- an unknown key, a non-number or an out-of-bounds value is a refusal (BAD_REQUEST upstream), never clamped */
function resolveThresholds(overrides) {
  const out = { ...DEFAULT_THRESHOLDS };
  if (overrides === undefined || overrides === null) return { ok: true, thresholds: Object.freeze(out) };
  if (typeof overrides !== 'object' || Array.isArray(overrides)) return { ok: false, reason: 'thresholds must be an object' };
  for (const [k, v] of Object.entries(overrides)) {
    if (k === 'allowUnpaired') { if (typeof v !== 'boolean') return { ok: false, reason: 'thresholds.allowUnpaired must be a boolean' }; out[k] = v; continue; }
    if (!Object.prototype.hasOwnProperty.call(BOUNDS, k)) return { ok: false, reason: `thresholds.${k} is not a known threshold` };
    const [lo, hi] = BOUNDS[k];
    if (typeof v !== 'number' || !Number.isFinite(v) || v < lo || v > hi) return { ok: false, reason: `thresholds.${k} must be a number ${lo}..${hi}` };
    if (['pixelTol', 'mergeGapBlocks', 'minRegionBlocks', 'wordCap', 'listCap', 'minAnchors', 'maxDroppedSpecks', 'inkWhiteTol'].includes(k) && !Number.isInteger(v)) return { ok: false, reason: `thresholds.${k} must be an integer` };
    out[k] = v;
  }
  return { ok: true, thresholds: Object.freeze(out) };
}

// ---- pairing ----------------------------------------------------------------------------------------------------------------------------------------------------------

const isPageList = (a, max) => Array.isArray(a) && a.every((n, i) => Number.isInteger(n) && n >= 1 && n <= max && (i === 0 || n > a[i - 1]));
/** pairs of [referencePage, candidatePage] (1-based); the default is IDENTITY, never a similarity guess */
function pairPages({ referenceCount, candidateCount, pages, pageMap, allowUnpaired }) {
  const bad = (code, reason) => ({ ok: false, code, reason });
  if (!Number.isInteger(referenceCount) || !Number.isInteger(candidateCount) || referenceCount < 1 || candidateCount < 1) return bad('BAD_REQUEST', 'page counts must be positive integers');
  if (pageMap !== undefined && pages !== undefined) return bad('BAD_REQUEST', 'give pages OR pageMap, not both');
  if (pageMap !== undefined) {
    if (!Array.isArray(pageMap) || pageMap.length === 0 || pageMap.some(p => !Array.isArray(p) || p.length !== 2 || !p.every(Number.isInteger))) return bad('BAD_REQUEST', 'pageMap must be a non-empty array of [referencePage, candidatePage] integer pairs');
    const seenR = new Set(); const seenC = new Set();
    for (const [r, c] of pageMap) {
      if (r < 1 || r > referenceCount || c < 1 || c > candidateCount) return bad('PAIR_PAGE_OUT_OF_RANGE', `pageMap pair [${r}, ${c}] is outside the reference 1..${referenceCount} / candidate 1..${candidateCount}`);
      if (seenR.has(r) || seenC.has(c)) return bad('BAD_REQUEST', `pageMap pages must be unique on both sides (repeated: ${seenR.has(r) ? `reference ${r}` : `candidate ${c}`})`);
      seenR.add(r); seenC.add(c);
    }
    return { ok: true, pairs: pageMap.map(([r, c]) => [r, c]), unpaired: { reference: [], candidate: [] } };
  }
  if (pages !== undefined && !isPageList(pages, referenceCount)) return bad('BAD_REQUEST', `pages must be ascending unique integers within 1..${referenceCount}`);
  if (referenceCount !== candidateCount && !allowUnpaired) return bad('PAGE_COUNT_MISMATCH', `the reference has ${referenceCount} pages, the candidate ${candidateCount}; give a pageMap or allow unpaired pages`);
  const selected = pages || Array.from({ length: referenceCount }, (_v, i) => i + 1);
  const pairs = selected.filter(n => n <= candidateCount).map(n => [n, n]);
  const usedC = new Set(pairs.map(p => p[1]));
  return { ok: true, pairs, unpaired: { reference: selected.filter(n => n > candidateCount), candidate: pages ? [] : Array.from({ length: candidateCount }, (_v, i) => i + 1).filter(n => !usedC.has(n)) } };
}

/** frames are { widthPt, heightPt, rotation } as the RASTER sees them (MediaBox + /Rotate); no resampling is ever offered, so a size beyond the tolerance is NOT comparable */
function frameCheck(ref, cand, tol) {
  const scale = { x: cand.widthPt / ref.widthPt, y: cand.heightPt / ref.heightPt };
  if ((ref.rotation || 0) !== (cand.rotation || 0)) return { comparable: false, code: 'PAGE_ROTATION_MISMATCH', scale };
  if (Math.abs(cand.widthPt - ref.widthPt) > tol || Math.abs(cand.heightPt - ref.heightPt) > tol) return { comparable: false, code: 'PAGE_SIZE_MISMATCH', scale };
  return { comparable: true, scale };
}

// ---- raster mismatch -> blocks -> regions -----------------------------------------------------------------------------------------------------------------------------

const chOf = (img, o, c) => (img.ch === 3 ? img.data[o + c] : img.data[o]);
/** compare a(x, y) with b(x + sx, y + sy) on the area both cover; delta = the largest channel difference; mismatch when delta > tol. `mask` / `delta` are in A's frame. */
function mismatchMask(a, b, tol, shift = { x: 0, y: 0 }) {
  const sx = shift.x | 0; const sy = shift.y | 0;
  const x0 = Math.max(0, -sx); const x1 = Math.min(a.w, b.w - sx); const y0 = Math.max(0, -sy); const y1 = Math.min(a.h, b.h - sy);
  const mask = new Uint8Array(a.w * a.h); const delta = new Uint8Array(a.w * a.h);
  let count = 0; let maxDelta = 0; let area = 0;
  if (x1 > x0 && y1 > y0) {
    area = (x1 - x0) * (y1 - y0);
    for (let y = y0; y < y1; y += 1) for (let x = x0; x < x1; x += 1) {
      const oa = (y * a.w + x) * a.ch; const ob = ((y + sy) * b.w + (x + sx)) * b.ch; let d = 0;
      for (let c = 0; c < 3; c += 1) { const v = Math.abs(chOf(a, oa, c) - chOf(b, ob, c)); if (v > d) d = v; }
      delta[y * a.w + x] = d; if (d > maxDelta) maxDelta = d;
      if (d > tol) { mask[y * a.w + x] = 1; count += 1; }
    }
  }
  return { w: a.w, h: a.h, mask, delta, count, area, ratio: area ? count / area : 0, maxDelta, common: { x0, y0, x1, y1 }, sizeDiff: a.w !== b.w || a.h !== b.h ? { a: [a.w, a.h], b: [b.w, b.h] } : null };
}
/** hot blocks (mismatch fraction > blockTol) merged by 8-neighbourhood (+ gap) -> { regions:[{ x0, y0, x1, y1, blocks, mismatchPx, areaPx, mismatchRatio, meanDelta, maxDelta }], droppedSpecks } -- px, x1 / y1 exclusive */
function regionsFromMask(mm, blockPx, blockTol, gap, minBlocks) {
  const bw = Math.ceil(mm.w / blockPx); const bh = Math.ceil(mm.h / blockPx); const hot = new Uint8Array(bw * bh);
  for (let by = 0; by < bh; by += 1) for (let bx = 0; bx < bw; bx += 1) {
    let n = 0; let tot = 0;
    for (let y = by * blockPx; y < Math.min(mm.h, (by + 1) * blockPx); y += 1) for (let x = bx * blockPx; x < Math.min(mm.w, (bx + 1) * blockPx); x += 1) { tot += 1; n += mm.mask[y * mm.w + x]; }
    if (tot > 0 && n / tot > blockTol) hot[by * bw + bx] = 1;
  }
  const seen = new Uint8Array(bw * bh); const regions = []; let droppedSpecks = 0;
  for (let i = 0; i < hot.length; i += 1) {
    if (!hot[i] || seen[i]) continue;
    const stack = [i]; seen[i] = 1; let bx0 = bw; let by0 = bh; let bx1 = 0; let by1 = 0; let blocks = 0;
    while (stack.length) {
      const cur = stack.pop(); const cx = cur % bw; const cy = (cur - cx) / bw; blocks += 1;
      bx0 = Math.min(bx0, cx); by0 = Math.min(by0, cy); bx1 = Math.max(bx1, cx); by1 = Math.max(by1, cy);
      for (let dy = -1 - gap; dy <= 1 + gap; dy += 1) for (let dx = -1 - gap; dx <= 1 + gap; dx += 1) {
        const nx = cx + dx; const ny = cy + dy; if (nx < 0 || ny < 0 || nx >= bw || ny >= bh) continue;
        const j = ny * bw + nx; if (hot[j] && !seen[j]) { seen[j] = 1; stack.push(j); }
      }
    }
    if (blocks < minBlocks) { droppedSpecks += 1; continue; }
    const r = { x0: bx0 * blockPx, y0: by0 * blockPx, x1: Math.min(mm.w, (bx1 + 1) * blockPx), y1: Math.min(mm.h, (by1 + 1) * blockPx), blocks };
    let n = 0; let sum = 0; let mx = 0;
    for (let y = r.y0; y < r.y1; y += 1) for (let x = r.x0; x < r.x1; x += 1) { if (mm.mask[y * mm.w + x]) { n += 1; const d = mm.delta[y * mm.w + x]; sum += d; if (d > mx) mx = d; } }
    r.mismatchPx = n; r.areaPx = (r.x1 - r.x0) * (r.y1 - r.y0); r.mismatchRatio = r.areaPx ? n / r.areaPx : 0; r.meanDelta = n ? sum / n : 0; r.maxDelta = mx;
    regions.push(r);
  }
  return { regions, droppedSpecks };
}

// ---- region kinds, colour -----------------------------------------------------------------------------------------------------------------------------------------------

/** sRGB (0..255) -> CIE Lab (D65) */
function labOf([r, g, b]) {
  const lin = v => { const c = v / 255; return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4; };
  const R = lin(r); const G = lin(g); const B = lin(b);
  const X = (R * 0.4124564 + G * 0.3575761 + B * 0.1804375) / 0.95047; const Y = R * 0.2126729 + G * 0.7151522 + B * 0.072175; const Z = (R * 0.0193339 + G * 0.119192 + B * 0.9503041) / 1.08883;
  const f = t => (t > 216 / 24389 ? Math.cbrt(t) : (24389 / 27 * t + 16) / 116);
  return [116 * f(Y) - 16, 500 * (f(X) - f(Y)), 200 * (f(Y) - f(Z))];
}
const deltaE76 = (a, b) => { const la = labOf(a); const lb = labOf(b); return Math.hypot(la[0] - lb[0], la[1] - lb[1], la[2] - lb[2]); };

/** the ink mask + mean colour of a region of one image (the image read at +shift); ink = the darkest channel below 255 - inkWhiteTol */
function inkOf(img, r, shift, inkWhiteTol) {
  const w = r.x1 - r.x0; const h = r.y1 - r.y0; const mask = new Uint8Array(w * h); let n = 0; const sum = [0, 0, 0];
  for (let y = 0; y < h; y += 1) for (let x = 0; x < w; x += 1) {
    const px = r.x0 + x + shift.x; const py = r.y0 + y + shift.y; if (px < 0 || py < 0 || px >= img.w || py >= img.h) continue;
    const o = (py * img.w + px) * img.ch; const rr = chOf(img, o, 0); const gg = chOf(img, o, 1); const bb = chOf(img, o, 2);
    if (Math.min(rr, gg, bb) < 255 - inkWhiteTol) { mask[y * w + x] = 1; n += 1; sum[0] += rr; sum[1] += gg; sum[2] += bb; }
  }
  return { mask, n, mean: n ? sum.map(v => Math.round(v / n)) : null };
}
function iouOf(a, b) { let inter = 0; let uni = 0; for (let i = 0; i < a.length; i += 1) { if (a[i] || b[i]) uni += 1; if (a[i] && b[i]) inter += 1; } return uni ? inter / uni : 1; }

/** the kind and the colour of ONE region: the candidate is read at `shift` (the identity pass 0, the aligned pass the integer offset) */
function describeRegion(ref, cand, r, shift, th, dpi) {
  const a = inkOf(ref, r, { x: 0, y: 0 }, th.inkWhiteTol); const b = inkOf(cand, r, shift, th.inkWhiteTol);
  const de = a.mean && b.mean ? deltaE76(a.mean, b.mean) : null;
  const colour = { source: 'raster', refMeanRgb: a.mean, candMeanRgb: b.mean, deltaE76: de === null ? null : Number(de.toFixed(2)) };
  let kind; let iou = iouOf(a.mask, b.mask);
  if (a.n > 0 && b.n <= 0.1 * a.n) kind = 'ink-only-in-reference';
  else if (b.n > 0 && a.n <= 0.1 * b.n) kind = 'ink-only-in-candidate';
  else if (a.n === 0 && b.n === 0) kind = 'mixed';
  else if (iou >= 0.9) kind = de !== null && de > th.colourTolE ? 'colour-only' : 'mixed';
  else {
    kind = 'mixed';
    const R = Math.min(12, Math.max(2, Math.ceil(th.blockPt / 72 * dpi) * 2)); let best = { iou, dx: 0, dy: 0 };
    for (let dy = -R; dy <= R; dy += 1) for (let dx = -R; dx <= R; dx += 1) { if (!dx && !dy) continue; const s = inkOf(cand, r, { x: shift.x + dx, y: shift.y + dy }, th.inkWhiteTol); const v = iouOf(a.mask, s.mask); if (v > best.iou) best = { iou: v, dx, dy }; }
    if (best.iou >= 0.9) { kind = 'ink-shifted'; iou = best.iou; colour.shiftPx = [best.dx, best.dy]; }
  }
  return { kind, colour, inkIou: Number(iou.toFixed(3)) };
}

// ---- text: a position-tie-broken LCS, the page offset, the text difference ---------------------------------------------------------------------------------------------------

const centreOf = w => [(w.xMin + w.xMax) / 2, (w.yMin + w.yMax) / 2];
/**
 * LCS over the word texts that, among EQUAL-length alignments, picks the one with the smallest total centre distance (pt). MEASURED NECESSARY (U0c P9): a plain sequence LCS pairs a repeated word with the
 * wrong occurrence and leaves `moved` false positives. DP over (len, -cost) lexicographically; Uint16 lengths + Float32 costs keep 2000 x 2000 words near 24 MB.
 */
function lcsPositional(ref, cand) {
  const n = ref.length; const m = cand.length; const W = m + 1;
  const len = new Uint16Array((n + 1) * W); const cost = new Float32Array((n + 1) * W);
  const dist = (i, j) => { const a = centreOf(ref[i]); const b = centreOf(cand[j]); return Math.hypot(a[0] - b[0], a[1] - b[1]); };
  const better = (l1, c1, l2, c2) => (l1 !== l2 ? l1 > l2 : c1 < c2);
  for (let i = n - 1; i >= 0; i -= 1) for (let j = m - 1; j >= 0; j -= 1) {
    const k = i * W + j; let bl = len[(i + 1) * W + j]; let bc = cost[(i + 1) * W + j];
    const l2 = len[i * W + j + 1]; const c2 = cost[i * W + j + 1]; if (better(l2, c2, bl, bc)) { bl = l2; bc = c2; }
    if (ref[i].text === cand[j].text) { const l3 = len[(i + 1) * W + j + 1] + 1; const c3 = cost[(i + 1) * W + j + 1] + dist(i, j); if (better(l3, c3, bl, bc)) { bl = l3; bc = c3; } }
    len[k] = bl; cost[k] = bc;
  }
  const pairs = []; const missing = []; const extra = []; let i = 0; let j = 0;
  while (i < n && j < m) {
    const k = i * W + j;
    if (ref[i].text === cand[j].text && len[k] === len[(i + 1) * W + j + 1] + 1 && Math.abs(cost[k] - (cost[(i + 1) * W + j + 1] + dist(i, j))) < 1e-3) { pairs.push([i, j]); i += 1; j += 1; }
    else if (len[k] === len[(i + 1) * W + j] && Math.abs(cost[k] - cost[(i + 1) * W + j]) < 1e-3) { missing.push(i); i += 1; }
    else { extra.push(j); j += 1; }
  }
  while (i < n) { missing.push(i); i += 1; } while (j < m) { extra.push(j); j += 1; }
  return { pairs, missing, extra };
}
const median = a => { if (!a.length) return null; const s = [...a].sort((x, y) => x - y); const k = s.length >> 1; return s.length % 2 ? s[k] : (s[k - 1] + s[k]) / 2; };
/** the page offset (candidate - reference, pt, text frame: y DOWN) from the matched pairs: the median of the centre deltas + the MAD per axis; ESTIMABLE only with enough anchors AND a tight MAD */
function estimateOffset(ref, cand, pairs, th) {
  if (pairs.length < th.minAnchors) return { status: 'NOT_ESTIMABLE', reason: `too-few-anchors:${pairs.length}<${th.minAnchors}`, anchors: pairs.length, dx: 0, dy: 0 };
  const dx = pairs.map(([i, j]) => centreOf(cand[j])[0] - centreOf(ref[i])[0]); const dy = pairs.map(([i, j]) => centreOf(cand[j])[1] - centreOf(ref[i])[1]);
  const mx = median(dx); const my = median(dy); const madX = median(dx.map(v => Math.abs(v - mx))); const madY = median(dy.map(v => Math.abs(v - my)));
  if (madX > th.madTolPt || madY > th.madTolPt) return { status: 'NOT_ESTIMABLE', reason: `scattered:mad=${madX.toFixed(2)},${madY.toFixed(2)}`, anchors: pairs.length, dx: 0, dy: 0, madX, madY };
  return { status: 'ESTIMABLE', anchors: pairs.length, dx: mx, dy: my, madX, madY };
}
const boxOf = w => [w.xMin, w.yMin, w.xMax, w.yMax];
/** the text difference of one page; the offset (when ESTIMABLE) is removed before `moved` is judged. Lists are capped (counts are not). */
function textDiff(ref, cand, th, pre) {
  if (!ref.length || !cand.length) return { status: 'UNSUPPORTED_NO_TEXT_LAYER', reason: !ref.length && !cand.length ? 'neither side has a text layer' : `${!ref.length ? 'reference' : 'candidate'} has no text layer`, matched: 0, missing: [], extra: [], moved: [], counts: { missing: 0, extra: 0, moved: 0 }, truncated: false, offset: null };
  if (ref.length > th.wordCap || cand.length > th.wordCap) return { status: 'TOO_LARGE', reason: `${ref.length} / ${cand.length} words exceed the cap ${th.wordCap}`, matched: 0, missing: [], extra: [], moved: [], counts: { missing: 0, extra: 0, moved: 0 }, truncated: false, offset: null };
  const l = pre || lcsPositional(ref, cand); const off = estimateOffset(ref, cand, l.pairs, th); const o = off.status === 'ESTIMABLE' ? off : { dx: 0, dy: 0 };
  const moved = [];
  for (const [i, j] of l.pairs) { const a = centreOf(ref[i]); const b = centreOf(cand[j]); const dx = b[0] - a[0] - o.dx; const dy = b[1] - a[1] - o.dy; if (Math.abs(dx) > th.posTolPt || Math.abs(dy) > th.posTolPt) moved.push({ text: ref[i].text, reference: boxOf(ref[i]), candidate: boxOf(cand[j]), dxPt: Number(dx.toFixed(2)), dyPt: Number(dy.toFixed(2)) }); }
  const miss = l.missing.map(i => ({ text: ref[i].text, reference: boxOf(ref[i]) })); const ext = l.extra.map(j => ({ text: cand[j].text, candidate: boxOf(cand[j]) }));
  const cap = th.listCap;
  return { status: 'COMPARED', matched: l.pairs.length, missing: miss.slice(0, cap), extra: ext.slice(0, cap), moved: moved.slice(0, cap), counts: { missing: miss.length, extra: ext.length, moved: moved.length }, truncated: miss.length > cap || ext.length > cap || moved.length > cap, offset: off, pairs: l.pairs };
}

// ---- confidence, verdicts ----------------------------------------------------------------------------------------------------------------------------------------------

const overlapsPt = (a, b, slack) => a[0] - slack < b[2] && a[2] + slack > b[0] && a[1] - slack < b[3] && a[3] + slack > b[1];
/** CATEGORICAL, rule-derived, never a probability: A = ratio >= 3 x noiseRatio, B = >= 2 blocks, C = a text difference overlaps OR the colour differs; HIGH = A&B&C, MEDIUM = A and (B or C), else LOW */
function confidenceOf(region, textEntries, th) {
  const A = region.mismatchRatio >= 3 * th.noiseRatio; const B = region.blocks >= 2;
  const textOverlap = textEntries.some(e => overlapsPt(e, region.bboxPt, th.blockPt));
  const colourDiff = !!region.colour && typeof region.colour.deltaE76 === 'number' && region.colour.deltaE76 > th.colourTolE;
  const C = textOverlap || colourDiff; const basis = [];
  if (A) basis.push('ratio>=3xnoise'); if (B) basis.push('blocks>=2'); if (textOverlap) basis.push('text-evidence'); if (colourDiff) basis.push('colour-evidence');
  return { confidence: A && B && C ? 'HIGH' : (A && (B || C) ? 'MEDIUM' : 'LOW'), confidenceBasis: basis };
}
/** the worst page verdict wins: NOT_COMPARABLE > DIFFERENT > MATCH_WITHIN_NOISE */
function documentVerdict(pageVerdicts) {
  if (!Array.isArray(pageVerdicts) || !pageVerdicts.length) return 'NOT_COMPARABLE';
  const rank = v => (String(v).startsWith('NOT_COMPARABLE') ? 2 : (v === 'DIFFERENT' ? 1 : (v === 'MATCH_WITHIN_NOISE' ? 0 : 2)));
  const worst = Math.max(...pageVerdicts.map(rank)); return worst === 2 ? 'NOT_COMPARABLE' : (worst === 1 ? 'DIFFERENT' : 'MATCH_WITHIN_NOISE');
}

// ---- one page, two passes ------------------------------------------------------------------------------------------------------------------------------------------------

/**
 * ref / cand = { img (readPnm), words ([{ text, xMin, yMin, xMax, yMax }] pt), frame ({ widthPt, heightPt, rotation }) }. Pass 1 = IDENTITY (what a human flipping between the pages sees); pass 2 = ALIGNED
 * (only when the text offset is ESTIMABLE): the candidate read at the INTEGER pixel part of the offset, no interpolation, the remainder reported as residualPt. A region that exists at identity and vanishes
 * after alignment is `page-offset`. The verdict is the IDENTITY verdict; `explainedByOffset` says the aligned pass is clean.
 */
function comparePage({ ref, cand, dpi, thresholds }) {
  const th = thresholds || DEFAULT_THRESHOLDS; const pxOfPt = pt => pt / 72 * dpi; const ptOfPx = px => px * 72 / dpi;
  const fc = frameCheck(ref.frame, cand.frame, th.sizeTolPt);
  const frame = { referenceSizePt: [ref.frame.widthPt, ref.frame.heightPt], candidateSizePt: [cand.frame.widthPt, cand.frame.heightPt], rotation: [ref.frame.rotation || 0, cand.frame.rotation || 0], scale: fc.scale, alignment: { status: 'NOT_RUN' } };
  if (!fc.comparable) return { verdict: `NOT_COMPARABLE:${fc.code}`, frame, pixel: null, regions: [], alignedRegions: [], text: null, explainedByOffset: false, droppedSpecks: 0 };
  const text = textDiff(ref.words || [], cand.words || [], th);
  frame.alignment = text.offset ? { status: text.offset.status, ...(text.offset.reason ? { reason: text.offset.reason } : {}), anchors: text.offset.anchors, offsetPt: [Number((text.offset.dx || 0).toFixed(3)), Number((text.offset.dy || 0).toFixed(3))], madPt: [text.offset.madX === undefined ? null : Number(text.offset.madX.toFixed(3)), text.offset.madY === undefined ? null : Number(text.offset.madY.toFixed(3))] } : { status: 'NOT_ESTIMABLE', reason: text.status === 'COMPARED' ? 'no offset' : text.status, anchors: 0, offsetPt: [0, 0], madPt: [null, null] };
  const blockPx = Math.max(2, Math.ceil(pxOfPt(th.blockPt)));
  const mm0 = mismatchMask(ref.img, cand.img, th.pixelTol); const r0 = regionsFromMask(mm0, blockPx, th.blockTol, th.mergeGapBlocks, th.minRegionBlocks);
  let aligned = null; let shift = { x: 0, y: 0 };
  if (text.offset && text.offset.status === 'ESTIMABLE') {
    shift = { x: Math.round(pxOfPt(text.offset.dx)), y: Math.round(pxOfPt(text.offset.dy)) };
    frame.alignment.shiftPx = [shift.x, shift.y]; frame.alignment.residualPt = [Number((text.offset.dx - ptOfPx(shift.x)).toFixed(3)), Number((text.offset.dy - ptOfPx(shift.y)).toFixed(3))];
    const mm1 = mismatchMask(ref.img, cand.img, th.pixelTol, shift); aligned = { mm: mm1, ...regionsFromMask(mm1, blockPx, th.blockTol, th.mergeGapBlocks, th.minRegionBlocks) };
  }
  const textEntries = [...text.missing.map(e => e.reference), ...text.extra.map(e => e.candidate), ...text.moved.flatMap(e => [e.reference, e.candidate])];
  // one region record: bbox / metrics, the kind + colour read at `at` (the candidate shift of the pass the region comes from), the text evidence and the categorical confidence
  const recordOf = (r, idx, at) => {
    const d = describeRegion(ref.img, cand.img, r, at, th, dpi);
    const out = { id: idx + 1, bboxPt: [ptOfPx(r.x0), ptOfPx(r.y0), ptOfPx(r.x1), ptOfPx(r.y1)].map(v => Number(v.toFixed(2))), areaPt2: Number((ptOfPx(r.x1 - r.x0) * ptOfPx(r.y1 - r.y0)).toFixed(1)), blocks: r.blocks, mismatchRatio: Number(r.mismatchRatio.toFixed(4)), meanDelta: Number(r.meanDelta.toFixed(1)), maxDelta: r.maxDelta, kind: d.kind, inkIou: d.inkIou, colour: d.colour };
    out.textEvidence = textEntries.filter(e => overlapsPt(e, out.bboxPt, th.blockPt)).length;
    Object.assign(out, confidenceOf(out, textEntries, th));
    out.px = [r.x0, r.y0, r.x1, r.y1];
    return out;
  };
  const regions = r0.regions.map((r, idx) => {
    const out = recordOf(r, idx, { x: 0, y: 0 });
    if (aligned) { out.persistsAfterAlignment = aligned.regions.some(a => a.x0 - blockPx < r.x1 && a.x1 + blockPx > r.x0 && a.y0 - blockPx < r.y1 && a.y1 + blockPx > r.y0); if (!out.persistsAfterAlignment) out.kind = 'page-offset'; }
    return out;
  });
  // what REMAINS after the alignment, as regions of their own (an identity region of a shifted page is often one big merged blob: the real change is told apart HERE)
  const alignedRegions = aligned ? aligned.regions.map((r, idx) => recordOf(r, idx, shift)) : [];
  const textClean = text.status !== 'COMPARED' || (text.counts.missing + text.counts.extra + text.counts.moved === 0);
  const clean = regions.length === 0 && textClean && r0.droppedSpecks <= th.maxDroppedSpecks;
  const explainedByOffset = !clean && !!aligned && aligned.regions.length === 0 && aligned.droppedSpecks <= th.maxDroppedSpecks && (text.status !== 'COMPARED' || text.counts.missing + text.counts.extra === 0);
  const { pairs, ...textOut } = text; void pairs;
  return { verdict: clean ? 'MATCH_WITHIN_NOISE' : 'DIFFERENT', frame, pixel: { widthPx: ref.img.w, heightPx: ref.img.h, dpi, mismatchRatio: Number(mm0.ratio.toFixed(6)), regionCount: regions.length, droppedSpecks: r0.droppedSpecks, sizeDiffPx: mm0.sizeDiff, ...(aligned ? { alignedRegionCount: aligned.regions.length, alignedMismatchRatio: Number(aligned.mm.ratio.toFixed(6)) } : {}) }, regions, alignedRegions, text: textOut, explainedByOffset, droppedSpecks: r0.droppedSpecks, _mask: mm0 };
}

// ---- the human diff image -------------------------------------------------------------------------------------------------------------------------------------------------

const DIGITS = ['111101101101111', '010110010010111', '111001111100111', '111001111001111', '101101111001001', '111100111001111', '111100111101111', '111001001001001', '111101111101111', '111101111001111'];
/** { w, h, rgb }: the candidate faded toward white, mismatching pixels tinted red, every region framed (blue) and numbered by its id -- for a HUMAN; no verdict depends on it */
function renderDiffImage(cand, mm, regions) {
  const w = mm.w; const h = mm.h; const rgb = Buffer.alloc(w * h * 3, 255);
  for (let y = 0; y < Math.min(h, cand.h); y += 1) for (let x = 0; x < Math.min(w, cand.w); x += 1) {
    const o = (y * cand.w + x) * cand.ch; const d = (y * w + x) * 3; const bad = mm.mask[y * w + x];
    for (let c = 0; c < 3; c += 1) { const v = Math.round(255 - (255 - chOf(cand, o, c)) * 0.35); rgb[d + c] = bad ? (c === 0 ? 235 : Math.min(v, 90)) : v; }
  }
  const put = (x, y) => { if (x >= 0 && y >= 0 && x < w && y < h) { const d = (y * w + x) * 3; rgb[d] = 0; rgb[d + 1] = 60; rgb[d + 2] = 200; } };
  for (const r of regions) {
    const [x0, y0, x1, y1] = r.px;
    for (let x = x0; x < x1; x += 1) { put(x, y0); put(x, y1 - 1); } for (let y = y0; y < y1; y += 1) { put(x0, y); put(x1 - 1, y); }
    String(r.id).split('').forEach((ch, k) => { const g = DIGITS[Number(ch)]; for (let gy = 0; gy < 5; gy += 1) for (let gx = 0; gx < 3; gx += 1) if (g[gy * 3 + gx] === '1') for (let sy = 0; sy < 2; sy += 1) for (let sx = 0; sx < 2; sx += 1) put(x0 + 2 + k * 8 + gx * 2 + sx, y0 + 2 + gy * 2 + sy); });
  }
  return { w, h, rgb };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, pairPages, frameCheck, mismatchMask, regionsFromMask, labOf, deltaE76, describeRegion, lcsPositional, estimateOffset, textDiff, confidenceOf, documentVerdict, comparePage, renderDiffImage };
