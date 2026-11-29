'use strict';

/**
 * GH #462 U1 (offline, pure): the core of `pdf_compare_pages` -- pdf-ppm.cjs, png-write.cjs, pdf-visual-diff.cjs -- proven on SYNTHETIC rasters and word lists (a known shift, a colour change, a blank region, noise,
 * a size mismatch, repeated words). Nothing here spawns a process; the poppler side is the U0c probe's (test/live/pdf-compare-contract-probe.live.cjs) and the handler's (U2).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');

const { readPnm, pixelAt } = require('../../src/server/pdf-ppm.cjs');
const { encodePng, crc32 } = require('../../src/server/png-write.cjs');
const V = require('../../src/server/pdf-visual-diff.cjs');

// ---- helpers ---------------------------------------------------------------------------------------------------------------------------------------------------------

const img = (w, h, fn = () => null) => { const data = Buffer.alloc(w * h * 3, 255); for (let y = 0; y < h; y += 1) for (let x = 0; x < w; x += 1) { const v = fn(x, y); if (v) { const o = (y * w + x) * 3; data[o] = v[0]; data[o + 1] = v[1]; data[o + 2] = v[2]; } } return { kind: 'P6', w, h, ch: 3, data }; };
const pnm = (kind, w, h, fill) => Buffer.concat([Buffer.from(`${kind}\n${w} ${h}\n255\n`), Buffer.alloc(w * h * (kind === 'P6' ? 3 : 1), fill)]);
const square = (x0, y0, size, rgb = [0, 0, 0]) => (x, y) => (x >= x0 && x < x0 + size && y >= y0 && y < y0 + size ? rgb : null);
const W = (text, x, y, w = 10, h = 10) => ({ text, xMin: x, yMin: y, xMax: x + w, yMax: y + h });
const TH = V.DEFAULT_THRESHOLDS;
const frame = { widthPt: 200, heightPt: 120, rotation: 0 };

// ---- pdf-ppm.cjs ---------------------------------------------------------------------------------------------------------------------------------------------------------

test('readPnm: a P6 and a P5 of the declared size are read exactly; pixelAt answers the RGB (grey replicated) and null outside', () => {
  const a = readPnm(pnm('P6', 4, 3, 7)); const b = readPnm(pnm('P5', 4, 3, 9));
  assert.deepEqual([a.kind, a.w, a.h, a.ch, a.data.length], ['P6', 4, 3, 3, 36]); assert.deepEqual([b.kind, b.ch, b.data.length], ['P5', 1, 12]);
  assert.deepEqual(pixelAt(a, 3, 2), [7, 7, 7]); assert.deepEqual(pixelAt(b, 0, 0), [9, 9, 9]); assert.equal(pixelAt(a, 4, 0), null); assert.equal(pixelAt(a, 0, -1), null);
});
test('readPnm RED: a short payload, a trailing byte, maxval != 255, a P3 / P4 / P7 header, junk, a huge declared size and a non-buffer are each an ERROR -- never a guessed image', () => {
  const good = pnm('P6', 2, 2, 1);
  for (const bad of [good.subarray(0, good.length - 1), Buffer.concat([good, Buffer.from([0])]), Buffer.from(`P6\n2 2\n65535\n${'x'.repeat(24)}`), Buffer.from('P3\n2 2\n255\n0 0 0'), Buffer.from('P4\n2 2\n'), Buffer.from('P7\nWIDTH 2\n'), Buffer.from('not a pnm at all'), Buffer.from('P6\n100000 100000\n255\nx'), null, Buffer.alloc(3), 'P6'])
    assert.ok(readPnm(bad).error, String(bad && bad.length));
});

// ---- png-write.cjs -------------------------------------------------------------------------------------------------------------------------------------------------------

/** a PNG decoder of THIS TEST'S OWN (independent of the encoder): signature, every chunk CRC, IHDR, IDAT inflated, filter 0 only -> { w, h, rgb } */
function decodePng(buf) {
  assert.equal(buf.subarray(0, 8).toString('hex'), '89504e470d0a1a0a');
  let off = 8; const chunks = []; while (off < buf.length) { const len = buf.readUInt32BE(off); const type = buf.toString('ascii', off + 4, off + 8); const data = buf.subarray(off + 8, off + 8 + len); const crc = buf.readUInt32BE(off + 8 + len); assert.equal(crc, crc32(Buffer.concat([Buffer.from(type), data])) >>> 0, `crc of ${type}`); chunks.push([type, data]); off += 12 + len; }
  assert.deepEqual(chunks.map(c => c[0]), ['IHDR', 'IDAT', 'IEND']);
  const ih = chunks[0][1]; const w = ih.readUInt32BE(0); const h = ih.readUInt32BE(4); assert.deepEqual([ih[8], ih[9], ih[10], ih[11], ih[12]], [8, 2, 0, 0, 0]);
  const raw = zlib.inflateSync(chunks[1][1]); assert.equal(raw.length, h * (1 + w * 3)); const rgb = Buffer.alloc(w * h * 3);
  for (let y = 0; y < h; y += 1) { assert.equal(raw[y * (1 + w * 3)], 0, 'filter 0'); raw.copy(rgb, y * w * 3, y * (1 + w * 3) + 1, (y + 1) * (1 + w * 3)); }
  return { w, h, rgb };
}
test('encodePng: round-trips through an independent decoder (signature, per-chunk CRC, IHDR, IDAT, every pixel); crc32 matches the standard check value', () => {
  assert.equal(crc32(Buffer.from('123456789')), 0xcbf43926);
  const w = 17; const h = 9; const rgb = Buffer.alloc(w * h * 3); for (let i = 0; i < rgb.length; i += 1) rgb[i] = (i * 31 + 7) & 255;
  const back = decodePng(encodePng({ w, h, rgb })); assert.deepEqual([back.w, back.h], [w, h]); assert.ok(back.rgb.equals(rgb));
});
test('encodePng RED: a size / length mismatch or a non-buffer THROWS (never a silently cropped image); a 1x1 image is valid', () => {
  assert.throws(() => encodePng({ w: 2, h: 2, rgb: Buffer.alloc(11) }), /rgb length/); assert.throws(() => encodePng({ w: 0, h: 2, rgb: Buffer.alloc(0) }), /bad size/); assert.throws(() => encodePng({ w: 1, h: 1, rgb: 'x' }), /rgb length/);
  assert.equal(decodePng(encodePng({ w: 1, h: 1, rgb: Buffer.from([1, 2, 3]) })).rgb.toString('hex'), '010203');
});

// ---- thresholds, pairing, frame --------------------------------------------------------------------------------------------------------------------------------------------

test('resolveThresholds: the defaults are frozen and echoed; an override inside the bounds is taken; an unknown key, a non-number, an out-of-bounds value and a non-integer where an integer is due are REFUSED (never clamped)', () => {
  const d = V.resolveThresholds(undefined); assert.equal(d.ok, true); assert.equal(Object.isFrozen(d.thresholds), true); assert.deepEqual({ ...d.thresholds }, { ...V.DEFAULT_THRESHOLDS });
  const o = V.resolveThresholds({ pixelTol: 10, posTolPt: 0.5, allowUnpaired: true }); assert.equal(o.thresholds.pixelTol, 10); assert.equal(o.thresholds.posTolPt, 0.5); assert.equal(o.thresholds.allowUnpaired, true); assert.equal(o.thresholds.blockPt, 8);
  for (const bad of [{ nope: 1 }, { pixelTol: 256 }, { pixelTol: -1 }, { pixelTol: 5.5 }, { posTolPt: 'x' }, { blockTol: 2 }, { allowUnpaired: 1 }, { wordCap: 5001 }, [], 'x']) assert.equal(V.resolveThresholds(bad).ok, false, JSON.stringify(bad));
});
test('pairPages: identity by default; a count difference is REFUSED by name unless pageMap / allowUnpaired; unpaired pages are LISTED; pageMap is validated (range, uniqueness, not together with pages)', () => {
  assert.deepEqual(V.pairPages({ referenceCount: 3, candidateCount: 3 }).pairs, [[1, 1], [2, 2], [3, 3]]);
  assert.deepEqual(V.pairPages({ referenceCount: 3, candidateCount: 3, pages: [2, 3] }).pairs, [[2, 2], [3, 3]]);
  const m = V.pairPages({ referenceCount: 3, candidateCount: 2 }); assert.equal(m.ok, false); assert.equal(m.code, 'PAGE_COUNT_MISMATCH'); assert.match(m.reason, /3 pages.*2/);
  const u = V.pairPages({ referenceCount: 3, candidateCount: 2, allowUnpaired: true }); assert.deepEqual([u.pairs, u.unpaired], [[[1, 1], [2, 2]], { reference: [3], candidate: [] }]);
  const u2 = V.pairPages({ referenceCount: 2, candidateCount: 4, allowUnpaired: true }); assert.deepEqual(u2.unpaired, { reference: [], candidate: [3, 4] });
  assert.deepEqual(V.pairPages({ referenceCount: 3, candidateCount: 5, pageMap: [[1, 2], [3, 5]] }).pairs, [[1, 2], [3, 5]]);
  assert.equal(V.pairPages({ referenceCount: 3, candidateCount: 3, pageMap: [[1, 4]] }).code, 'PAIR_PAGE_OUT_OF_RANGE');
  assert.equal(V.pairPages({ referenceCount: 3, candidateCount: 3, pageMap: [[1, 1], [1, 2]] }).code, 'BAD_REQUEST'); assert.equal(V.pairPages({ referenceCount: 3, candidateCount: 3, pageMap: [[1, 1], [2, 1]] }).code, 'BAD_REQUEST');
  assert.equal(V.pairPages({ referenceCount: 3, candidateCount: 3, pageMap: [[1, 1]], pages: [1] }).code, 'BAD_REQUEST'); assert.equal(V.pairPages({ referenceCount: 3, candidateCount: 3, pageMap: [] }).code, 'BAD_REQUEST');
  for (const pages of [[0], [4], [2, 1], [1, 1], [1.5], 'x']) assert.equal(V.pairPages({ referenceCount: 3, candidateCount: 3, pages }).code, 'BAD_REQUEST', JSON.stringify(pages));
});
test('frameCheck: within the tolerance is comparable (and the scale is reported); a size beyond it and a rotation difference are NOT comparable BY NAME -- no resampling is offered', () => {
  const f = (w, h, r = 0) => ({ widthPt: w, heightPt: h, rotation: r });
  assert.equal(V.frameCheck(f(612, 792), f(612.4, 791.7), 0.5).comparable, true);
  const s = V.frameCheck(f(612, 792), f(595.276, 841.89), 0.5); assert.deepEqual([s.comparable, s.code], [false, 'PAGE_SIZE_MISMATCH']); assert.ok(Math.abs(s.scale.x - 595.276 / 612) < 1e-9);
  assert.equal(V.frameCheck(f(612, 792, 0), f(612, 792, 90), 0.5).code, 'PAGE_ROTATION_MISMATCH');
  assert.equal(V.frameCheck(f(612, 792), f(612.6, 792), 0.5).comparable, false, 'just beyond the tolerance');
});

// ---- raster mismatch, regions ---------------------------------------------------------------------------------------------------------------------------------------------

test('mismatchMask: identical -> 0; a 10x10 square -> exactly 100 px; the tolerance cuts a faint delta; the COMMON area is used for a size difference and both sizes are reported; a shift compares b at +shift', () => {
  const a = img(60, 60); const b = img(60, 60, square(10, 10, 10)); const faint = img(60, 60, () => [235, 255, 255]);
  assert.equal(V.mismatchMask(a, a, 0).count, 0); assert.equal(V.mismatchMask(a, b, 0).count, 100); assert.equal(V.mismatchMask(a, faint, 16).count, 3600); assert.equal(V.mismatchMask(a, faint, 24).count, 0);
  const small = V.mismatchMask(a, img(50, 40), 0); assert.deepEqual([small.area, small.sizeDiff.a, small.sizeDiff.b], [2000, [60, 60], [50, 40]]);
  const moved = img(60, 60, square(15, 12, 10)); const id = V.mismatchMask(img(60, 60, square(10, 10, 10)), moved, 0); const al = V.mismatchMask(img(60, 60, square(10, 10, 10)), moved, 0, { x: 5, y: 2 });
  assert.ok(id.count > 0); assert.equal(al.count, 0, 'the shifted read agrees');
});
test('regionsFromMask: two far-apart squares are TWO regions with metrics; blocks one empty block apart merge only with gap >= 1; a speck below minBlocks is DROPPED and COUNTED; a pixel below blockTol is no region', () => {
  const a = img(120, 40); const two = V.mismatchMask(a, img(120, 40, (x, y) => square(0, 0, 8)(x, y) || square(96, 0, 8)(x, y)), 0);
  const r = V.regionsFromMask(two, 8, 0.04, 0, 1); assert.equal(r.regions.length, 2); assert.deepEqual([r.regions[0].x0, r.regions[0].x1, r.regions[1].x0], [0, 8, 96]); assert.equal(r.regions[0].mismatchPx, 64); assert.equal(r.regions[0].mismatchRatio, 1); assert.equal(r.regions[0].maxDelta, 255);
  const near = V.mismatchMask(a, img(120, 40, (x, y) => square(0, 0, 8)(x, y) || square(16, 0, 8)(x, y)), 0);
  assert.equal(V.regionsFromMask(near, 8, 0.04, 0, 1).regions.length, 2); assert.equal(V.regionsFromMask(near, 8, 0.04, 1, 1).regions.length, 1);
  const one = V.regionsFromMask(two, 8, 0.04, 0, 2); assert.deepEqual([one.regions.length, one.droppedSpecks], [0, 2], 'single-block regions dropped under minBlocks 2, and counted');
  assert.equal(V.regionsFromMask(V.mismatchMask(a, img(120, 40, (x, y) => (x === 5 && y === 5 ? [0, 0, 0] : null)), 0), 8, 0.04, 0, 1).regions.length, 0);
});

// ---- region kinds + colour -------------------------------------------------------------------------------------------------------------------------------------------------

test('deltaE76: 0 for the same colour; black vs white ~100; a small red change is above the (start) tolerance 6', () => {
  assert.equal(V.deltaE76([10, 20, 30], [10, 20, 30]), 0); assert.ok(Math.abs(V.deltaE76([0, 0, 0], [255, 255, 255]) - 100) < 0.5); assert.ok(V.deltaE76([0, 0, 0], [238, 0, 0]) > 6);
});
test('describeRegion: ink-only-in-reference / ink-only-in-candidate / colour-only / ink-shifted / mixed are told apart by the ink masks (+ the colour, deltaE76, in the result)', () => {
  const r = { x0: 0, y0: 0, x1: 40, y1: 40 }; const d = (a, b, shift = { x: 0, y: 0 }) => V.describeRegion(a, b, r, shift, TH, 72);
  const sq = img(40, 40, square(10, 10, 16));
  assert.equal(d(sq, img(40, 40, square(30, 30, 2))).kind, 'ink-only-in-reference', 'a candidate with <= 10 % of the reference ink is still ink-only-in-reference'); assert.equal(d(img(40, 40, square(30, 30, 2)), sq).kind, 'ink-only-in-candidate');
  assert.equal(d(sq, img(40, 40)).kind, 'ink-only-in-reference'); assert.equal(d(img(40, 40), sq).kind, 'ink-only-in-candidate');
  const red = d(sq, img(40, 40, square(10, 10, 16, [238, 0, 0]))); assert.equal(red.kind, 'colour-only'); assert.ok(red.colour.deltaE76 > 6); assert.deepEqual(red.colour.refMeanRgb, [0, 0, 0]); assert.equal(red.colour.source, 'raster');
  const near = d(sq, img(40, 40, square(10, 10, 16, [4, 4, 4]))); assert.equal(near.kind, 'mixed', 'the same ink in a colour within the tolerance is NOT colour-only');
  const sh = d(sq, img(40, 40, square(13, 11, 16))); assert.equal(sh.kind, 'ink-shifted'); assert.deepEqual(sh.colour.shiftPx, [3, 1], 'the candidate read at +3,+1 agrees with the reference');
  assert.equal(d(sq, img(40, 40, (x, y) => ((x + y) % 2 ? [0, 0, 0] : null))).kind, 'mixed');
  assert.equal(d(img(40, 40), img(40, 40)).kind, 'mixed', 'no ink on either side');
});

// ---- text ------------------------------------------------------------------------------------------------------------------------------------------------------------------

/** six lines of the SAME four words (the U0c P9 pattern), one line per row, 40 pt apart */
const pageWords = (skipLine = -1, dx = 0, dy = 0) => { const out = []; for (let line = 0; line < 6; line += 1) { if (line === skipLine) continue; ['alpha', 'beta', 'gamma', 'delta'].forEach((t, k) => out.push(W(t, 10 + k * 30 + dx, 10 + line * 40 + dy))); } return out; };
/** the plain SEQUENCE LCS (no position) kept here as the RED reference: this is what the U0c probe measured as leaving a false `moved` */
function plainLcs(ref, cand) { const n = ref.length; const m = cand.length; const dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1)); for (let i = n - 1; i >= 0; i -= 1) for (let j = m - 1; j >= 0; j -= 1) dp[i][j] = ref[i].text === cand[j].text ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]); const pairs = []; let i = 0; let j = 0; while (i < n && j < m) { if (ref[i].text === cand[j].text) { pairs.push([i, j]); i += 1; j += 1; } else if (dp[i + 1][j] >= dp[i][j + 1]) i += 1; else j += 1; } return pairs; }
const movedCount = (ref, cand, pairs, tol = 1) => pairs.filter(([i, j]) => Math.abs((cand[j].xMin + cand[j].xMax) / 2 - (ref[i].xMin + ref[i].xMax) / 2) > tol || Math.abs((cand[j].yMin + cand[j].yMax) / 2 - (ref[i].yMin + ref[i].yMax) / 2) > tol).length;

test('lcsPositional (U0c P9): with a REMOVED line among repeated words the plain LCS pairs words with the wrong occurrence (moved > 0) while the position-tie-broken LCS leaves NONE and finds exactly the 4 missing words', () => {
  const ref = pageWords(); const cand = pageWords(2);
  assert.ok(movedCount(ref, cand, plainLcs(ref, cand)) > 0, 'RED reference: the plain LCS is wrong on this page');
  const l = V.lcsPositional(ref, cand); assert.equal(movedCount(ref, cand, l.pairs), 0); assert.equal(l.missing.length, 4); assert.equal(l.extra.length, 0); assert.equal(l.pairs.length, 20);
  assert.deepEqual(l.missing.map(i => ref[i].yMin), [90, 90, 90, 90], 'the missing words ARE line 3');
  const extra = V.lcsPositional(pageWords(2), pageWords()); assert.equal(extra.extra.length, 4); assert.equal(extra.missing.length, 0); assert.equal(movedCount(pageWords(2), pageWords(), extra.pairs), 0);
});
test('lcsPositional: identical lists pair 1:1; empty sides; a fully different list pairs nothing', () => {
  const a = pageWords(); assert.equal(V.lcsPositional(a, a.map(w => ({ ...w }))).pairs.length, a.length);
  assert.deepEqual([V.lcsPositional([], a).extra.length, V.lcsPositional(a, []).missing.length], [a.length, a.length]);
  assert.equal(V.lcsPositional([W('x', 0, 0)], [W('y', 0, 0)]).pairs.length, 0);
});
test('estimateOffset: the median recovers a page shift EXACTLY and robustly (3 of 12 pairs moved far); too few anchors and a scattered offset are NOT_ESTIMABLE BY NAME', () => {
  const ref = Array.from({ length: 12 }, (_v, i) => W(`w${i}`, i * 20, 0)); const pairs = ref.map((_w, i) => [i, i]);
  const cand = ref.map((w, i) => ({ ...w, xMin: w.xMin + 5 + (i < 3 ? 30 : 0), xMax: w.xMax + 5 + (i < 3 ? 30 : 0), yMin: w.yMin - 3, yMax: w.yMax - 3 }));
  const o = V.estimateOffset(ref, cand, pairs, TH); assert.equal(o.status, 'ESTIMABLE'); assert.ok(Math.abs(o.dx - 5) < 1e-9 && Math.abs(o.dy + 3) < 1e-9); assert.equal(o.madX, 0);
  const few = V.estimateOffset(ref, cand, pairs.slice(0, 5), TH); assert.deepEqual([few.status, few.dx], ['NOT_ESTIMABLE', 0]); assert.match(few.reason, /too-few-anchors:5<8/);
  const scat = V.estimateOffset(ref, ref.map((w, i) => ({ ...w, xMin: w.xMin + i * 4, xMax: w.xMax + i * 4 })), pairs, TH); assert.equal(scat.status, 'NOT_ESTIMABLE'); assert.match(scat.reason, /^scattered/);
});
test('textDiff: missing / extra / moved in pt with the page offset REMOVED; a whole-page shift is no `moved`; the statuses UNSUPPORTED_NO_TEXT_LAYER and TOO_LARGE are named; lists are capped and `truncated` says so (counts are not)', () => {
  const ref = pageWords(); const same = V.textDiff(ref, pageWords(), TH); assert.deepEqual([same.status, same.counts], ['COMPARED', { missing: 0, extra: 0, moved: 0 }]);
  const gone = V.textDiff(ref, pageWords(2), TH); assert.deepEqual(gone.counts, { missing: 4, extra: 0, moved: 0 }); assert.equal(gone.missing[0].text, 'alpha'); assert.deepEqual(gone.missing[0].reference, [10, 90, 20, 100]);
  const shifted = V.textDiff(ref, pageWords(-1, 5, -3), TH); assert.equal(shifted.counts.moved, 0); assert.equal(shifted.offset.status, 'ESTIMABLE');
  const mv = pageWords(); mv[5] = { ...mv[5], xMin: mv[5].xMin + 6, xMax: mv[5].xMax + 6 }; const moved = V.textDiff(ref, mv, TH); assert.equal(moved.counts.moved, 1); assert.deepEqual([moved.moved[0].dxPt, moved.moved[0].dyPt], [6, 0]);
  const tiny = pageWords(); tiny[5] = { ...tiny[5], xMin: tiny[5].xMin + 0.5, xMax: tiny[5].xMax + 0.5 }; assert.equal(V.textDiff(ref, tiny, TH).counts.moved, 0, 'within posTolPt');
  const noText = V.textDiff([], ref, TH); assert.equal(noText.status, 'UNSUPPORTED_NO_TEXT_LAYER'); assert.match(noText.reason, /reference has no text layer/); assert.match(V.textDiff([], [], TH).reason, /neither/);
  assert.equal(V.textDiff(ref, ref, { ...TH, wordCap: 10 }).status, 'TOO_LARGE');
  const capped = V.textDiff(ref, [], TH); assert.equal(capped.status, 'UNSUPPORTED_NO_TEXT_LAYER'); const cappedReal = V.textDiff(ref, [W('zzz', 0, 0)], { ...TH, listCap: 5 }); assert.equal(cappedReal.counts.missing, 24); assert.equal(cappedReal.missing.length, 5); assert.equal(cappedReal.truncated, true);
});

// ---- confidence, verdicts --------------------------------------------------------------------------------------------------------------------------------------------------

test('confidenceOf: HIGH = ratio clause + >= 2 blocks + (text OR colour evidence); MEDIUM = ratio and one of the others; LOW otherwise; the basis lists what fired; noiseRatio raises the bar', () => {
  const region = o => ({ mismatchRatio: 0.5, blocks: 3, bboxPt: [0, 0, 40, 40], colour: { deltaE76: 0 }, ...o });
  const textNear = [[10, 10, 20, 20]]; const textFar = [[300, 300, 310, 310]];
  assert.equal(V.confidenceOf(region({}), textNear, TH).confidence, 'HIGH'); assert.deepEqual(V.confidenceOf(region({}), textNear, TH).confidenceBasis, ['ratio>=3xnoise', 'blocks>=2', 'text-evidence']);
  assert.equal(V.confidenceOf(region({ colour: { deltaE76: 30 } }), textFar, TH).confidence, 'HIGH');
  assert.equal(V.confidenceOf(region({}), textFar, TH).confidence, 'MEDIUM'); assert.equal(V.confidenceOf(region({ blocks: 1 }), textNear, TH).confidence, 'MEDIUM');
  assert.equal(V.confidenceOf(region({ blocks: 1 }), textFar, TH).confidence, 'LOW'); assert.equal(V.confidenceOf(region({ mismatchRatio: 0.01 }), textNear, { ...TH, noiseRatio: 0.01 }).confidence, 'LOW');
});
test('documentVerdict: the worst page wins (NOT_COMPARABLE > DIFFERENT > MATCH_WITHIN_NOISE); no pages is NOT_COMPARABLE', () => {
  assert.equal(V.documentVerdict(['MATCH_WITHIN_NOISE', 'MATCH_WITHIN_NOISE']), 'MATCH_WITHIN_NOISE'); assert.equal(V.documentVerdict(['MATCH_WITHIN_NOISE', 'DIFFERENT']), 'DIFFERENT');
  assert.equal(V.documentVerdict(['DIFFERENT', 'NOT_COMPARABLE:PAGE_SIZE_MISMATCH', 'MATCH_WITHIN_NOISE']), 'NOT_COMPARABLE'); assert.equal(V.documentVerdict([]), 'NOT_COMPARABLE'); assert.equal(V.documentVerdict(['garbage']), 'NOT_COMPARABLE');
});

// ---- comparePage: the two passes -------------------------------------------------------------------------------------------------------------------------------------------

/** a page raster: an 8x8 black ink square on every word's top-left corner (so ink and words agree), shifted by (dx, dy) px */
const pageImg = (words, dx = 0, dy = 0, tweak = () => null) => img(200, 120, (x, y) => { for (const w of words) { if (x >= w.xMin + dx && x < w.xMin + dx + 8 && y >= w.yMin + dy && y < w.yMin + dy + 8) return [0, 0, 0]; } return tweak(x, y); });
const row = () => { const out = []; for (let line = 0; line < 3; line += 1) for (let k = 0; k < 6; k += 1) out.push(W(`w${line}${k}`, 10 + k * 28, 10 + line * 30, 10, 10)); return out; };
const cmp = (ref, cand, over = {}) => V.comparePage({ ref, cand, dpi: 72, thresholds: TH, ...over });
const side = (words, img_, fr = frame) => ({ img: img_, words, frame: fr });

test('comparePage: an IDENTICAL page is MATCH_WITHIN_NOISE (no regions, no text difference, ratio 0)', () => {
  const words = row(); const r = cmp(side(words, pageImg(words)), side(words, pageImg(words)));
  assert.equal(r.verdict, 'MATCH_WITHIN_NOISE'); assert.equal(r.regions.length, 0); assert.deepEqual(r.alignedRegions, []); assert.equal(r.pixel.mismatchRatio, 0); assert.equal(r.text.status, 'COMPARED'); assert.equal(r.explainedByOffset, false);
});
test('comparePage: one word REMOVED from the candidate -> DIFFERENT, ONE region at that word, kind ink-only-in-reference, a `missing` word with its bbox in pt, confidence by rule, NO alignment claim', () => {
  const words = row(); const cand = words.filter((_w, i) => i !== 7);
  const r = cmp(side(words, pageImg(words)), side(cand, pageImg(cand)));
  assert.equal(r.verdict, 'DIFFERENT'); assert.equal(r.regions.length, 1); const g = r.regions[0];
  assert.equal(g.kind, 'ink-only-in-reference'); assert.ok(g.bboxPt[0] <= words[7].xMin && g.bboxPt[2] >= words[7].xMin + 8 && g.bboxPt[1] <= words[7].yMin && g.bboxPt[3] >= words[7].yMin + 8);
  assert.deepEqual(r.text.counts, { missing: 1, extra: 0, moved: 0 }); assert.equal(r.text.missing[0].text, 'w11'); assert.equal(g.textEvidence >= 1, true); assert.equal(g.confidence, 'HIGH'); assert.deepEqual(g.confidenceBasis, ['ratio>=3xnoise', 'blocks>=2', 'text-evidence']);
  assert.equal(r.explainedByOffset, false); assert.equal(r.frame.alignment.status, 'ESTIMABLE');
});
test('comparePage (ALIGNMENT-AWARE): the whole page shifted by (5, 3) px -> the IDENTITY pass is DIFFERENT with regions, the ALIGNED pass is clean, every region becomes kind `page-offset`, explainedByOffset is true and the shift / residual are reported', () => {
  const words = row(); const shifted = words.map(w => ({ ...w, xMin: w.xMin + 5, xMax: w.xMax + 5, yMin: w.yMin + 3, yMax: w.yMax + 3 }));
  const r = cmp(side(words, pageImg(words)), side(shifted, pageImg(words, 5, 3)));
  assert.equal(r.verdict, 'DIFFERENT'); assert.ok(r.regions.length > 0); assert.ok(r.regions.every(g => g.kind === 'page-offset' && g.persistsAfterAlignment === false));
  assert.equal(r.explainedByOffset, true); assert.deepEqual(r.frame.alignment.shiftPx, [5, 3]); assert.deepEqual(r.frame.alignment.residualPt, [0, 0]); assert.equal(r.pixel.alignedRegionCount, 0); assert.deepEqual(r.text.counts, { missing: 0, extra: 0, moved: 0 });
});
test('comparePage: ONE word changed on a SHIFTED page -> the shift is explained, but the change PERSISTS after alignment (its region keeps its kind), explainedByOffset is false', () => {
  const words = row(); const shifted = words.map(w => ({ ...w, xMin: w.xMin + 5, xMax: w.xMax + 5, yMin: w.yMin + 3, yMax: w.yMax + 3 })); const candWords = shifted.filter((_w, i) => i !== 4);
  const r = cmp(side(words, pageImg(words)), side(candWords, pageImg(candWords)));   // the candidate words ARE already shifted: the raster is drawn from them as they are
  assert.equal(r.verdict, 'DIFFERENT'); assert.equal(r.explainedByOffset, false); assert.ok(r.pixel.alignedRegionCount >= 1); assert.ok(r.regions.some(g => g.persistsAfterAlignment === true), 'an identity region contains the real change'); assert.ok(r.regions.some(g => g.kind === 'page-offset' && g.persistsAfterAlignment === false), 'the pure-shift regions vanish'); assert.equal(r.alignedRegions.length, 1); assert.equal(r.alignedRegions[0].kind, 'ink-only-in-reference', 'the aligned pass tells the change apart'); const gone = words[4]; const ab = r.alignedRegions[0].bboxPt; assert.ok(ab[0] <= gone.xMin && ab[2] >= gone.xMin + 8 && ab[1] <= gone.yMin && ab[3] >= gone.yMin + 8, 'the aligned region sits ON the removed word'); assert.equal(r.text.counts.missing, 1);
});
test('comparePage: a COLOUR change is found by the raster (kind colour-only, deltaE76 reported) and is INVISIBLE to the text diff (0 moved) -- the two channels are not mixed', () => {
  const words = row(); const cand = pageImg(words, 0, 0, () => null);
  for (let y = words[7].yMin; y < words[7].yMin + 8; y += 1) for (let x = words[7].xMin; x < words[7].xMin + 8; x += 1) { const o = (y * 200 + x) * 3; cand.data[o] = 238; cand.data[o + 1] = 0; cand.data[o + 2] = 0; }
  const r = cmp(side(words, pageImg(words)), side(words, cand)); assert.equal(r.verdict, 'DIFFERENT'); assert.equal(r.regions.length, 1); assert.equal(r.regions[0].kind, 'colour-only'); assert.ok(r.regions[0].colour.deltaE76 > 6); assert.deepEqual(r.text.counts, { missing: 0, extra: 0, moved: 0 });
});
test('comparePage: a size / rotation mismatch is NOT_COMPARABLE BY NAME and compares nothing; an image-only page pair (no words) still gets its RASTER diff with the text channel named UNSUPPORTED', () => {
  const words = row(); const a = pageImg(words);
  const sz = cmp(side(words, a), side(words, a, { widthPt: 210, heightPt: 120, rotation: 0 })); assert.equal(sz.verdict, 'NOT_COMPARABLE:PAGE_SIZE_MISMATCH'); assert.equal(sz.pixel, null); assert.equal(sz.regions.length, 0);
  assert.equal(cmp(side(words, a), side(words, a, { ...frame, rotation: 90 })).verdict, 'NOT_COMPARABLE:PAGE_ROTATION_MISMATCH');
  const cand = words.filter((_w, i) => i !== 3); const r = cmp(side([], a), side([], pageImg(cand)));
  assert.equal(r.verdict, 'DIFFERENT'); assert.equal(r.regions.length, 1); assert.equal(r.text.status, 'UNSUPPORTED_NO_TEXT_LAYER'); assert.equal(r.frame.alignment.status, 'NOT_ESTIMABLE');
  assert.equal(cmp(side([], a), side([], a)).verdict, 'MATCH_WITHIN_NOISE', 'two identical image-only pages match on the raster alone');
});
test('comparePage: a speck smaller than minRegionBlocks is not a region but is COUNTED and, beyond maxDroppedSpecks, stops the page from matching; a 1 px size difference is reported, not hidden', () => {
  const words = row(); const speck = pageImg(words, 0, 0, (x, y) => (x >= 152 && x < 155 && y >= 98 && y < 101 ? [0, 0, 0] : null));
  const r = cmp(side(words, pageImg(words)), side(words, speck)); assert.equal(r.regions.length, 0); assert.equal(r.pixel.droppedSpecks, 1); assert.equal(r.verdict, 'DIFFERENT');
  assert.equal(cmp(side(words, pageImg(words)), side(words, speck), { thresholds: { ...TH, maxDroppedSpecks: 1 } }).verdict, 'MATCH_WITHIN_NOISE');
  const big = img(201, 121, () => null); for (let i = 0; i < 200 * 120; i += 1) { const x = i % 200; const y = (i - x) / 200; const o = (y * 201 + x) * 3; const s = (y * 200 + x) * 3; const p = pageImg(words); big.data[o] = p.data[s]; big.data[o + 1] = p.data[s + 1]; big.data[o + 2] = p.data[s + 2]; }
  const onepx = cmp(side(words, pageImg(words)), side(words, big)); assert.deepEqual(onepx.pixel.sizeDiffPx, { a: [200, 120], b: [201, 121] }); assert.equal(onepx.verdict, 'MATCH_WITHIN_NOISE');
});

// ---- the human diff image ----------------------------------------------------------------------------------------------------------------------------------------------

test('renderDiffImage: the size is the page size, a mismatching pixel is tinted red, a region is framed in blue and numbered; the result encodes to a valid PNG', () => {
  const words = row(); const cand = words.filter((_w, i) => i !== 7); const r = cmp(side(words, pageImg(words)), side(cand, pageImg(cand)));
  const out = V.renderDiffImage(pageImg(cand), r._mask, r.regions); assert.deepEqual([out.w, out.h, out.rgb.length], [200, 120, 200 * 120 * 3]);
  const g = r.regions[0]; const at = (x, y) => [...out.rgb.subarray((y * 200 + x) * 3, (y * 200 + x) * 3 + 3)];
  assert.deepEqual(at(g.px[0], g.px[1]), [0, 60, 200], 'the frame corner'); assert.equal(at(5, 115)[0], 255, 'a clean pixel is white'); assert.ok([...at(words[7].xMin + 3, words[7].yMin + 6)].every(v => v >= 0));
  let blue = 0; for (let y = g.px[1]; y < g.px[3]; y += 1) for (let x = g.px[0]; x < g.px[2]; x += 1) { const p = at(x, y); if (p[0] === 0 && p[1] === 60 && p[2] === 200) blue += 1; } assert.ok(blue > 2 * ((g.px[2] - g.px[0]) + (g.px[3] - g.px[1])) - 8, 'the frame plus the number glyph');
  assert.ok(decodePng(encodePng(out)).rgb.equals(out.rgb));
});
