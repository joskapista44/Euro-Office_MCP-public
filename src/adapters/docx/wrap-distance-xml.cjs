'use strict';

/**
 * GH #466 U1-G5: the STORED side of the wrap-distance write (set_image_wrap_distances / set_shape_wrap_distances). The distances of a floating drawing are the distT / distB / distL / distR attributes of
 * its <wp:anchor> in word/document.xml; the live image row reads them with a one-EMU rounding (a seeded 150000 read back 149999) and the live shape row has no distance field at all, so the SAVED
 * package is the proof, judged here on the document-order list of every <wp:anchor> before and after the write. Pure, no I/O.
 */

const SIDES = Object.freeze(['distT', 'distB', 'distL', 'distR']);
const SIDE_KEYS = Object.freeze(['topEmu', 'bottomEmu', 'leftEmu', 'rightEmu']);
const EXTENT_TOLERANCE_EMU = 1;

/** the engine's SetDistances argument order -- MEASURED (prod LIVE, GH #466 U1-G5 probe v2): (left, top, right, bottom). `d` = { topEmu, bottomEmu, leftEmu, rightEmu }. */
const setDistancesArgs = d => [d.leftEmu, d.topEmu, d.rightEmu, d.bottomEmu];

/** every <wp:anchor> of a word/document.xml, document order: { cx, cy, dist: [distT, distB, distL, distR] (number | null), rest } -- `rest` is the anchor with its four distance attributes removed (everything else the write must not touch). */
function storedWrapAnchors(xml) {
  const out = [];
  for (const m of String(xml || '').matchAll(/<wp:anchor\b([^>]*)>([\s\S]*?)<\/wp:anchor>/g)) {
    const attr = n => { const a = new RegExp(`\\s${n}="(-?\\d+)"`).exec(m[1]); return a ? Number(a[1]) : null; };
    const e = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(m[2]);
    const stripped = SIDES.reduce((s, n) => s.replace(new RegExp(`\\s${n}="-?\\d+"`), ''), m[1]);
    out.push({ cx: e ? Number(e[1]) : null, cy: e ? Number(e[2]) : null, dist: SIDES.map(attr), rest: `${stripped}>${m[2]}` });
  }
  return out;
}

const distEq = (a, b) => Array.isArray(a) && Array.isArray(b) && a.length === 4 && a.every((v, i) => v === b[i]);
const wantOf = d => [d.topEmu, d.bottomEmu, d.leftEmu, d.rightEmu];
const nearExtent = (a, e) => !!e && a.cx !== null && a.cy !== null && Math.abs(a.cx - e.widthEmu) <= EXTENT_TOLERANCE_EMU && Math.abs(a.cy - e.heightEmu) <= EXTENT_TOLERANCE_EMU;

/**
 * VERIFIED | MISMATCH | NOT_MEASURED. `extent` = the target's own live { widthEmu, heightEmu } (the handle that survives a save). VERIFIED needs: the anchor count unchanged; exactly ONE anchor carries the requested four
 * distances AND the target's extent AND is the only anchor whose distances moved (or, a re-write of the same values, the target-extent anchor already holds them and nothing moved); every OTHER anchor
 * byte-identical, and the target anchor identical in everything but its four distance attributes. Anything else is a named MISMATCH, never a success. `stored` = { topEmu .. } read from the saved package.
 */
function storedWrapDistanceVerify(distances, extent, before, after) {
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-anchors-unreadable', stored: null };
  if (!extent || typeof extent.widthEmu !== 'number' || typeof extent.heightEmu !== 'number') return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'target-extent-unknown', stored: null };
  const want = wantOf(distances);
  const mismatches = [];
  const storedOf = a => (a ? Object.fromEntries(SIDE_KEYS.map((k, i) => [k, a.dist[i]])) : null);
  if (after.length !== before.length) return { status: 'MISMATCH', mismatches: [{ part: 'anchor-count', want: before.length, have: after.length }], failureReason: null, stored: null };
  const changed = after.map((a, i) => i).filter(i => before[i].rest !== after[i].rest || !distEq(before[i].dist, after[i].dist));
  const targets = after.map((a, i) => i).filter(i => nearExtent(after[i], extent));
  if (targets.length === 0) return { status: 'MISMATCH', mismatches: [{ part: 'target-anchor', want: `an anchor of ${extent.widthEmu}x${extent.heightEmu} EMU`, have: 'none' }], failureReason: null, stored: null };
  // the target is the extent-matching anchor that holds the requested distances; with several extent-twins, the CHANGED one is the target
  const holding = targets.filter(i => distEq(after[i].dist, want));
  const target = changed.length ? changed.find(i => targets.includes(i)) : (holding.length ? holding[0] : targets[0]);
  if (changed.length > 1) mismatches.push({ part: 'other-anchor-changed', want: 'only the target anchor changes', have: changed });
  else if (changed.length === 1 && !targets.includes(changed[0])) mismatches.push({ part: 'wrong-anchor-changed', want: `the anchor of ${extent.widthEmu}x${extent.heightEmu} EMU`, have: changed[0] });
  else {
    SIDES.forEach((s, k) => { if (after[target].dist[k] !== want[k]) mismatches.push({ part: `target.${s}`, want: want[k], have: after[target].dist[k] }); });
    if (changed.length === 1 && before[target].rest !== after[target].rest) mismatches.push({ part: 'target-anchor-other-attributes-changed', want: 'unchanged', have: 'changed' });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, stored: storedOf(after[target !== undefined ? target : (targets[0])]) };
}

module.exports = { storedWrapAnchors, storedWrapDistanceVerify, setDistancesArgs, SIDES, SIDE_KEYS };
