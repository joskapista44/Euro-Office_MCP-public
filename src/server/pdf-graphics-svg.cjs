'use strict';

/**
 * GH #436 U1 (design: docs/GH436-U0-PDF-GRAPHICS-INVENTORY-DESIGN-20261124.md sections 2-5, 7): the PURE core of `pdf_graphics_inventory` -- the reader of the SVG that `pdftocairo -svg -f p -l p` writes for ONE page and of the
 * `pdfimages -list` table. NO process is spawned and nothing is read from disk or the network: strings come in, plain objects go out.
 *
 * MEASURED (U0c, poppler 26.01.0, one host, synthetic PDFs): the SVG order is the PAINT order; nested q/cm, a Form XObject and /Rotate are already flattened; a cubic carries control points only (the on-curve bbox is computed
 * HERE); a cairo path is `M L C Z` absolute; the glyph / mask / clip definitions live in <defs>; a gradient is ONE path with `fill="url(#linear-pattern-N)"` and ~257 <stop>s; a tiling pattern ONE path with `url(#pattern-N)`;
 * **a blend mode collapses the WHOLE page body into one `<g filter>` + a page-sized <rect>** (so the page is refused by name, never reported as one black rectangle); a clip keeps the UNCLIPPED path; outline text is an ordinary
 * stroked path (NOT detectable -- a stated limit, never a per-element guess); a `0 w` line comes out as stroke-width 0.12. Units: PDF points, origin top-left, y down (the frame the SVG is drawn in).
 * Nothing here decides a limit that the handler owns (U2): the caps are parameters.
 */

const crypto = require('node:crypto');

const DEFAULT_CAPS = Object.freeze({ maxElements: 5000, maxGeometrySegments: 500 }); // (start) design 3.8 / P9
const HAIRLINE_PT = 0.12;        // poppler's floor for a 0-width stroke (P7)
const FRAME_TOL_PT = 0.5;        // the SVG frame vs the pdfinfo frame
const NUM = /-?\d+(?:\.\d+)?(?:e-?\d+)?/gi;
const round2 = v => Math.round(v * 100) / 100;

const attrsOf = s => { const o = {}; for (const m of s.matchAll(/([A-Za-z:-]+)="([^"]*)"/g)) o[m[1]] = m[2]; return o; };
/** `rgb(100%, 0%, 59.999084%)` -> [255, 0, 153]; anything else -> null */
function colourOf(s) { const m = /^rgb\(\s*([\d.]+)%\s*,\s*([\d.]+)%\s*,\s*([\d.]+)%\s*\)$/.exec(String(s || '')); return m ? [m[1], m[2], m[3]].map(v => Math.round(Number(v) * 2.55)) : null; }
/** `matrix(a, b, c, d, e, f)` -> [a..f] | null */
function matrixOf(s) { const m = /matrix\(([^)]*)\)/.exec(String(s || '')); if (!m) return null; const v = m[1].split(',').map(Number); return v.length === 6 && v.every(Number.isFinite) ? v : null; }
const applyM = (m, x, y) => (m ? [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]] : [x, y]);
const bboxOf = pts => (pts.length ? [Math.min(...pts.map(p => p[0])), Math.min(...pts.map(p => p[1])), Math.max(...pts.map(p => p[0])), Math.max(...pts.map(p => p[1]))] : null);
/** the axis-aligned frame of a w x h rectangle under a matrix: an image placement maps the PIXEL rectangle (cairo's <image> is w x h units, so the matrix scales per pixel -- U0c probe P6 listed half-size frames for it; fixed in U2) */
const frameOfMatrix = (m, w = 1, h = 1) => bboxOf([[0, 0], [w, 0], [0, h], [w, h]].map(([x, y]) => applyM(m, x, y)));
const intersect = (a, b) => { const r = [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])]; return r[0] < r[2] && r[1] < r[3] ? r : null; };

/** the exact bbox of ONE cubic Bezier (its on-curve extrema), not of its control polygon (P8: the polygon over-estimates by 12.5 pt on the probe curve) */
function cubicBBox(p0, p1, p2, p3) {
  const roots = c => { const [a, b, cc, d] = c; const A = -a + 3 * b - 3 * cc + d; const B = 2 * (a - 2 * b + cc); const C = b - a; const ts = [];
    if (Math.abs(A) < 1e-12) { if (Math.abs(B) > 1e-12) ts.push(-C / B); } else { const D = B * B - 4 * A * C; if (D >= 0) { ts.push((-B + Math.sqrt(D)) / (2 * A)); ts.push((-B - Math.sqrt(D)) / (2 * A)); } }
    return ts.filter(t => t > 0 && t < 1); };
  const at = (t, c) => { const u = 1 - t; return u * u * u * c[0] + 3 * u * u * t * c[1] + 3 * u * t * t * c[2] + t * t * t * c[3]; };
  const xs = [p0[0], p1[0], p2[0], p3[0]]; const ys = [p0[1], p1[1], p2[1], p3[1]]; const pts = [p0, p3];
  for (const t of roots(xs)) pts.push([at(t, xs), at(t, ys)]);
  for (const t of roots(ys)) pts.push([at(t, xs), at(t, ys)]);
  return bboxOf(pts);
}

/**
 * a cairo path `d` (absolute M L C Z) under the optional matrix -> { commands: [['M',x,y] | ['L',x,y] | ['C',x1,y1,x2,y2,x,y] | ['Z']], bbox (EXACT), counts } | null when anything else appears.
 * The trailing `M` cairo repeats after a `Z` (a move with no drawing after it) is dropped from the commands and from the counts.
 */
function parsePath(d, m) {
  const parts = String(d).trim().split(/\s+(?=[MLCZ])/); const commands = []; const counts = { M: 0, L: 0, C: 0, Z: 0 };
  for (const seg of parts) {
    const cmd = seg[0]; const n = (seg.slice(1).match(NUM) || []).map(Number);
    if (!['M', 'L', 'C', 'Z'].includes(cmd) || n.some(x => !Number.isFinite(x)) || n.length !== { M: 2, L: 2, C: 6, Z: 0 }[cmd]) return null;
    const pts = []; for (let i = 0; i < n.length; i += 2) pts.push(applyM(m, n[i], n[i + 1]));
    commands.push([cmd, ...pts.flat()]);
  }
  while (commands.length && commands[commands.length - 1][0] === 'M') commands.pop();
  if (commands.length && commands[0][0] !== 'M') return null; // a draw before any move is not a path cairo writes
  for (const c of commands) counts[c[0]] += 1;
  if (!commands.length) return null;
  const pts = []; let cur = null; let start = null;
  for (const c of commands) {
    if (c[0] === 'M') { cur = [c[1], c[2]]; start = cur; pts.push(cur); } else if (c[0] === 'L') { cur = [c[1], c[2]]; pts.push(cur); } else if (c[0] === 'C') {
      const b = cubicBBox(cur, [c[1], c[2]], [c[3], c[4]], [c[5], c[6]]); pts.push([b[0], b[1]], [b[2], b[3]]); cur = [c[5], c[6]];
    } else if (c[0] === 'Z') cur = start;
  }
  return { commands, bbox: bboxOf(pts), counts };
}

/** the shape of ONE path from its commands: line | rect | polyline | polygon | curve | compound (a thin filled rect stays `rect`: turning it into a line is #437's decision) */
function shapeOf(commands) {
  const subs = []; let cur = null;
  for (const c of commands) { if (c[0] === 'M') { cur = { pts: [[c[1], c[2]]], closed: false, curve: false }; subs.push(cur); } else if (cur) { if (c[0] === 'L') cur.pts.push([c[1], c[2]]); else if (c[0] === 'C') { cur.pts.push([c[5], c[6]]); cur.curve = true; } else if (c[0] === 'Z') cur.closed = true; } }
  const real = subs.filter(s => s.pts.length > 1 || s.closed);
  if (real.length === 0) return { shape: 'line', closed: false };
  if (real.length > 1) return { shape: 'compound', closed: real.every(s => s.closed) };
  const s = real[0]; const closed = s.closed;
  if (s.curve) return { shape: 'curve', closed };
  let pts = s.pts; const first = pts[0]; const last = pts[pts.length - 1];
  if (closed && pts.length > 1 && first[0] === last[0] && first[1] === last[1]) pts = pts.slice(0, -1);
  if (!closed && pts.length === 2) return { shape: 'line', closed };
  if (!closed) return { shape: 'polyline', closed };
  if (pts.length === 4) {
    const ax = pts.every((p, i) => { const q = pts[(i + 1) % 4]; return p[0] === q[0] || p[1] === q[1]; });
    const xs = new Set(pts.map(p => p[0])); const ys = new Set(pts.map(p => p[1]));
    if (ax && xs.size === 2 && ys.size === 2) return { shape: 'rect', closed };
  }
  return { shape: 'polygon', closed };
}

/** pairs of [x0, y0, x1, y1] when a clip path is a plain axis-aligned rectangle; null for anything else */
function rectOfClip(commands) { const sh = shapeOf(commands); if (sh.shape !== 'rect') return null; const xs = []; const ys = []; for (const c of commands) if (c[0] === 'M' || c[0] === 'L') { xs.push(c[1]); ys.push(c[2]); } return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]; }

// ---- the SVG scan ------------------------------------------------------------------------------------------------------------------------------------------------------------

const CONTAINER = new Set(['defs', 'mask', 'clipPath', 'pattern', 'filter', 'linearGradient', 'radialGradient', 'symbol']);
const LEAF = new Set(['path', 'use', 'rect', 'stop', 'image', 'feColorMatrix', 'feImage', 'feBlend', 'feComposite']);

function paintOf(a, kind, defs) {
  const v = a[kind]; if (!v || v === 'none') return null;
  const url = /^url\(#(.+)\)$/.exec(v);
  if (url) { const ref = url[1]; const g = defs.gradients[ref]; return /linear|radial/.test(ref) ? { paint: 'gradient', ref, stopCount: g ? g.stops : null } : { paint: 'pattern', ref }; }
  return { rgb: colourOf(v), opacity: Number(a[`${kind}-opacity`] ?? 1) };
}

/**
 * svg text of ONE page -> { status: 'EXTRACTED'|'NOT_EXTRACTED:<CODE>', frame: { widthPt, heightPt }, elements: [paint order], counts: { paths, images, textGlyphRuns }, unsupported: [{ flag, detail }] }
 * codes: SVG_UNPARSEABLE (no <svg> frame) | BLEND_OR_COMPOSITE (the body is a filter group) | TOO_MANY_ELEMENTS. An `EXTRACTED` page with 0 elements is a MEASURED zero.
 * Elements carry NO key / id / classification yet (see `inventoryPage`); `images` placements carry the SVG-derived fields only (see `pairImages`).
 */
function scanPageSvg(svg, { detail = 'summary', caps = {} } = {}) {
  const cap = { ...DEFAULT_CAPS, ...caps };
  const out = { status: 'EXTRACTED', frame: null, elements: [], counts: { paths: 0, images: 0, textGlyphRuns: 0 }, unsupported: [] };
  const flagPage = (flag, extra = {}) => { if (!out.unsupported.some(u => u.flag === flag)) out.unsupported.push({ flag, ...extra }); };
  const defs = { gradients: {}, images: {}, clips: {} };
  const stack = []; let order = 0; let m; const tagRe = /<(\/?)([A-Za-z]+)\b([^>]*?)(\/?)>/g; let svgSeen = false; let openClip = null;
  while ((m = tagRe.exec(svg))) {
    const [, close, name, rest, selfClose] = m;
    if (close) { if (name === 'clipPath') openClip = null; while (stack.length && stack[stack.length - 1].name !== name) stack.pop(); stack.pop(); continue; }
    const a = attrsOf(rest); const inDefs = stack.some(s => CONTAINER.has(s.name));
    if (name === 'svg' && !svgSeen) {
      svgSeen = true; const w = parseFloat(a.width); const h = parseFloat(a.height); const vb = (a.viewBox || '').split(/\s+/).map(Number);
      if (!Number.isFinite(w) || !Number.isFinite(h) || vb.length !== 4 || vb.some(x => !Number.isFinite(x))) return { ...out, status: 'NOT_EXTRACTED:SVG_UNPARSEABLE', unsupported: [{ flag: 'SVG_UNPARSEABLE', detail: 'no readable width / height / viewBox' }] };
      out.frame = { widthPt: w, heightPt: h };
    }
    if (name === 'linearGradient' || name === 'radialGradient') { if (a.id) defs.gradients[a.id] = { stops: 0 }; stack.push({ name, attrs: a, gradient: a.id }); continue; }
    if (name === 'stop') { const g = [...stack].reverse().find(s => s.gradient); if (g && defs.gradients[g.gradient]) defs.gradients[g.gradient].stops += 1; continue; }
    if (name === 'image' && a.id) defs.images[a.id] = { w: Number(a.width), h: Number(a.height) };
    if (name === 'clipPath') { openClip = a.id || null; if (openClip) defs.clips[openClip] = { rect: null, ok: false }; }
    if (inDefs && openClip && name === 'rect' && defs.clips[openClip]) { const x = Number(a.x ?? 0); const y = Number(a.y ?? 0); defs.clips[openClip] = { rect: [x, y, x + Number(a.width), y + Number(a.height)], ok: true }; }
    if (inDefs && openClip && name === 'path' && defs.clips[openClip] && a.d) { const pp = parsePath(a.d, matrixOf(a.transform)); defs.clips[openClip] = { rect: pp ? rectOfClip(pp.commands) : null, ok: !!pp }; }
    if (!inDefs && name === 'g' && a.filter) flagPage('BLEND_OR_COMPOSITE', { detail: `the page body is a filter group (${a.filter})` });
    if (!inDefs && name === 'rect' && out.unsupported.some(u => u.flag === 'BLEND_OR_COMPOSITE')) continue;
    if (!inDefs && name === 'path') {
      const mt = matrixOf(a.transform); const pp = parsePath(a.d, mt);
      if (!pp) { flagPage('PATH_UNPARSEABLE', { detail: 'a path used a command other than absolute M L C Z' }); continue; }
      const clips = stack.filter(s => s.attrs['clip-path']).map(s => /^url\(#(.+)\)$/.exec(s.attrs['clip-path'])).map(u => (u ? defs.clips[u[1]] || { rect: null, ok: false } : { rect: null, ok: false }));
      const fill = paintOf(a, 'fill', defs); const strokeBase = paintOf(a, 'stroke', defs);
      const widthPt = Number(a['stroke-width']);
      const stroke = strokeBase ? { ...strokeBase, widthPt, dashPt: a['stroke-dasharray'] ? a['stroke-dasharray'].split(/[ ,]+/).map(Number) : null, strokeOutsetPt: Number.isFinite(widthPt) ? widthPt / 2 : null } : null;
      const sh = shapeOf(pp.commands); const flags = [];
      if (fill && fill.paint === 'gradient') flags.push('GRADIENT_FILL'); if (fill && fill.paint === 'pattern') flags.push('PATTERN_FILL');
      if (stroke && stroke.paint) flags.push(stroke.paint === 'gradient' ? 'GRADIENT_STROKE' : 'PATTERN_STROKE');
      if (stroke && widthPt === HAIRLINE_PT) flags.push('STROKE_HAIRLINE_NORMALISED');
      let visible = null; let clipped = false;
      if (clips.length) { clipped = true; flags.push('CLIPPED'); if (clips.every(c => c.ok && c.rect)) { visible = pp.bbox; for (const c of clips) visible = visible && intersect(visible, c.rect); } else flags.push('CLIP_NOT_RECTANGULAR'); }
      const e = { order: order++, type: 'path', bboxPt: pp.bbox.map(round2), bboxKind: 'exact', fill, stroke, segments: pp.counts, shape: sh.shape, closed: sh.closed, clipped, visibleBboxPt: clipped ? (visible ? visible.map(round2) : null) : undefined, flags };
      if (detail === 'geometry') { const all = pp.commands; const keep = all.slice(0, cap.maxGeometrySegments); e.geometry = keep.map(c => [c[0], ...c.slice(1).map(round2)]); if (all.length > keep.length) e.geometryTruncated = true; }
      out.elements.push(e); out.counts.paths += 1;
    }
    if (!inDefs && name === 'use') {
      const href = a['xlink:href'] || a.href || '';
      if (/^#glyph-/.test(href)) out.counts.textGlyphRuns += 1;
      else if (/^#source-/.test(href)) {
        const id = href.slice(1); const mt = matrixOf(a.transform); const def = defs.images[id];
        if (!def || !mt) { flagPage('USE_UNRESOLVED', { detail: `a placement of ${id} has no image definition or matrix` }); continue; }
        const det = mt[0] * mt[3] - mt[1] * mt[2]; const mirrored = det < 0; const maskedBy = [...stack].some(s => s.attrs.mask);
        const rot = mirrored ? Math.atan2(-mt[1], -mt[0]) : Math.atan2(mt[1], mt[0]);
        out.elements.push({ order: order++, type: 'image', bboxPt: frameOfMatrix(mt, def.w, def.h).map(round2), bboxKind: 'exact', matrix: mt.map(round2), rotationDeg: round2(rot * 180 / Math.PI) + 0, mirrored, pixelSize: [def.w, def.h], colourSpace: null, bpc: null, encoding: null, hasSoftMask: maskedBy, inline: null, ppiReported: null, clipped: [...stack].some(s => s.attrs['clip-path']), flags: maskedBy ? ['SOFT_MASK'] : [] });
        out.counts.images += 1;
      }
    }
    if (!selfClose && !LEAF.has(name)) stack.push({ name, attrs: a });
  }
  if (!svgSeen) return { ...out, status: 'NOT_EXTRACTED:SVG_UNPARSEABLE', unsupported: [{ flag: 'SVG_UNPARSEABLE', detail: 'no <svg> element' }] };
  if (out.unsupported.some(u => u.flag === 'BLEND_OR_COMPOSITE')) return { ...out, status: 'NOT_EXTRACTED:BLEND_OR_COMPOSITE', elements: [], counts: { paths: 0, images: 0, textGlyphRuns: out.counts.textGlyphRuns } };
  if (out.counts.paths + out.counts.images > cap.maxElements) { flagPage('TOO_MANY_ELEMENTS', { detail: `${out.counts.paths + out.counts.images} elements, the cap is ${cap.maxElements}` }); return { ...out, status: 'NOT_EXTRACTED:TOO_MANY_ELEMENTS', elements: [] }; }
  return out;
}

// ---- pdfimages -list ---------------------------------------------------------------------------------------------------------------------------------------------------

/** `pdfimages -list` text -> rows [{ type: 'image'|'smask'|'mask'|'stencil', width, height, color, comp, bpc, enc, inline, ppi: [x, y] }] in table order; a header-only table is [] */
function parseImagesList(text) {
  const rows = [];
  for (const line of String(text).split('\n').slice(2)) {
    const f = line.trim().split(/\s+/); if (f.length < 14) continue;
    const row = { page: Number(f[0]), type: f[2], width: Number(f[3]), height: Number(f[4]), color: f[5], comp: Number(f[6]), bpc: Number(f[7]), enc: f[8], inline: f[10] === '[inline]', ppi: [Number(f[f.length - 4]), Number(f[f.length - 3])] };
    if (![row.width, row.height, row.bpc, ...row.ppi].every(Number.isFinite)) continue;
    rows.push(row);
  }
  return rows;
}

/**
 * pairs the SVG image placements (in paint order) with the `image` rows of `pdfimages -list` (in table order), VERIFIED by pixel size. An `smask` row belongs to the image row before it.
 * -> { ok, images (a NEW array of the filled elements), flag } ; a count or size mismatch is `IMAGE_TABLE_MISMATCH` and the images keep their SVG-derived fields (the table fields stay null) -- never paired by guess.
 */
function pairImages(placements, rows) {
  const imgRows = []; for (const r of rows) { if (r.type === 'smask' || r.type === 'mask') { if (imgRows.length) imgRows[imgRows.length - 1].softMask = true; } else imgRows.push({ ...r, softMask: false }); }
  const mismatch = imgRows.length !== placements.length || placements.some((p, i) => !p.pixelSize || p.pixelSize[0] !== imgRows[i].width || p.pixelSize[1] !== imgRows[i].height);
  if (mismatch) return { ok: false, flag: 'IMAGE_TABLE_MISMATCH', detail: `${placements.length} placements in the SVG, ${imgRows.length} image rows in pdfimages (or a pixel size differs)`, images: placements.map(p => ({ ...p })) };
  return { ok: true, images: placements.map((p, i) => { const r = imgRows[i]; const soft = p.hasSoftMask || r.softMask; return { ...p, colourSpace: r.color, bpc: r.bpc, encoding: r.enc, inline: r.inline, ppiReported: r.ppi, hasSoftMask: soft, flags: soft && !p.flags.includes('SOFT_MASK') ? [...p.flags, 'SOFT_MASK'] : p.flags }; }) };
}

// ---- identity, classification, the page ----------------------------------------------------------------------------------------------------------------------------

const NEEDS_APPROX = new Set(['GRADIENT_FILL', 'PATTERN_FILL', 'GRADIENT_STROKE', 'PATTERN_STROKE', 'CLIPPED', 'SOFT_MASK', 'STROKE_HAIRLINE_NORMALISED']);
/** the PDF-side classification (the DOCX capability itself is NOT measured here): NEEDS_APPROXIMATION when any flag is in the approximation set, else NATIVE_CANDIDATE. `AMBIGUOUS` is never assigned per element (design 3.7). */
const classifyElement = e => (e.flags.some(f => NEEDS_APPROX.has(f)) ? 'NEEDS_APPROXIMATION' : 'NATIVE_CANDIDATE');

/** a stable key for THESE bytes and THIS engine: the first 12 hex of sha256 over the canonical string, plus the ordinal among identical keys on the page */
function keyOf(page, e) {
  const paint = p => (p ? (p.paint ? `${p.paint}:${p.ref}` : `${(p.rgb || []).join(',')}@${p.opacity}${p.widthPt !== undefined ? `w${p.widthPt}d${(p.dashPt || []).join('/')}` : ''}`) : '-');
  const s = e.type === 'path' ? [page, 'path', e.bboxPt.map(v => v.toFixed(2)).join(','), paint(e.fill), paint(e.stroke), `${e.segments.M}${e.segments.L}${e.segments.C}${e.segments.Z}`].join('|')
    : [page, 'image', e.bboxPt.map(v => v.toFixed(2)).join(','), (e.pixelSize || []).join('x'), e.matrix.join(',')].join('|');
  return crypto.createHash('sha256').update(s).digest('hex').slice(0, 12);
}

/** the frame the SVG was drawn in vs the pdfinfo frame (both pt): null when they agree within the tolerance, else the named code */
function frameProblem(svgFrame, pdfFrame, tol = FRAME_TOL_PT) {
  if (!svgFrame || !pdfFrame) return 'FRAME_MISMATCH';
  return Math.abs(svgFrame.widthPt - pdfFrame.widthPt) <= tol && Math.abs(svgFrame.heightPt - pdfFrame.heightPt) <= tol ? null : 'FRAME_MISMATCH';
}

/**
 * ONE page: { page, svg, imagesText, pdfFrame ({ widthPt, heightPt } from pdfinfo + frameOf), box, detail, caps } -> the page object of the contract (design section 2):
 * { page, status, frame: { widthPt, heightPt, box }, counts, elements (id, key, classification added), unsupported, truncated }.
 */
const TILE_REPEAT_RANGE = 2; // pattern repetitions tried on each side of the base tile (25 positions at most)
const r3 = v => Math.round(v * 1000) / 1000;
const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
const attr = (tag, name) => { const m = new RegExp(`(?:^|[\\s<])${name}="([^"]*)"`).exec(tag); return m ? m[1] : null; };
// ---- where a raster IMAGE is actually painted on a page (GH #463 U1a; moved here for the GH #456 pattern-image follow-up) -- the DS paints a picture as a JPEG through a PATTERN, which neither the <image>/<use> scan above nor `pdfimages -list` sees -----------------------------------------------------------------------------------------------------------------------------
const mul = (p, q) => [p[0] * q[0] + p[2] * q[1], p[1] * q[0] + p[3] * q[1], p[0] * q[2] + p[2] * q[3], p[1] * q[2] + p[3] * q[3], p[0] * q[4] + p[2] * q[5] + p[4], p[1] * q[4] + p[3] * q[5] + p[5]]; // p . q (q applied first)
const IDENT = [1, 0, 0, 1, 0, 0];
/** the tile index [i, j] (pattern space) under the page-space point `pt`, for the pattern matrix `m` (page = m . pattern); [0, 0] when the matrix is singular or the tile size unknown */
function tileOf(m, pt, pw, ph) {
  const det = m[0] * m[3] - m[1] * m[2]; if (!pw && !ph) return [0, 0]; if (!Number.isFinite(det) || Math.abs(det) < 1e-9) return [0, 0];
  const dx = pt[0] - m[4]; const dy = pt[1] - m[5]; const x = (m[3] * dx - m[2] * dy) / det; const y = (-m[1] * dx + m[0] * dy) / det;
  return [pw ? Math.floor(x / pw) : 0, ph ? Math.floor(y / ph) : 0];
}
const area = b => (b ? Math.max(0, b[2] - b[0]) * Math.max(0, b[3] - b[1]) : 0);
const inter = (a, b) => { if (!a || !b) return null; const r = [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])]; return r[0] < r[2] && r[1] < r[3] ? r : null; };
const pathBox = d => { const n = String(d || '').match(/-?\d+(?:\.\d+)?/g); if (!n || n.length < 4 || n.length % 2) return null; const xs = []; const ys = []; for (let i = 0; i < n.length; i += 2) { xs.push(Number(n[i])); ys.push(Number(n[i + 1])); } return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]; };
const hrefOf = tag => { const m = /(?:xlink:)?href="#([^"]+)"/.exec(tag); return m ? m[1] : null; };

/**
 * rasterPaintsOfSvg(svg, frame) -> { ok: true, imageCount, paints: [...], unresolved: [...] } | { ok: false, reason }.
 * paint: { via: 'pattern' | 'image', imageId, imagePx: [w, h], imageBboxPt, paintedBboxPt, visibleBboxPt, coverageOfPage }. coverageOfPage = the area of (image rectangle . painted shape . page frame) over the frame area, rounded to 3 decimals.
 * unresolved: a pattern-filled shape whose pattern holds no image (a vector pattern), named `PATTERN_HAS_NO_IMAGE`, with the shape's box -- never counted as a raster and never silently dropped.
 */
function rasterPaintsOfSvg(svg, frame) {
  if (typeof svg !== 'string' || !/<svg\b/.test(svg)) return { ok: false, reason: 'SVG_MISSING' };
  if (!isObj(frame) || !(frame.widthPt > 0) || !(frame.heightPt > 0)) return { ok: false, reason: 'FRAME_MISSING' };
  const pageBox = [0, 0, frame.widthPt, frame.heightPt];
  const defsEnd = svg.indexOf('</defs>'); const defs = defsEnd >= 0 ? svg.slice(0, defsEnd) : ''; const body = defsEnd >= 0 ? svg.slice(defsEnd) : svg;
  const images = {}; for (const m of defs.matchAll(/<image\b[^>]*>/g)) { const id = attr(m[0], 'id'); const w = Number(attr(m[0], 'width')); const h = Number(attr(m[0], 'height')); if (id && w > 0 && h > 0) images[id] = { id, w, h }; }
  // groups in the defs: id -> the uses inside (href + transform); patterns: id -> { transform, href }
  const groups = {}; for (const m of defs.matchAll(/<g\b([^>]*)>([\s\S]*?)<\/g>/g)) { const id = attr(m[1], 'id'); if (id) groups[id] = [...m[2].matchAll(/<use\b[^>]*>/g)].map(u => ({ href: hrefOf(u[0]), m: matrixOf(attr(u[0], 'transform')) || IDENT })); }
  const patterns = {}; for (const m of defs.matchAll(/<pattern\b([^>]*)>([\s\S]*?)<\/pattern>/g)) { const id = attr(m[1], 'id'); const u = /<use\b[^>]*>/.exec(m[2]); if (id) patterns[id] = { m: matrixOf(attr(m[1], 'patternTransform')) || IDENT, href: u ? hrefOf(u[0]) : null, tile: { w: Number(attr(m[1], 'width')), h: Number(attr(m[1], 'height')) } }; }
  const imagesIn = (id, m, seen = new Set()) => { // every image reachable from `id` under the matrix m
    if (seen.has(id)) return []; seen.add(id);
    if (images[id]) return [{ image: images[id], m }];
    return (groups[id] || []).flatMap(u => (u.href ? imagesIn(u.href, mul(m, u.m), seen) : []));
  };
  const paints = []; const unresolved = [];
  const stack = [IDENT];
  for (const t of body.matchAll(/<g\b[^>]*>|<\/g>|<(?:rect|path|use|image)\b[^>]*>/g)) {
    const tag = t[0];
    if (tag === '</g>') { if (stack.length > 1) stack.pop(); continue; }
    const cur = stack[stack.length - 1];
    if (tag.startsWith('<g')) { stack.push(mul(cur, matrixOf(attr(tag, 'transform')) || IDENT)); continue; }
    const fill = attr(tag, 'fill'); const pat = fill && /^url\(#([^)]+)\)$/.exec(fill);
    if (pat && (tag.startsWith('<rect') || tag.startsWith('<path'))) {
      const painted = tag.startsWith('<rect') ? [Number(attr(tag, 'x') || 0), Number(attr(tag, 'y') || 0), Number(attr(tag, 'x') || 0) + Number(attr(tag, 'width')), Number(attr(tag, 'y') || 0) + Number(attr(tag, 'height'))] : pathBox(attr(tag, 'd'));
      const pp = patterns[pat[1]]; const found = pp && pp.href ? imagesIn(pp.href, IDENT).map(f => ({ ...f, pm: pp.m })) : [];
      if (!painted || painted.some(v => !Number.isFinite(v))) { unresolved.push({ pattern: pat[1], reason: 'PAINTED_SHAPE_UNREADABLE' }); continue; }
      if (!found.length) { unresolved.push({ pattern: pat[1], reason: 'PATTERN_HAS_NO_IMAGE', paintedBboxPt: painted.map(r3) }); continue; }
      const box = frameOfMatrix(mul(cur, [painted[2] - painted[0], 0, 0, painted[3] - painted[1], painted[0], painted[1]]), 1, 1); // the painted shape in page space (identity group stack: unchanged)
      // a pattern TILES: the image sits inside one tile (pw x ph in pattern space) and the tile repeats; the painted shape shows the repetition that falls on it (measured: a 1 in picture is a 144 x 144 tile whose copy at (+1, +1) lies on the page)
      const reps = []; const span = TILE_REPEAT_RANGE; const pw = pp.tile && pp.tile.w > 0 ? pp.tile.w : 0; const ph = pp.tile && pp.tile.h > 0 ? pp.tile.h : 0;
      // GH #464 U1a: the pattern translation is NOT reduced modulo the tile (the DS header logo sits 11 tiles from the origin) -- the search is centred on the tile that contains the painted shape's centre
      const [i0, j0] = tileOf(mul(cur, pp.m), [(box[0] + box[2]) / 2, (box[1] + box[3]) / 2], pw, ph);
      for (let i = pw ? i0 - span : 0; i <= (pw ? i0 + span : 0); i += 1) for (let j = ph ? j0 - span : 0; j <= (ph ? j0 + span : 0); j += 1) reps.push([i * pw, j * ph]);
      let any = false;
      for (const f of found) for (const [tx, ty] of reps) {
        const ib = frameOfMatrix(mul(cur, mul(f.pm, mul([1, 0, 0, 1, tx, ty], f.m))), f.image.w, f.image.h);
        const vis = inter(inter(ib, box), pageBox);
        if (!vis && reps.length > 1) continue;
        any = true;
        paints.push({ via: 'pattern', imageId: f.image.id, imagePx: [f.image.w, f.image.h], imageBboxPt: ib.map(r3), paintedBboxPt: box.map(r3), visibleBboxPt: vis ? vis.map(r3) : null, coverageOfPage: vis ? r3(area(vis) / area(pageBox)) : 0 });
      }
      if (!any) paints.push({ via: 'pattern', imageId: found[0].image.id, imagePx: [found[0].image.w, found[0].image.h], imageBboxPt: null, paintedBboxPt: box.map(r3), visibleBboxPt: null, coverageOfPage: 0 });
      continue;
    }
    if (tag.startsWith('<use')) {
      const id = hrefOf(tag); if (!id || !images[id]) continue; // a glyph or a group use: not a direct image paint (a group of the defs is reached through its pattern)
      const ib = frameOfMatrix(mul(cur, matrixOf(attr(tag, 'transform')) || IDENT), images[id].w, images[id].h);
      const vis = inter(ib, pageBox);
      paints.push({ via: 'image', imageId: id, imagePx: [images[id].w, images[id].h], imageBboxPt: ib.map(r3), paintedBboxPt: null, visibleBboxPt: vis ? vis.map(r3) : null, coverageOfPage: vis ? r3(area(vis) / area(pageBox)) : 0 });
    }
  }
  return { ok: true, imageCount: Object.keys(images).length, paints, unresolved };
}


/**
 * `patternImages` (default false, an INTERNAL option of the render-pairing handlers -- the registered `pdf_graphics_inventory` output is unchanged): also resolve the pictures the DS paints through a PATTERN (`rasterPaintsOfSvg`) and report them as `patternImages` of the page:
 * [{ order, imageBboxPt, visibleBboxPt, paintedBboxPt, imagePx, coverageOfPage }] -- `order` is the paint order of the pattern-filled `<path>` element when the painted shape is one (a `<rect>` is not scanned: it gets 1000000 + its index, i.e. after every scanned element).
 */
function inventoryPage({ page, svg, imagesText, pdfFrame, box = 'media', detail = 'summary', caps = {}, patternImages = false }) {
  const scan = scanPageSvg(svg, { detail, caps });
  const base = { page, status: scan.status, frame: scan.frame ? { ...scan.frame, box } : null, counts: scan.counts, elements: [], unsupported: [...scan.unsupported], truncated: false };
  if (scan.status !== 'EXTRACTED') return base;
  const fp = frameProblem(scan.frame, pdfFrame);
  if (fp) return { ...base, status: `NOT_EXTRACTED:${fp}`, unsupported: [...base.unsupported, { flag: fp, detail: 'the SVG frame differs from the pdfinfo frame' }] };
  const placements = scan.elements.filter(e => e.type === 'image');
  let paired = { images: placements, ok: true };
  if (placements.length) {
    paired = pairImages(placements, parseImagesList(imagesText || ''));
    if (!paired.ok) base.unsupported.push({ flag: paired.flag, detail: paired.detail });
  }
  const byOrder = new Map(paired.images.map(e => [e.order, e]));
  const seen = new Map();
  base.elements = scan.elements.map(e0 => { const e = e0.type === 'image' ? byOrder.get(e0.order) : e0; const k = keyOf(page, e); const n = seen.get(k) || 0; seen.set(k, n + 1);
    return { id: `p${page}-${e.order}`, key: `${k}-${n}`, ...e, classification: classifyElement(e) }; });
  if (patternImages) {
    const r = rasterPaintsOfSvg(svg, scan.frame); const near = (a, b) => Array.isArray(a) && Array.isArray(b) && a.length === 4 && a.every((v, i) => Math.abs(v - b[i]) <= 0.05);
    base.patternImages = r.ok ? r.paints.filter(p => p.via === 'pattern' && Array.isArray(p.imageBboxPt)).map((p, i) => { const el = scan.elements.find(e => e.type === 'path' && e.fill && e.fill.paint === 'pattern' && near(e.bboxPt, p.paintedBboxPt)); return { order: el ? el.order : 1000000 + i, imageBboxPt: p.imageBboxPt, visibleBboxPt: p.visibleBboxPt, paintedBboxPt: p.paintedBboxPt, imagePx: p.imagePx, coverageOfPage: p.coverageOfPage }; }) : [];
  }
  return base;
}

module.exports = { DEFAULT_CAPS, HAIRLINE_PT, FRAME_TOL_PT, colourOf, matrixOf, applyM, frameOfMatrix, cubicBBox, parsePath, shapeOf, rectOfClip, scanPageSvg, parseImagesList, pairImages, classifyElement, keyOf, frameProblem, inventoryPage, rasterPaintsOfSvg };
