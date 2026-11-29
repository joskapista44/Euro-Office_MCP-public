'use strict';

/**
 * GH #457 U1 (design: docs/GH457-U0-DOCX-RENDERED-LINES-OVERFLOW-AND-PAGINATION-DRIFT-DESIGN-20261124.md sections 3.1-3.3, 3.7): the PURE line reader of `docx_rendered_lines` -- the RENDERED LINES of a body element, read from the word boxes (#435) INSIDE the fragments the #456 pairing reported
 * (src/server/docx-rendered-objects.cjs). NO process is spawned and nothing is read from disk: arrays come in, plain objects go out.
 *
 * MEASURED facts this code stands on (the REAL Euro Office / DS render, 16 pages, capture 2026-11-24, U0d):
 *   a line is the set of word boxes whose vertical range overlaps the line's by `lineOverlap` of the smaller height (a top tolerance split a dot leader and a 16 pt word in an 11 pt line) -- on the capture every paragraph reads its true line count (1, 5, 11, 52, 56 lines; the spill of a 56-line paragraph over a page break is 29 + 27);
 *   a word broken at a line end after a REAL hyphen is drawn as TWO word boxes ("well-" / "known", "state-of-the-" / "art") -- the DOCX token is their concatenation (HYPHEN_IN_WORD);
 *   a token wider than its column is broken by CHARACTERS: a 42-character no-break-spaced run -> 23 + 19, a 34-character token in a text box -> 13 + 13 + 8 (TOKEN_SPLIT);
 *   a soft hyphen (w:softHyphen) did NOT produce a break on this engine in the capture (the line had room): SOFT_HYPHEN is a rule WITHOUT a real-engine observation, stated as such (the synthetic RED stands for it);
 *   the engine's own widow / orphan control WORKS: with it off a 4-line paragraph at a page edge is split 1 + 3 (ORPHAN_LINE) or 3 + 1 (WIDOW_LINE); with it on the same position gives the whole paragraph on the next page, or 2 + 2.
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)`, always echoed and overridable within BOUNDS. A line is the INK of its words (the union of their boxes), not the engine's line box.
 */

const { expectedItems } = require('./docx-body-structure.cjs');

const norm = s => String(s).normalize('NFC').replace(/[ ­]/g, ' ').replace(/\s+/g, ' ').trim();
const r2 = v => Math.round(v * 100) / 100;
const DEFAULT_THRESHOLDS = Object.freeze({
  lineOverlap: 0.5, // (start) a word is on the current line when its vertical range overlaps the line's range by at least this share of the SMALLER of the two heights (a dot leader sits 2.2 pt lower, a 16 pt word in a 11 pt line 12 pt higher: a top tolerance split both)
  containPt: 1,    // (start) a word belongs to a fragment when its centre is inside the fragment box grown by this
  minPitchPt: 6,   // (start) a median distance between consecutive line tops below this is overlapped ink (a tab leader), not a line pitch
});
const BOUNDS = Object.freeze({ lineOverlap: [0.1, 0.95], containPt: [0, 10], minPitchPt: [1, 30] });
/** { ok, thresholds } | { ok:false, reason } -- an unknown key, a non-number or an out-of-bounds value is a refusal, never clamped */
function resolveThresholds(overrides) {
  const out = { ...DEFAULT_THRESHOLDS };
  if (overrides === undefined || overrides === null) return { ok: true, thresholds: Object.freeze(out) };
  if (typeof overrides !== 'object' || Array.isArray(overrides)) return { ok: false, reason: 'thresholds must be an object' };
  for (const [k, v] of Object.entries(overrides)) {
    if (!Object.prototype.hasOwnProperty.call(BOUNDS, k)) return { ok: false, reason: `thresholds.${k} is not a known threshold` };
    const [lo, hi] = BOUNDS[k];
    if (typeof v !== 'number' || !Number.isFinite(v) || v < lo || v > hi) return { ok: false, reason: `thresholds.${k} must be a number ${lo}..${hi}` };
    out[k] = v;
  }
  return { ok: true, thresholds: Object.freeze(out) };
}

const median = a => { const s = [...a].sort((x, y) => x - y); return s.length ? s[Math.floor(s.length / 2)] : null; };
const union = ws => [Math.min(...ws.map(w => w.xMin)), Math.min(...ws.map(w => w.yMin)), Math.max(...ws.map(w => w.xMax)), Math.max(...ws.map(w => w.yMax))].map(r2);
const centreIn = (w, b, g) => { const cx = (w.xMin + w.xMax) / 2; const cy = (w.yMin + w.yMax) / 2; return cx >= b[0] - g && cx <= b[2] + g && cy >= b[1] - g && cy <= b[3] + g; };

/** the words of ONE fragment (any order) -> lines: a word joins the current line when its vertical range overlaps the line's by at least `overlap` of the smaller height; the words of a line read left to right */
function linesOfWords(words, overlap = DEFAULT_THRESHOLDS.lineOverlap) {
  const ws = [...words].sort((a, b) => a.yMin - b.yMin || a.xMin - b.xMin); const groups = [];
  for (const w of ws) {
    const g = groups[groups.length - 1];
    if (g) { const lo = Math.max(g.lo, w.yMin); const hi = Math.min(g.hi, w.yMax); if (hi - lo >= overlap * Math.min(g.hi - g.lo, w.yMax - w.yMin)) { g.ws.push(w); g.lo = Math.min(g.lo, w.yMin); g.hi = Math.max(g.hi, w.yMax); continue; } }
    groups.push({ ws: [w], lo: w.yMin, hi: w.yMax });
  }
  return groups.map(g => { const s = [...g.ws].sort((a, b) => a.xMin - b.xMin); return { text: s.map(w => w.text).join(' '), words: s, bboxPt: union(s) }; });
}

/**
 * the reason each line break is, from the DOCX tokens of the element: the last word of a line `a` and the first word of the next line `b` are PIECES of one DOCX token when the token starts with `a + b`: a HYPHEN_IN_WORD when `a` ends with "-" and `a + b` IS the token (the hyphen is the
 * word's own), a SOFT_HYPHEN when `a` without its "-" plus `b` is the token (never observed on the real engine), a TOKEN_SPLIT when the engine broke a token wider than its column by CHARACTERS (a chain: the next break continues the SAME token). Anything else is a plain WRAP between words.
 * `breaks` = [{ a, b }] in reading order across fragments -> one kind (or null) per break.
 */
function breakKinds(breaks, tokens) {
  const set = [...new Set(tokens.map(norm))]; let pending = null;
  return breaks.map(({ a, b }) => {
    const x = norm(a); const y = norm(b);
    if (pending && pending.last === x && pending.token.startsWith(pending.acc + y)) { pending = pending.acc + y === pending.token ? null : { ...pending, acc: pending.acc + y, last: y }; return 'TOKEN_SPLIT'; }
    pending = null;
    if (!x || !y) return null;
    if (x.endsWith('-') && set.includes(x + y)) return 'HYPHEN_IN_WORD';
    if (x.endsWith('-') && set.includes(x.slice(0, -1) + y)) return 'SOFT_HYPHEN';
    const t = set.find(c => c.startsWith(x + y) && c.length >= (x + y).length);
    if (t) { if (t.length > (x + y).length) pending = { token: t, acc: x + y, last: y }; return 'TOKEN_SPLIT'; }
    return null;
  });
}

/**
 * fragments = [{ page, bboxPt }] (the #456 element's), wordPages = [{ words }] (index = page - 1), tokens = the DOCX tokens of the element (strings; the joined spelling of a hyphen-broken word is among them), opts.thresholds
 * -> { fragments:[{ page, lines:[{ text, bboxPt, breakAfter, words }] }], lineCount, flags, hyphens:[{ kind, token }] }
 * `breakAfter`: WRAP | HYPHEN_IN_WORD | SOFT_HYPHEN | TOKEN_SPLIT | PAGE_END (the last line of a fragment that continues) | PARAGRAPH_END. flags: ORPHAN_LINE | WIDOW_LINE | HYPHEN_IN_WORD | SOFT_HYPHEN | TOKEN_SPLIT_ACROSS_LINES.
 */
function readLines({ fragments, wordPages, tokens = [], thresholds = DEFAULT_THRESHOLDS }) {
  const th = thresholds; const hyphens = [];
  const frs = (fragments || []).map(fr => ({ page: fr.page, lines: linesOfWords(((wordPages[fr.page - 1] || { words: [] }).words).filter(w => centreIn(w, fr.bboxPt, th.containPt)), th.lineOverlap) }));
  const flat = frs.flatMap((f, fi) => f.lines.map((l, li) => ({ f, fi, l, li }))); const brk = [];
  flat.forEach((e, k) => { const nx = flat[k + 1]; if (nx) brk.push({ a: e.l.words[e.l.words.length - 1].text, b: nx.l.words[0].text }); });
  const kinds = breakKinds(brk, tokens);
  flat.forEach((e, k) => {
    const kind = kinds[k] || null; if (kind && kind !== 'TOKEN_SPLIT') hyphens.push({ kind, token: norm(e.l.words[e.l.words.length - 1].text) });
    e.l.breakAfter = kind || (e.li < e.f.lines.length - 1 ? 'WRAP' : e.fi < frs.length - 1 ? 'PAGE_END' : 'PARAGRAPH_END');
  });
  const flags = [];
  if (frs.length > 1) { if (frs[0].lines.length === 1) flags.push('ORPHAN_LINE'); if (frs[frs.length - 1].lines.length === 1) flags.push('WIDOW_LINE'); }
  for (const k of ['HYPHEN_IN_WORD', 'SOFT_HYPHEN']) if (hyphens.some(h => h.kind === k)) flags.push(k);
  if (kinds.includes('TOKEN_SPLIT')) flags.push('TOKEN_SPLIT_ACROSS_LINES');
  return { fragments: frs, lineCount: frs.reduce((a, f) => a + f.lines.length, 0), flags, hyphens };
}

/**
 * the per-element METRICS the drift core compares (design 3.7): page, top / bottom / left / right of the ink, lines, tokens per line, glyph width per character, the median distance between line tops, a picture's height.
 * `elements` = the #456 pairing's elements (index, status, fragments), `lines` = Map(index -> readLines answer), `pictures` = the #456 pairing's pictures ({ element, status, page, bboxPt }); -> one record per element, `kind` text | picture | none.
 */
function elementMetrics({ elements, lines, pictures = [], thresholds = DEFAULT_THRESHOLDS }) {
  return elements.map(e => {
    const m = { index: e.index, kind: 'none' }; const rl = lines.get(e.index); const ls = rl ? rl.fragments.flatMap(f => f.lines) : [];
    if (ls.length) {
      const ws = ls.flatMap(l => l.words); const chars = ws.reduce((a, w) => a + w.text.length, 0);
      const pitches = rl.fragments.flatMap(f => f.lines.slice(1).map((l, k) => l.bboxPt[1] - f.lines[k].bboxPt[1])); const pitch = median(pitches);
      Object.assign(m, { kind: 'text', page: rl.fragments[0].page, pages: rl.fragments.map(f => f.page), top: ls[0].bboxPt[1], bottom: ls[ls.length - 1].bboxPt[3], left: Math.min(...ls.map(l => l.bboxPt[0])), right: Math.max(...ls.map(l => l.bboxPt[2])), lines: ls.length, breaks: ls.map(l => l.words.length), widthPerChar: ws.reduce((a, w) => a + (w.xMax - w.xMin), 0) / Math.max(1, chars), pitch: pitch !== null && pitch >= thresholds.minPitchPt ? pitch : null });
    } else {
      const pic = pictures.find(p => p.element === e.index && p.status === 'PAIRED');
      if (pic) Object.assign(m, { kind: 'picture', page: pic.page, top: pic.bboxPt[1], bottom: pic.bboxPt[3], left: pic.bboxPt[0], height: pic.bboxPt[3] - pic.bboxPt[1] });
    }
    return m;
  });
}

/**
 * the whole document: elements = the DOCX body elements (docx-body-structure), pairing = the #456 pairRendered answer over the SAME render, wordPages = [{ words }] -> Map(element index -> readLines answer), with LINE_COUNT_DIFFERS_FROM_PAIRING added to the flags
 * when the lines read here are not the line count the pairing itself reported (a fragment box that holds words of another element). A table element is not read here (the #452 core owns its cells).
 */
function readAllLines({ elements, pairing, wordPages, thresholds = DEFAULT_THRESHOLDS }) {
  const out = new Map(); const byIdx = new Map(elements.map(e => [e.index, e]));
  for (const pe of pairing.elements) {
    const e = byIdx.get(pe.index); if (!e || e.kind === 'table' || !pe.fragments.length) continue;
    const rl = readLines({ fragments: pe.fragments, wordPages, tokens: expectedItems(e.segments).filter(i => i.t === 'word').map(i => i.v), thresholds });
    if (rl.lineCount !== pe.lines) rl.flags.push('LINE_COUNT_DIFFERS_FROM_PAIRING');
    out.set(pe.index, rl);
  }
  return out;
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, linesOfWords, breakKinds, readLines, readAllLines, elementMetrics, centreIn };
