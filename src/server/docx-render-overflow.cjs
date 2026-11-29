'use strict';

/**
 * GH #457 U1 (design: docs/GH457-U0-DOCX-RENDERED-LINES-OVERFLOW-AND-PAGINATION-DRIFT-DESIGN-20261124.md sections 3.5-3.6): the PURE overflow core of `docx_rendered_lines` -- text that sits OUTSIDE its container in the render. It builds on the landed #442 geometry (src/server/shape-overflow-from-render.cjs: the first paragraph
 * anchors the box, `confirmedAndAmbiguous` separates the box's own words from coincidences) and adds what that core names as not measured. Words (#435) and vector paths (#436) come in, plain objects go out; nothing is spawned.
 *
 * MEASURED facts this code stands on (the REAL Euro Office / DS render, capture 2026-11-24, U0d, five text boxes):
 *   the engine does NOT clip: every word of an overflowing box is in the text layer, drawn past the box's bottom edge (30 of 30 words);
 *   the box is DRAWN as a closed rectangle path of exactly the declared size ([72,96,222,143] for a 150 x 47 pt box); the first word's box sits 7.7 pt right of the drawn corner with the default insets (0.5 pt with no insets), 5.58 pt above its top edge with no insets (the word box carries the font ascent). The #442 rectangle (first word + the stored extent) is
 *     therefore 7.7 pt too far right and 2 pt too high with default insets: the PATH is authoritative when it exists;
 *   a word line that straddles the bottom edge is neither inside nor below: the no-inset box had 15 words wholly below its edge and 6 whose word boxes cross it (the #442 core counted 18 "below");
 *   a token wider than the box is NOT drawn past the right edge: the engine breaks it by CHARACTERS over several lines (34 characters -> 13 + 13 + 8) -- so the token is "missing" from the text layer as a whole and present as consecutive pieces (TOKEN_CHAR_WRAPPED), and a horizontal overflow
 *     was NOT observed (HORIZONTAL_OVERFLOW stays a rule without a real-engine observation, stated as such);
 *   an auto-grow box (spAutoFit) was NOT drawn as a path on this engine: its rectangle is unknown, so no overflow is claimed (NOT_OBSERVABLE / AUTOFIT_BOX_GROWS).
 *   NOT measured: a table cell (the capture's table pages shared a page with the auto-grow box and the pairing refused them -- the harness is fixed, a re-capture is due); the cell rule here is tested on synthetic words only.
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)`, always echoed and overridable within BOUNDS.
 */

const so = require('./shape-overflow-from-render.cjs');

const EMU_PER_PT = 12700;
const DEFAULT_THRESHOLDS = Object.freeze({
  sizePt: 2,        // (start) a drawn rectangle equals the declared extent within this
  insetMaxPt: 16,   // (start) the first word's box may start this far right of the drawn rectangle's left edge (the box's own inset) and this far below its top
  ascentPt: 8,      // (start) the first word's box may start this far ABOVE the drawn rectangle's top edge (the word box carries the font's ascent: 5.58 pt above the path with no insets, measured)
  edgePt: 1,        // (start) a word box crosses the edge only when it passes it by more than this
  xBandPt: 36,      // (start) the horizontal band round the box in which a word can be the box's own (the #442 value)
});
const BOUNDS = Object.freeze({ sizePt: [0.1, 10], insetMaxPt: [0, 60], ascentPt: [0, 30], edgePt: [0, 10], xBandPt: [0, 100] });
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

const r2 = v => Math.round(v * 100) / 100;
const norm = s => String(s).normalize('NFC').replace(/[ ­]/g, ' ').replace(/\s+/g, ' ').trim();

/** the drawn rectangle of a container: the closed `rect` path of the page whose size equals the declared extent and whose top-left corner is the text anchor moved left / up by at most the insets -> { source:'PATH', rect, flags } | { source:'ANCHOR_EXTENT', rect, flags } (the #442 rectangle) */
function containerRect({ anchor, extentPt, paths = [], thresholds = DEFAULT_THRESHOLDS }) {
  const th = thresholds; const flags = [];
  const near = paths.filter(p => p.closed === true && p.shape === 'rect' && Math.abs((p.bboxPt[2] - p.bboxPt[0]) - extentPt[0]) <= th.sizePt && Math.abs((p.bboxPt[3] - p.bboxPt[1]) - extentPt[1]) <= th.sizePt
    && anchor.left - p.bboxPt[0] >= -th.sizePt && anchor.left - p.bboxPt[0] <= th.insetMaxPt && anchor.top - p.bboxPt[1] >= -th.ascentPt && anchor.top - p.bboxPt[1] <= th.insetMaxPt);
  if (near.length >= 1) { if (near.length > 1) flags.push('AMBIGUOUS_BOX_PATH'); const p = near.sort((a, b) => (anchor.left - a.bboxPt[0]) + (anchor.top - a.bboxPt[1]) - ((anchor.left - b.bboxPt[0]) + (anchor.top - b.bboxPt[1])))[0]; return { source: 'PATH', rect: p.bboxPt.map(r2), textOffsetPt: [r2(anchor.left - p.bboxPt[0]), r2(anchor.top - p.bboxPt[1])], flags }; }
  return { source: 'ANCHOR_EXTENT', rect: [r2(anchor.left), r2(anchor.top), r2(anchor.left + extentPt[0]), r2(anchor.top + extentPt[1])], textOffsetPt: null, flags: ['BOX_PATH_NOT_FOUND'] };
}

/** the box's tokens that are not in the render as a whole word: re-joined from CONSECUTIVE render words (in reading order, at most 12 pieces) when they concatenate to the token -> { missing:[token], wrapped:[{ token, pieces }] } */
function missingTokens(tokens, pageWords) {
  const have = new Map(); for (const w of pageWords) { const t = norm(w.text); have.set(t, (have.get(t) || 0) + 1); }
  const rest = []; for (const t of tokens) { const n = have.get(t) || 0; if (n > 0) have.set(t, n - 1); else rest.push(t); }
  const wrapped = []; const missing = [];
  for (const t of rest) {
    let found = null;
    for (let i = 0; i < pageWords.length && !found; i += 1) { if (!t.startsWith(norm(pageWords[i].text)) || !norm(pageWords[i].text)) continue; let acc = ''; const pcs = []; for (let k = i; k < pageWords.length && k < i + 12; k += 1) { acc += norm(pageWords[k].text); pcs.push(norm(pageWords[k].text)); if (acc === t && pcs.length > 1) { found = pcs; break; } if (!t.startsWith(acc)) break; } }
    if (found) wrapped.push({ token: t, pieces: found }); else missing.push(t);
  }
  return { missing, wrapped };
}

/**
 * pages = [{ words, paths? }] (index = page - 1), box = { paragraphs:[string], cxEmu, cyEmu, autofit? ('shape' | 'none') } -> a report: { observable:false, reason } | { observable:true, page, source, rect, insetPt, flags, below:{ wholly, straddling }, missing, wrapped, horizontal, ... }
 * flags: TEXT_BELOW_BOX | TEXT_ACROSS_BOX_EDGE | TOKEN_CHAR_WRAPPED | WORDS_NOT_IN_TEXT_LAYER | HORIZONTAL_OVERFLOW | TOKEN_WIDER_THAN_BOX | BOX_PATH_NOT_FOUND | AMBIGUOUS_BOX_PATH.
 */
function textBoxReport({ pages, box, thresholds = DEFAULT_THRESHOLDS }) {
  const th = thresholds;
  if (!Array.isArray(pages)) return { observable: false, reason: 'render-pages-unavailable' };
  if (!box || !Array.isArray(box.paragraphs) || !box.paragraphs.length) return { observable: false, reason: 'box-has-no-paragraphs' };
  if (typeof box.cxEmu !== 'number' || typeof box.cyEmu !== 'number') return { observable: false, reason: 'box-extent-not-stored' };
  const first = so.tokenize(box.paragraphs[0]); if (!first.length) return { observable: false, reason: 'first-paragraph-empty' };
  const best = so.findBestRun(t => so.findAcrossPages(pages, t), first); if (!best.ok) return { observable: false, reason: best.reason === 'not-found' ? 'first-paragraph-not-found-on-render' : 'first-paragraph-ambiguous-on-render', matches: best.matches };
  const { pageIndex, run } = best.hits[0]; const a = so.rectOf(run); const anchor = { left: a.left, top: a.top };
  const extentPt = [box.cxEmu / EMU_PER_PT, box.cyEmu / EMU_PER_PT]; const cr = containerRect({ anchor, extentPt, paths: pages[pageIndex].paths || [], thresholds: th });
  if (cr.source === 'ANCHOR_EXTENT' && box.autofit === 'shape') return { observable: false, reason: 'AUTOFIT_BOX_GROWS', page: pageIndex + 1, flags: ['BOX_PATH_NOT_FOUND'] };
  const [left, , right, bottom] = cr.rect; const words = pages[pageIndex].words; const seq = box.paragraphs.flatMap(p => so.tokenize(p).map(norm));
  const band = words.filter(w => w.xMin >= left - th.xBandPt && w.xMin <= right + th.xBandPt);
  const wholly = band.filter(w => w.yMin >= bottom); const { confirmed, ambiguous } = so.confirmedAndAmbiguous(wholly, seq);
  const straddling = band.filter(w => w.yMin < bottom && w.yMax > bottom + th.edgePt && seq.includes(norm(w.text)));
  const { missing, wrapped } = missingTokens(seq, words);
  const over = words.filter(w => w.xMin >= left - th.edgePt && w.xMin <= right && w.yMin >= a.top - th.edgePt && w.yMin < bottom && w.xMax > right + th.edgePt).map(w => ({ text: w.text, overByPt: r2(w.xMax - right), widthPt: r2(w.xMax - w.xMin) }));
  const flags = [...cr.flags]; if (confirmed.length) flags.push('TEXT_BELOW_BOX'); if (straddling.length) flags.push('TEXT_ACROSS_BOX_EDGE'); if (wrapped.length) flags.push('TOKEN_CHAR_WRAPPED'); if (missing.length) flags.push('WORDS_NOT_IN_TEXT_LAYER');
  if (over.length) flags.push('HORIZONTAL_OVERFLOW'); if (over.some(o => o.widthPt > right - left)) flags.push('TOKEN_WIDER_THAN_BOX');
  return { observable: true, page: pageIndex + 1, source: cr.source, rect: cr.rect, textOffsetPt: cr.textOffsetPt, flags: [...new Set(flags)], below: { wholly: confirmed.length, ambiguous: ambiguous.filter(w => seq.includes(norm(w.text))).length, straddling: straddling.length, firstWords: confirmed.slice(0, 6).map(w => w.text) }, missing, wrapped, horizontal: over };
}

/** a TABLE CELL (synthetic only so far, see the header): the tokens of the cell text that sit OUTSIDE the cell's reported box (the #452 cell fragment) -> { inside, wholly, straddling, missing, flags } */
function cellReport({ tokens, cellBox, pageWords, thresholds = DEFAULT_THRESHOLDS }) {
  const th = thresholds; const pool = new Map(); for (const t of tokens.map(norm)) pool.set(t, (pool.get(t) || 0) + 1);
  const mine = []; for (const w of pageWords) { const t = norm(w.text); const n = pool.get(t) || 0; if (n > 0) { mine.push(w); pool.set(t, n - 1); } }
  const out = mine.filter(w => w.yMin >= cellBox[3] || w.yMax > cellBox[3] + th.edgePt || w.xMax > cellBox[2] + th.edgePt || w.xMin < cellBox[0] - th.edgePt);
  const wholly = out.filter(w => w.yMin >= cellBox[3] || w.xMin >= cellBox[2] || w.xMax <= cellBox[0]); const flags = [];
  if (wholly.length) flags.push('TEXT_OUTSIDE_CELL'); if (out.length > wholly.length) flags.push('TEXT_ACROSS_CELL_EDGE');
  return { inside: mine.length - out.length, wholly: wholly.length, straddling: out.length - wholly.length, missing: [...pool.entries()].flatMap(([t, n]) => Array(n).fill(t)), flags };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, containerRect, missingTokens, textBoxReport, cellReport };
