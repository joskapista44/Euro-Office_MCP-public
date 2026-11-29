'use strict';

/**
 * GH #457 U1 (design: docs/GH457-U0-DOCX-RENDERED-LINES-OVERFLOW-AND-PAGINATION-DRIFT-DESIGN-20261124.md sections 3.7-3.8): the PURE drift classifier of `docx_rendered_lines` -- two renders of the SAME DOCX elements (a reference and a target), compared element by element: the SOURCE of a pagination
 * drift (the first element with an OWN difference) vs its SYMPTOM (the elements that merely SHIFTED). Input = the per-element metrics of src/server/docx-rendered-lines.cjs (`elementMetrics`); plain objects in, plain objects out, nothing is spawned.
 *
 * Shaped by the REAL Euro Office / DS capture of 2026-11-24 (U0d): ONE controlled property changed per variant, on the real engine, and the U0c prototype classified three of the five WRONG -- each is a rule here:
 *   paragraph spacing 6 -> 12 pt on EVERY paragraph: the cause was found on 201 of 203 testable elements (99 %) and was called LOCAL                -> scope is a SHARE of the testable elements (`globalShare`), with the counts echoed
 *   line spacing 1.0 -> 1.15: the first line of every paragraph sits lower in its taller line box, so the gap to the previous element grew by exactly the line pitch delta (+1.89 pt vs +1.90 pt) and the prototype called it SPACING_BEFORE_DIFF
 *                                                                                                                                                  -> the gap difference is judged AFTER the line-pitch delta of the element's own first line is subtracted (LINE_PITCH_DIFF is the cause)
 *   page margins 72 -> 80 pt: every text line moved 8 pt right and the first element of every page 8 pt down; the prototype saw only the line-break SYMPTOMS in 9 elements, called them LOCAL and left element 0 as a "shift with no own difference"
 *                                                                                                                                                  -> LEFT_EDGE_DIFF (x of the ink) and TOP_OF_PAGE_DIFF are causes of their own; a break / count difference is a SYMPTOM when a width cause exists
 *   a font the engine lacks on every run: the render is IDENTICAL (SAME on 223 elements) -- no substitution drift on this engine, so the classifier must NOT invent one (driftFree).
 * Every number in DEFAULT_THRESHOLDS is a PROPOSAL `(start)`, always echoed and overridable within BOUNDS.
 */

const DEFAULT_THRESHOLDS = Object.freeze({
  ratioTol: 0.01,     // (start) glyph width per character: a relative difference above this is FONT_WIDTH_RATIO
  yTolPt: 1,          // (start) a vertical difference (gap, top, picture height) above this is a difference
  xTolPt: 1,          // (start) the left edge of the ink differs above this: LEFT_EDGE_DIFF
  pitchTol: 0.02,     // (start) the line pitch differs by a relative amount above this: LINE_PITCH_DIFF
  globalShare: 0.9,   // (start) a cause that holds for at least this share of the elements that COULD carry it is GLOBAL
});
const BOUNDS = Object.freeze({ ratioTol: [0.0005, 0.5], yTolPt: [0.1, 20], xTolPt: [0.1, 20], pitchTol: [0.001, 0.5], globalShare: [0.5, 1] });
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
const median = a => { const s = [...a].sort((x, y) => x - y); return s.length ? s[Math.floor(s.length / 2)] : null; };
/** the causes a BREAK / LINE COUNT difference is explained by (a width change moves the break; the break itself is then a symptom) */
const WIDTH_CAUSES = Object.freeze(['FONT_WIDTH_RATIO', 'LEFT_EDGE_DIFF']);
const SYMPTOMS = Object.freeze(['LINE_COUNT_DIFF', 'BREAK_POSITION_DIFF']);
const keyOf = c => (SYMPTOMS.includes(c) ? 'LINES' : c === 'TOP_OF_PAGE_DIFF' ? 'TOP_OF_PAGE_DIFF' : c);

/**
 * ref, tgt = metrics arrays (same length, same element indexes) -> { per:[{ index, cls, own:[{ cause, ... }], tested:[...], pageDelta, yDelta }], causes, driftFree, firstOwnDifference, firstShift, firstPageDelta, comparable, lineLead }
 * cls: SAME | SHIFTED_BY_PRIOR (nothing of its own differs, only its place moved) | OWN_DIFFERENCE | NOT_COMPARABLE (no text and no picture on a side, or the kind changed).
 */
function compareRenders(ref, tgt, thresholds = DEFAULT_THRESHOLDS) {
  const th = thresholds;
  // the line pitch delta of the DOCUMENT: the first line of an element sits lower (or higher) in its line box by the pitch delta, which moves the gap to the previous element
  const pitchPairs = ref.map((r, i) => ({ r, t: tgt[i] })).filter(({ r, t }) => r.kind === 'text' && t.kind === 'text' && r.pitch && t.pitch);
  const pitchHit = pitchPairs.filter(({ r, t }) => Math.abs(t.pitch / r.pitch - 1) > th.pitchTol);
  const docLead = pitchPairs.length >= 2 && pitchHit.length / pitchPairs.length >= th.globalShare ? median(pitchHit.map(({ r, t }) => t.pitch - r.pitch)) : 0;
  const leadOf = (r, t) => (r.pitch && t.pitch && Math.abs(t.pitch / r.pitch - 1) > th.pitchTol ? t.pitch - r.pitch : docLead);
  const per = ref.map((r, i) => {
    const t = tgt[i]; const own = []; const out = { index: r.index, own, tested: [], cls: 'NOT_COMPARABLE' };
    if (r.kind === 'none' || t.kind === 'none' || r.kind !== t.kind) return out;
    if (r.kind === 'text') {
      out.tested.push('LINES', 'FONT_WIDTH_RATIO', 'LEFT_EDGE_DIFF');
      if (r.lines !== t.lines) own.push({ cause: 'LINE_COUNT_DIFF', ref: r.lines, tgt: t.lines }); else if (r.breaks.join() !== t.breaks.join()) own.push({ cause: 'BREAK_POSITION_DIFF', ref: r.breaks, tgt: t.breaks });
      const ratio = t.widthPerChar / r.widthPerChar; if (Math.abs(ratio - 1) > th.ratioTol) own.push({ cause: 'FONT_WIDTH_RATIO', ratio: Math.round(ratio * 1000) / 1000 });
      if (Math.abs(t.left - r.left) > th.xTolPt) own.push({ cause: 'LEFT_EDGE_DIFF', ref: r2(r.left), tgt: r2(t.left), dxPt: r2(t.left - r.left) });
      if (r.pitch && t.pitch) { out.tested.push('LINE_PITCH_DIFF'); if (Math.abs(t.pitch / r.pitch - 1) > th.pitchTol) own.push({ cause: 'LINE_PITCH_DIFF', ref: r2(r.pitch), tgt: r2(t.pitch) }); }
    } else { out.tested.push('PICTURE_HEIGHT_DIFF'); if (Math.abs(t.height - r.height) > th.yTolPt) own.push({ cause: 'PICTURE_HEIGHT_DIFF', ref: r2(r.height), tgt: r2(t.height) }); }
    const pr = ref[i - 1]; const pt = tgt[i - 1]; const lead = r.kind === 'text' ? leadOf(r, t) : 0;
    // "the previous element ends on this element's page" is judged by the previous element's LAST page (a paragraph that spills ends on the next page)
    const lastPage = m => (m.pages ? m.pages[m.pages.length - 1] : m.page);
    const topOfPage = () => { out.tested.push('TOP_OF_PAGE_DIFF'); const dy = t.top - r.top; if (Math.abs(dy) > th.yTolPt) own.push({ cause: 'TOP_OF_PAGE_DIFF', ref: r2(r.top), tgt: r2(t.top), dyPt: r2(dy) }); };
    if (!pr) topOfPage(); // MEASURED: the first line of a page does NOT move with the line spacing (65.92 pt in both renders), so no pitch delta is subtracted here
    else if (pr.kind !== 'none' && pt.kind !== 'none') {
      if (lastPage(pr) === r.page && lastPage(pt) === t.page) { out.tested.push('SPACING_BEFORE_DIFF'); const gr = r.top - pr.bottom; const gt = t.top - pt.bottom; const residual = gt - gr - lead; if (Math.abs(residual) > th.yTolPt) own.push({ cause: 'SPACING_BEFORE_DIFF', ref: r2(gr), tgt: r2(gt), residualPt: r2(residual) }); }
      else if (lastPage(pr) !== r.page && lastPage(pt) !== t.page) topOfPage();
    }
    out.pageDelta = t.page - r.page; out.yDelta = t.page === r.page ? r2(t.top - r.top) : null;
    const shifted = out.pageDelta !== 0 || (out.yDelta !== null && Math.abs(out.yDelta) > th.yTolPt);
    out.cls = own.length ? 'OWN_DIFFERENCE' : shifted ? 'SHIFTED_BY_PRIOR' : 'SAME'; return out;
  });
  const comparable = per.filter(p => p.cls !== 'NOT_COMPARABLE'); const byCause = {};
  for (const p of comparable) for (const c of p.own) { (byCause[c.cause] = byCause[c.cause] || { elements: [], sample: c }).elements.push(p.index); }
  const widthRoots = WIDTH_CAUSES.filter(c => byCause[c]);
  const causes = Object.entries(byCause).map(([cause, v]) => {
    const testable = comparable.filter(p => p.tested.includes(keyOf(cause))).length; const share = testable ? v.elements.length / testable : 0;
    const scope = testable < 2 ? 'SINGLE_ELEMENT' : share >= th.globalShare ? 'GLOBAL' : 'LOCAL';
    return { cause, elements: v.elements, scope, hits: v.elements.length, testable, evidence: v.sample, ...(SYMPTOMS.includes(cause) && widthRoots.length ? { explainedBy: widthRoots } : {}) };
  });
  const roots = new Set(causes.filter(c => !c.explainedBy).flatMap(c => c.elements));
  const first = f => { const p = comparable.find(f); return p ? p.index : null; };
  return { per, causes, comparable: comparable.length, lineLead: { docPitchDeltaPt: docLead === null ? 0 : r2(docLead) }, driftFree: comparable.length > 0 && comparable.every(p => p.cls === 'SAME'),
    firstOwnDifference: roots.size ? first(p => roots.has(p.index)) : first(p => p.own.length > 0), firstShift: first(p => p.cls === 'SHIFTED_BY_PRIOR' || p.cls === 'OWN_DIFFERENCE'), firstPageDelta: first(p => p.pageDelta !== 0) };
}

module.exports = { DEFAULT_THRESHOLDS, BOUNDS, resolveThresholds, compareRenders, WIDTH_CAUSES, SYMPTOMS };
