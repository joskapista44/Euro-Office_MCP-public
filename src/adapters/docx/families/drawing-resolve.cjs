'use strict';

const { norm } = require('../inventory.cjs');

/**
 * Shared selector resolution for `shape-edit` and `chart-edit` (GH #380 U2b): both families address an
 * EXISTING shape/chart by `{ afterParagraph, ordinal? }` -- the same anchor-text contract insert_shape /
 * insert_chart use for a NEW drawing's placement, extended with an optional 1-based `ordinal` (default 1)
 * for the case where more than one drawing sits, stacked, immediately after the SAME anchor.
 *
 * ORDINAL SEMANTICS -- LIVE-measured (GH #380 U2a probe, the LIVE review's own finding): a second
 * insert_shape/insert_chart call at the SAME anchor lands its paragraph BETWEEN the anchor and the
 * first drawing (`doc.AddElement(anchorIndex + 1, ...)` re-resolves the anchor every time), so in
 * document order the body reads [anchor, <second-inserted drawing>, <first-inserted drawing>, ...].
 * `ordinal` counts in DOCUMENT ORDER, 1-based, starting right after the anchor -- ordinal 1 is
 * therefore the MOST RECENTLY inserted drawing at that anchor, ordinal 2 the one before it, and so on.
 * This is the SAME counting convention image.cjs's `{ paragraph, ordinal }` uses (ordinal disambiguates,
 * it is never a claim that the chain itself is unique), only walked by a CHAIN of `previous`-text links
 * instead of a single shared paragraph.
 *
 * THE CHAIN WALK, READ-SIDE ONLY (no live call -- classify/resolve run against an already-fetched
 * observation): `rows` is `document.shapes` OR `document.charts` (NEVER both combined -- see the
 * NAMED LIMIT below), each row carrying `previous` (the text of the body element immediately before
 * the drawing's own, always-empty host paragraph) and `paragraph` (the host paragraph's own text,
 * always '' for a drawing this product ever creates). Step 1 of the chain requires EXACTLY one row
 * with `previous === anchorText`; step k>1 requires EXACTLY one row with `previous === ''` among the
 * rows NOT already claimed by an earlier step (an EMPTY-text `previous` can only mean "the body element
 * right before me is some OTHER drawing's own, empty host paragraph" -- the shape could never have a
 * non-drawing paragraph with its own empty text sitting there instead and still be found, because such
 * a paragraph does not appear in `rows` at all). Zero or more than one match at any step is a NAMED
 * FAIL_CLOSED (`drawing-chain-broken` / `drawing-chain-ambiguous`) -- never guessed, never resolved by
 * position in the array (the array order is document order for THAT KIND alone, module doc of
 * docx-shapes-read.cjs / docx-charts-read.cjs; it says nothing about position relative to the OTHER kind).
 *
 * NAMED LIMIT (v1, out of scope): a SHAPE and a CHART stacked at the SAME anchor, interleaved with each
 * other. A selector naming `afterParagraph`+`ordinal` for a shape intent walks ONLY `document.shapes`;
 * if a chart (not a shape) actually occupies that position in the body, the shape-side chain simply
 * does not find a continuing link there (the chart's own row lives in the OTHER list, so it can never
 * satisfy `previous === ''` on the shape side either -- the walk breaks, named, never a wrong drawing).
 * This mirrors the GH #380 U2a probe's own scope (R6 only ever stacked two shapes at one anchor).
 */

const fieldReadable = v => !(typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0);

/** { afterParagraph, ordinal? } -> { selector } or { detail }, the shared shape every shape-edit / chart-edit intent uses. */
function planSelector(step, index) {
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel)) return { detail: `step ${index}: ${step.intent} requires a selector` };
  const extra = Object.keys(sel).filter(k => k !== 'afterParagraph' && k !== 'ordinal');
  if (extra.length) return { detail: `step ${index}: ${step.intent} selector must be exactly { afterParagraph, ordinal? }` };
  if (typeof sel.afterParagraph !== 'string' || !norm(sel.afterParagraph)) return { detail: `step ${index}: ${step.intent} selector.afterParagraph must be a non-empty string` };
  const ordinal = sel.ordinal === undefined ? 1 : sel.ordinal;
  if (!Number.isInteger(ordinal) || ordinal < 1) return { detail: `step ${index}: ${step.intent} selector.ordinal must be a positive integer` };
  return { selector: Object.freeze({ afterParagraph: sel.afterParagraph, ordinal }) };
}

/**
 * Walk `rows` (document.shapes OR document.charts, never mixed -- module doc above) for the chain
 * ending at 1-based `ordinal`, starting right after `anchorText`. Returns { ok: true, row } or
 * { ok: false, reason, step, count? }. `rows === null` (the list itself unreadable) is the caller's
 * own concern -- this function only ever receives an array.
 */
function resolveDrawingChain(rows, anchorText, ordinal) {
  let wantPrevious = anchorText;
  let remaining = rows;
  let row = null;
  for (let step = 1; step <= ordinal; step += 1) {
    const matches = remaining.filter(r => fieldReadable(r.previous) && r.previous !== null && fieldReadable(r.paragraph) && norm(r.paragraph) === '' && norm(r.previous) === norm(wantPrevious));
    if (matches.length === 0) return { ok: false, reason: 'drawing-chain-broken', step };
    if (matches.length > 1) return { ok: false, reason: 'drawing-chain-ambiguous', step, count: matches.length };
    [row] = matches;
    remaining = remaining.filter(r => r !== row);
    wantPrevious = ''; // the NEXT slot's previous is THIS row's own (always-empty) host paragraph text
  }
  return { ok: true, row };
}

/**
 * The SAME chain walk, as raw JS for a callCommand body -- the live-dispatch counterpart of
 * resolveDrawingChain above, generalized from the GH #380 U2a probe's own, LIVE-verified
 * findShapeParaIndex/findChartParaIndex helpers. Returns the BODY INDEX of the target's host
 * paragraph, or -1 (anchor not found/ambiguous, or the chain breaks before reaching `ordinal`).
 * `dsClassType` is the ApiDrawing subtype this walk accepts at each slot ('shape' | 'chart') --
 * a slot occupied by the OTHER kind (or holding none, or more than one, drawing) breaks the walk,
 * named limit above, never guessed.
 */
function chainFinderSource(dsClassType) {
  return `
  function findDrawingParaIndex(anchorText, ordinal, dsClassType) {
    const n = doc.GetElementsCount();
    let anchorIndex = -1;
    for (let i = 0; i < n; i += 1) {
      const e = doc.GetElement(i);
      if (e && typeof e.GetClassType === 'function' && e.GetClassType() === 'paragraph' && String(e.GetText({ Numbering: false }) || '').replace(/[\\r\\n]+$/, '') === anchorText) {
        if (anchorIndex >= 0) return -1; // ambiguous anchor: refuse rather than guess
        anchorIndex = i;
      }
    }
    if (anchorIndex < 0) return -1;
    let idx = -1;
    for (let slot = 1; slot <= ordinal; slot += 1) {
      const i = anchorIndex + slot;
      const e = doc.GetElement(i);
      if (!e || typeof e.GetClassType !== 'function' || e.GetClassType() !== 'paragraph') return -1;
      const text = String(e.GetText({ Numbering: false }) || '').replace(/[\\r\\n]+$/, '');
      if (text !== '') return -1;
      let objs = [];
      try { objs = typeof e.GetAllDrawingObjects === 'function' ? (e.GetAllDrawingObjects() || []) : []; } catch (_e) { objs = []; }
      const own = objs.filter(d => { try { return d.GetClassType() === dsClassType; } catch (_e2) { return false; } });
      if (own.length !== 1) return -1;
      idx = i;
    }
    return idx;
  }
  const __targetParaIndex = findDrawingParaIndex(m.anchorText, m.ordinal, ${JSON.stringify(dsClassType)});
  if (__targetParaIndex < 0) return { ok: false, reason: 'drawing-not-found-live' };
  `;
}

module.exports = { planSelector, resolveDrawingChain, chainFinderSource, fieldReadable };
