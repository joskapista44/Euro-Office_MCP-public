'use strict';

/**
 * GH #442 U3: a text box's `overflow` from a RENDERED page's own word layout
 * (pdf-word-bbox.cjs) -- the measured basis (installed 1.2.0-baf7c227d28b): a box the engine clips
 * on screen still carries EVERY word of EVERY
 * paragraph in the PDF text layer, positioned BELOW the box's own footprint -- so overflow is a
 * pure GEOMETRY question once the box's own rendered position is known, never a guess from the
 * engine (GH #442 U1 LIVE: no engine signal exists).
 *
 * VERTICAL overflow only (this unit's own named scope -- a box that clips horizontally, e.g. a
 * single very long unbroken token, is NOT measured here; `horzOverflowNotMeasured: true` names
 * the gap rather than silently reporting a false "fits"). The box's own insets (lIns/tIns/etc) are
 * NOT subtracted from its footprint -- the verdict is scoped to the OUTER box frame, a documented
 * simplification (always the SAFE direction: the inner area is smaller, never larger, than the
 * outer one this unit measures against).
 *
 * IDENTIFICATION, per the card's own ask ("a doboz sajat elso bekezdes-szovegevel + a doboz
 * renderelt keretevel"): the box's FIRST paragraph's own words anchor it -- its own top-left
 * corner, plus the box's stored cx/cy (EMU -> points, 1 pt = 12700 EMU), gives the box's rendered
 * RECTANGLE. findBestRun (below) tries the first paragraph's FULL token sequence first, then
 * progressively SHORTER prefixes -- the box's own text always starts rendering cleanly, so SOME
 * leading prefix sits on its own, unmixed first line before the page's reading order starts
 * crossing other content (the MEASURED failure mode: a paragraph wider than its own box wraps onto
 * several render lines, and poppler's page-wide reading order -- left to right, top to bottom
 * across the WHOLE page, never confined to a box's own column -- interleaves a later wrapped line
 * with whatever renders beside/below the box at that height). `partialAnchorMatch` names the token
 * count actually used when it is less than the full first paragraph -- never silently treated the
 * same as a full match.
 *
 * GH #442 U3 geometry (LIVE, prod DS, the acceptance round AFTER the anchor fix): the SAME
 * interleaving defeats a full-paragraph match for LATER paragraphs too, not just the first --
 * requiring each one to resolve as its own unambiguous, contiguous, FULL run therefore still fails
 * on a genuinely overflowing box (the measured case: paragraphs 3-11 of a 12-line box, every one
 * defeated the same way). The fix drops per-paragraph identification ENTIRELY for the overflow
 * question (never needed: "a tulcsordulas kerdesere NEM kell minden bekezdest azonositani") and
 * replaces it with a SPATIAL + CONTENT test:
 *   1. the box's own rendered RECTANGLE (left/right from the anchor + stored cxEmu, bottom from
 *      the anchor's own top + stored cyEmu) -- unchanged from before.
 *   2. every rendered word whose own xMin falls within the box's own horizontal span (± a small,
 *      NAMED tolerance for inset/centering jitter, X_BAND_TOLERANCE_PT) AND whose yMin is AT OR
 *      PAST the box's bottom edge -- `belowBand` (wordsBelowBox) -- candidates for "this box's own
 *      text, rendered past its own bottom".
 *   3. each candidate is CONFIRMED only as part of a run of >=2 CONSECUTIVE belowBand words that
 *      ALSO appears as a contiguous substring of the box's OWN flattened paragraph text
 *      (confirmedAndAmbiguous) -- two independently-authored texts sharing a 2+-word run by
 *      coincidence is vanishingly unlikely, so this is the discriminator between "genuinely the
 *      box's own overflowing text" and "a word that merely happens to also appear in the box's
 *      content, rendered by something else entirely". A candidate that cannot extend into such a
 *      run is counted in `ambiguousWords` (a number) -- NAMED uncertainty, never silently treated
 *      as overflow evidence, and never failing the verdict.
 * `overflows` is `confirmed.length > 0`; there is no longer a per-paragraph "not uniquely located"
 * refusal path for LATER paragraphs -- the WHOLE-BOX refusal is now ONLY the anchor's own (first
 * paragraph not found / ambiguous at every prefix length) or the entry guards below.
 *
 * Multi-page overflow (the box's own continuation flowing onto a NEXT page) is NOT measured:
 * `pageContinuationNotMeasured: true` names it.
 */

const EMU_PER_POINT = 12700;
const tokenize = text => String(text || '').split(/\s+/).filter(Boolean);

/** every CONTIGUOUS run of `words` (page.words, in document order) whose own text sequence
 * exactly equals `tokens` -- a plain substring-of-sequence search, no normalization beyond the
 * tokens already carrying whatever whitespace-split form the caller gave them. */
function findRuns(pageWords, tokens) {
  const runs = [];
  if (tokens.length === 0) return runs;
  for (let i = 0; i + tokens.length <= pageWords.length; i += 1) {
    let hit = true;
    for (let k = 0; k < tokens.length; k += 1) if (pageWords[i + k].text !== tokens[k]) { hit = false; break; }
    if (hit) runs.push(pageWords.slice(i, i + tokens.length));
  }
  return runs;
}

/** the LONGEST prefix of `tokens` (full length down to 1) for which `search(prefix)` returns
 * EXACTLY one hit -- `search` is findRuns/findAcrossPages already bound to its own word list. A
 * SHORTER prefix only ever matches the SAME OR MORE places than a longer one (never fewer), so the
 * search starts at full length (most specific) and shortens only until it finds the first
 * unambiguous length. Returns `{ok:true, hits, usedLength}` on success, else `{ok:false, reason:
 * 'not-found'|'ambiguous', matches}` from the single-word (length 1) attempt -- the shortest
 * possible, and therefore the most permissive: if even that is not exactly one hit, no length is. */
function findBestRun(search, tokens) {
  for (let len = tokens.length; len >= 1; len -= 1) {
    const hits = search(tokens.slice(0, len));
    if (hits.length === 1) return { ok: true, hits, usedLength: len };
  }
  const single = search(tokens.slice(0, 1));
  return { ok: false, reason: single.length === 0 ? 'not-found' : 'ambiguous', matches: single.length };
}

/** every (pageIndex, run) across ALL pages for one token list -- the caller decides what "exactly one" means. */
function findAcrossPages(pages, tokens) {
  const out = [];
  pages.forEach((page, pageIndex) => { for (const run of findRuns(page.words, tokens)) out.push({ pageIndex, run }); });
  return out;
}

const rectOf = words => ({ left: Math.min(...words.map(w => w.xMin)), top: Math.min(...words.map(w => w.yMin)), right: Math.max(...words.map(w => w.xMax)), bottom: Math.max(...words.map(w => w.yMax)) });

/** every word of `pageWords` whose own xMin sits within the box's horizontal span (± `tolerance`)
 * AND whose yMin is AT OR PAST `bottom` -- in page (document) order, unchanged. */
function wordsBelowBox(pageWords, { left, right, bottom, tolerance }) {
  return pageWords.filter(w => w.yMin >= bottom && w.xMin >= left - tolerance && w.xMin <= right + tolerance);
}

/** true when `needle` (an array of word-texts) appears as a CONTIGUOUS substring of `haystack`
 * (also an array of word-texts), anywhere -- the SAME plain substring-of-sequence search findRuns
 * uses, just over plain strings instead of word objects. */
function isContiguousSubsequence(needle, haystack) {
  if (needle.length === 0) return false;
  for (let i = 0; i + needle.length <= haystack.length; i += 1) {
    let hit = true;
    for (let k = 0; k < needle.length; k += 1) if (haystack[i + k] !== needle[k]) { hit = false; break; }
    if (hit) return true;
  }
  return false;
}

/** splits `belowBand` (word objects, already in page order) into `{confirmed, ambiguous}` against
 * `boxTextSeq` (the box's OWN flattened paragraph tokens, in the box's own order) -- a GREEDY
 * left-to-right scan: at each position, the LONGEST run (>=2 words) that is ALSO a contiguous
 * substring of `boxTextSeq` is taken as CONFIRMED (two independently-ordered texts sharing a
 * 2+-word run by coincidence is vanishingly unlikely); a word that cannot extend into such a run
 * is `ambiguous` -- counted, never asserted as overflow evidence. */
function confirmedAndAmbiguous(belowBand, boxTextSeq) {
  const confirmed = []; const ambiguous = [];
  let i = 0;
  while (i < belowBand.length) {
    let matchedLen = 0;
    for (let len = belowBand.length - i; len >= 2; len -= 1) {
      const slice = belowBand.slice(i, i + len).map(w => w.text);
      if (isContiguousSubsequence(slice, boxTextSeq)) { matchedLen = len; break; }
    }
    if (matchedLen >= 2) { for (let k = 0; k < matchedLen; k += 1) confirmed.push(belowBand[i + k]); i += matchedLen; }
    else { ambiguous.push(belowBand[i]); i += 1; }
  }
  return { confirmed, ambiguous };
}

// a NAMED, chosen (not LIVE-calibrated) margin around the box's own stored width, to absorb minor
// inset/centering rendering jitter without widening the x-band enough to matter for the 2+-word
// confirmation discriminator above (see confirmedAndAmbiguous's own comment: a wider candidate set
// only grows `ambiguousWords`, never `confirmed`, since confirmation needs a 2+-word match against
// the box's OWN unique text).
const X_BAND_TOLERANCE_PT = 36;

/**
 * `{pages}` (pdf-word-bbox.cjs's own shape) + `box` ({paragraphs: string[], cxEmu, cyEmu}) ->
 *   { observable:false, reason } | { observable:true, overflows, hiddenWords, ambiguousWords, page, horzOverflowNotMeasured:true, pageContinuationNotMeasured:true, partialAnchorMatch?:usedTokenCount }
 * `page` is 1-indexed (the engine's own page-count convention this product already uses, e.g.
 * docx_render_pdf's pageCount).
 */
function overflowFromRender(pages, box) {
  if (!Array.isArray(pages)) return { observable: false, reason: 'render-pages-unavailable' };
  if (!box || !Array.isArray(box.paragraphs) || box.paragraphs.length === 0) return { observable: false, reason: 'box-has-no-paragraphs' };
  if (typeof box.cxEmu !== 'number' || typeof box.cyEmu !== 'number') return { observable: false, reason: 'box-extent-not-stored' };
  const firstTokens = tokenize(box.paragraphs[0]);
  if (firstTokens.length === 0) return { observable: false, reason: 'first-paragraph-empty' };
  const firstBest = findBestRun(toks => findAcrossPages(pages, toks), firstTokens);
  if (!firstBest.ok) return { observable: false, reason: firstBest.reason === 'not-found' ? 'first-paragraph-not-found-on-render' : 'first-paragraph-ambiguous-on-render', matches: firstBest.matches };
  const { pageIndex, run: anchorRun } = firstBest.hits[0];
  const anchor = rectOf(anchorRun);
  const left = anchor.left;
  const right = anchor.left + box.cxEmu / EMU_PER_POINT;
  const bottom = anchor.top + box.cyEmu / EMU_PER_POINT;
  const pageWords = pages[pageIndex].words;

  const boxTextSeq = box.paragraphs.flatMap(p => tokenize(p));
  const belowBand = wordsBelowBox(pageWords, { left, right, bottom, tolerance: X_BAND_TOLERANCE_PT });
  const { confirmed, ambiguous } = confirmedAndAmbiguous(belowBand, boxTextSeq);

  const result = {
    observable: true,
    overflows: confirmed.length > 0,
    hiddenWords: confirmed.map(w => w.text),
    ambiguousWords: ambiguous.length,
    page: pageIndex + 1,
    horzOverflowNotMeasured: true,
    pageContinuationNotMeasured: true,
  };
  if (firstBest.usedLength < firstTokens.length) result.partialAnchorMatch = firstBest.usedLength;
  return result;
}

module.exports = { tokenize, findRuns, findAcrossPages, findBestRun, rectOf, wordsBelowBox, isContiguousSubsequence, confirmedAndAmbiguous, overflowFromRender, EMU_PER_POINT, X_BAND_TOLERANCE_PT };
