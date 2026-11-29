'use strict';

const { norm } = require('../inventory.cjs');
const { resolveAfterParagraphAnchor } = require('./paragraph-list-anchor.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { isTrackModeOn } = require('./track-on-bracket.cjs');

/**
 * GH #489 U2b-1: a LIST ITEM as the `{ afterParagraph }` anchor of the inserts that add ONE new block after it (insert_image position 'after',
 * insert_shape, insert_chart). Each of those families resolves its anchor with its own paragraph/heading-only resolver and judges its result from
 * the product's own observation; this module adds the list item to that resolver and the split-list preservation, nothing else.
 *
 * MEASURED (GH #489 U2b-0, LIVE on prod, the product's own observation): for a MIDDLE item the observation shows the list as TWO list blocks (the
 * items through the anchor, the rest) with the new, empty paragraph block between them; for the LAST item one list block followed by the new
 * paragraph block. In both, the image / shape row's `paragraph` is "" and the chart row's `previous` is the anchor ITEM's own text -- so the
 * families' existing row checks hold when they are given the item's text (`anchorTextOf`) instead of the list block's (which has none).
 */

/**
 * `baseResolve` (the family's own paragraph/heading resolver) first; a list item is tried only when the base resolver found nothing or only a list
 * block. A text that is both a paragraph/heading and a list item is AMBIGUOUS, never a silent first match. A result for a list item carries
 * `listItem: true` (and, for a middle item, `midList: true` + `listItemIndex`); `target` is the CONTAINING LIST BLOCK, `anchorText` the item's text.
 */
function withListItemAnchor(baseResolve) {
  return (primary, text) => {
    const r = baseResolve(primary, text);
    const li = resolveAfterParagraphAnchor(primary, text, { allowMidList: true });
    const itemHit = li.ok && li.target && li.target.kind === 'list';
    if (itemHit) {
      if (r.ok) return { ok: false, target: null, selector: r.selector, ambiguity: 'AMBIGUOUS', candidates: 2 };
      return { ...li, listItem: true };
    }
    if (li.ambiguity === 'AMBIGUOUS') return { ok: false, target: null, selector: r.selector, ambiguity: 'AMBIGUOUS', candidates: li.candidates };
    return r;
  };
}

/** the text the live editor and the observation rows know the anchor by: a list item's own text, else the paragraph/heading block's */
const anchorTextOf = anchor => (anchor.anchorText !== undefined ? anchor.anchorText : anchor.target.text);

/** a list-item anchor with track mode ON: not part of the list-item units (the tracked bracket's revision binding was measured for a block-level anchor only) -> the named refusal, else null */
function listItemTrackRefusal(primary, anchor, family) {
  return anchor.listItem && isTrackModeOn(primary) ? { state: 'FAIL_CLOSED', evidence: { reason: `${family}-list-item-anchor-track-mode-unsupported` } } : null;
}

/**
 * The classify-time refusals and the middle-item shortcut for a list-item anchor, or null for a paragraph/heading anchor:
 *   - track mode ON: not part of this unit (the tracked bracket's revision binding was measured for a block-level anchor only) -> named refusal
 *   - a MIDDLE item: by construction not applied yet (once the new block is in, the anchor IS the last item of the head list part, which resolves
 *     through the ordinary branch) -> APPLY, never SATISFIED
 * `family`: 'insert-image' | 'insert-shape' | 'insert-chart'.
 */
function listItemClassify(primary, anchor, family, applyEvidence) {
  const refusal = listItemTrackRefusal(primary, anchor, family);
  if (refusal) return refusal;
  if (!anchor.listItem) return null;
  if (anchor.midList) return { state: 'APPLY', evidence: { ...applyEvidence, midList: true, listItemIndex: anchor.listItemIndex } };
  return null;
}

/**
 * The split-list preservation of ONE new block after a MIDDLE item: before = [..., LIST(items 0..n-1), ...rest], after = [..., LIST(items 0..k), NEW,
 * LIST(items k+1..n-1), ...rest]. The new block itself (an empty paragraph) is the family's own check; this proves the list around it.
 */
function midListSplit(anchorBefore, beforeBlocks, afterBlocks) {
  const bi = beforeBlocks.indexOf(anchorBefore.target);
  const list = anchorBefore.target;
  const k = anchorBefore.listItemIndex;
  const texts = items => (items || []).map(item => norm(item.text));
  const sameList = (b, items) => !!b && b.kind === 'list' && b.ordered === (list.ordered === true) && JSON.stringify(texts(b.items)) === JSON.stringify(texts(items));
  const headOk = sameList(afterBlocks[bi], (list.items || []).slice(0, k + 1));
  const tailOk = sameList(afterBlocks[bi + 2], (list.items || []).slice(k + 1));
  const prefixSame = JSON.stringify(beforeBlocks.slice(0, bi).map(b => canonicalBlock(b))) === JSON.stringify(afterBlocks.slice(0, bi).map(b => canonicalBlock(b)));
  const restSame = JSON.stringify(beforeBlocks.slice(bi + 1).map(b => canonicalBlock(b))) === JSON.stringify(afterBlocks.slice(bi + 3).map(b => canonicalBlock(b)));
  const lengthOk = afterBlocks.length === beforeBlocks.length + 2;
  return { headOk, tailOk, prefixSame, restSame, lengthOk };
}

module.exports = { withListItemAnchor, anchorTextOf, listItemClassify, listItemTrackRefusal, midListSplit };
