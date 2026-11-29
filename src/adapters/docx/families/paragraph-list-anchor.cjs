'use strict';

const { norm, blockText } = require('../inventory.cjs');

/**
 * GH #389: the `{ afterParagraph }` anchor shared by every DOCX "insert something new in the body"
 * family (insert_paragraphs, insert_table -- the two released on this; image/shape/chart/
 * section-break-insert keep their own, UNCHANGED copy of the old paragraph/heading-only resolver,
 * out of this card's scope).
 *
 * MEASURED (run 73f630, main a987664f harness, T7 naiveFill): `{ afterParagraph: "<last list
 * item>" }` refused `insert-paragraphs-anchor-not-found` -- the old resolver (resolveStableTarget's
 * text branch) matched whole BLOCKS, and a `list` block's own text is every item's text joined
 * with a space (inventory.cjs `blockText`), so a single item's own text never equals it UNLESS the
 * list holds exactly that one item -- and even then the match landed on kind `list`,
 * UNSUPPORTED_TARGET_KIND, never surfaced as the measured "not found".
 *
 * GH #489 U2a: a NON-last item is a valid anchor too, but ONLY when the caller opts in (`allowMidList`): the new content then lands
 * between two engine paragraphs of the list, the list continues with the same numbering after it (LIVE, the U1 technique probe), and
 * the observation splits the list into the part through the anchor and the rest. The result carries `midList: true` and the item's
 * 0-based `listItemIndex`; a caller that does not opt in (insert_table, today) still gets LIST_ITEM_NOT_LAST, byte for byte.
 *
 * A LIST ITEM is a valid anchor (always when it is the LAST item of its list): the new
 * content lands immediately after the WHOLE list block (the item itself is never a top-level body
 * entry, so `target` is the containing list, and `blocks.indexOf(target)` resolves it) -- outside
 * the list, every item in it byte-for-byte unchanged. Anchoring on a NON-last item would mean
 * splitting the list's own body representation and re-deriving numbering continuity across the
 * split: not measured anywhere in this codebase, so it is refused here, NAMED
 * (`LIST_ITEM_NOT_LAST`), never silently guessed.
 *
 * Every candidate -- every non-list block whose OWN text matches, and every list ITEM (any list,
 * any position) whose own text matches -- is collected in ONE pass before any decision is made.
 * This is deliberate, not merely tidy: a single-item list's `blockText` (its one item's text,
 * joined with nothing to join) ALSO matches at the block level, so resolving block-level and
 * list-item candidates in two separate, sequential steps (block-level first, list-item lookup only
 * as a fallback when the block-level step found NOTHING) would let that block-level match
 * short-circuit before a genuine cross-list ambiguity involving the SAME text is ever seen --
 * measured while writing this file's own test (two different lists sharing an item's text, one of
 * them a single-item list: the sequential version silently returned the single-item list's block
 * match as UNSUPPORTED_TARGET_KIND:list and never looked at the second list at all).
 *
 * The return shape adds one field a plain block/kind pair never needed: `anchorText`, the text the
 * LIVE editor command must search for (`EXACT_PARAGRAPH_LOOKUP`) -- the matched node's OWN text.
 * For a paragraph/heading anchor this equals `target.text` (unchanged behaviour); for a list-item
 * anchor `target` is the CONTAINING LIST BLOCK (so `blocks.indexOf` and a block-sequence
 * preservation check both work unmodified), but `target.text` is undefined on a list block --
 * callers that used to read `anchor.target.text` for the live anchor text or for display evidence
 * must read `anchor.anchorText` instead (both families already were).
 */
const TARGET_KINDS = Object.freeze(['paragraph', 'heading']);

function resolveAfterParagraphAnchor(primary, text, { allowMidList = false } = {}) {
  const wanted = norm(text);
  const blocks = (primary && primary.blocks) || [];
  const blockHits = blocks.filter(b => b.kind !== 'list' && blockText(b) === wanted);
  const listHits = [];
  for (const b of blocks) {
    if (b.kind !== 'list') continue;
    const items = b.items || [];
    items.forEach((item, i) => { if (norm(item.text) === wanted) listHits.push({ block: b, item, index: i, isLast: i === items.length - 1 }); });
  }
  const total = blockHits.length + listHits.length;
  if (total === 0) return { ok: false, target: null, selector: { text }, ambiguity: 'NOT_FOUND' };
  if (total > 1) return { ok: false, target: null, selector: { text }, ambiguity: 'AMBIGUOUS', candidates: total };
  if (blockHits.length === 1) {
    const b = blockHits[0];
    if (!TARGET_KINDS.includes(b.kind)) return { ok: false, target: null, selector: { text }, ambiguity: 'UNSUPPORTED_TARGET_KIND', kind: b.kind };
    return { ok: true, target: b, anchorText: b.text, selector: { text }, ambiguity: null };
  }
  const hit = listHits[0];
  if (!hit.isLast && !allowMidList) return { ok: false, target: null, selector: { text }, ambiguity: 'LIST_ITEM_NOT_LAST' };
  return { ok: true, target: hit.block, anchorText: hit.item.text, selector: { text }, ambiguity: null, listItemIndex: hit.index, ...(hit.isLast ? {} : { midList: true }) };
}

module.exports = { resolveAfterParagraphAnchor };
