'use strict';

/**
 * GH #447/#448 U1+kor4: relativeHeight -- the real OOXML wp:anchor attribute that
 * encodes a floating object's RELATIVE stacking order among its siblings (never confused with
 * behindDoc, a binary behind-text/in-front-of-text flag, read elsewhere and unaffected by this
 * file). LIVE-measured (U1 probe, prod, 2026-11-23): no live ToJSON field exposes it on either
 * ApiImage or ApiShape -- reachable ONLY through the stored package, the SAME way
 * image-shape-placement-align-xml.cjs already reconciles hAlign/vAlign. This module is the
 * z-order sibling of that one, same mechanism, own file (one concern per file, the SAME split
 * this family already keeps between align/wrap-distance/line-props).
 *
 * SOURCE: the SAME regex-token-scan pattern as image-shape-placement-align-xml.cjs /
 * table-row-cell-props-xml.cjs / noproof-xml.cjs -- pure functions, no XML parser dependency,
 * the caller (read-tools.cjs) hands in the word/document.xml text already read from the stored
 * package.
 *
 * SCOPE (v1, named): identical to image-shape-placement-align-xml.cjs's own scope -- the caller
 * passes in exactly the document-order subset it wants reconciled (read-tools.cjs: images
 * filtered to part === 'body' && placement === 'floating'; shapes to drawingType === 'anchor').
 * A header/footer image is never in the subset -- unreconciled, not claimed wrong.
 *
 * kor4 (GH #448 U2 release-acceptance LIVE, prod, 2026-11-23): the count check below used to
 * compare a FAMILY-filtered live subset (images only, or shapes only) against the stored
 * document's TOTAL top-level <wp:anchor> count (image + shape anchors combined) -- a REAL
 * PRODUCT BUG, not a probe artifact: on ANY mixed document (a floating image sharing a document
 * with a floating shape -- the common case, and the EXACT fixture both this card's own U1 probe
 * and the #448 release-acceptance harness use), the counts never matched, so EVERY row's
 * relativeHeight came back null, fail-closed, on every mixed document that will ever be read.
 * The stored scan now tags each anchor with its own `family` ('image' | 'shape' | 'group' | null
 * -- read below), and `attachZOrder` filters the stored list to the CALLER's family before the
 * count check -- the live side already excludes group children (and the group wrapper itself)
 * from BOTH the images[] and shapes[] arrays (docx-images-read.cjs's collectDrawings: a 'group'
 * drawing is never pushed to the id-walk, only descended into collectGroupChildren, a SEPARATE
 * field; docx-shapes-read.cjs: `if (cls !== 'shape') continue` skips a 'group' drawing outright),
 * so a stored anchor this scan cannot confidently classify as image or shape is likewise excluded
 * from BOTH family counts here -- a named gap (never guessed into either family), the SAME
 * discipline table-row-cell-props-xml.cjs's own header draws for a nested table.
 */

/** the first drawing-content marker inside an anchor's own body identifies the family the anchor's
 * OWN content belongs to -- `<pic:pic`/`<wps:wsp`/`<wpg:wgp` always open as the direct child of
 * the anchor's `<a:graphic><a:graphicData>` (right after the anchor's own wp:simplePos/
 * positionH/positionV/extent/effectExtent/a wrap element/docPr, LIVE-confirmed against a real
 * Word-authored image anchor: GH #406/#407 evidence), so the FIRST such token in the body is
 * always the anchor's own marker -- any LATER occurrence (an embedded shape nested inside a text
 * box's own w:txbxContent, GH #441/#442 fixtures) belongs to a DIFFERENT, inner drawing, not this
 * anchor's own family, and is correctly ignored by taking only the first match. A group's own
 * child shapes/images never carry a separate top-level <wp:anchor> of their own (they live inside
 * the ONE group anchor's <wpg:wgp>), so `<wpg:wgp` is its own, third family, never 'shape'/'image'.
 */
function anchorFamilyOf(body) {
  const m = /<(pic:pic|wps:wsp|wpg:wgp)(?=[\s/>])/.exec(body);
  if (!m) return null;
  return m[1] === 'pic:pic' ? 'image' : m[1] === 'wps:wsp' ? 'shape' : 'group';
}

/** every top-level <wp:anchor ...>...</wp:anchor> element's own relativeHeight attribute (read off
 * the OPENING TAG, an attribute, unlike align which is a child element) and its own `family`
 * (read off the body -- see anchorFamilyOf above), in document order -- the SAME depth-counted
 * token-scan style image-shape-placement-align-xml.cjs's storedAnchorAligns uses, so a nested
 * <wp:anchor> (should not occur per OOXML; defensive only) is not double-counted. */
function storedAnchorZOrder(documentXml) {
  const xml = String(documentXml || '');
  const tokens = [...xml.matchAll(/<wp:anchor(?=[\s>])[^>]*>|<\/wp:anchor>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const entries = [];
  let depth = 0;
  let openTag = null;
  let bodyStart = -1;
  for (const k of tokens) {
    if (k.t.startsWith('<wp:anchor')) {
      if (depth === 0) { openTag = k.t; bodyStart = k.end; }
      depth += 1;
    } else {
      depth -= 1;
      if (depth === 0 && bodyStart !== -1) { entries.push({ openTag, body: xml.slice(bodyStart, k.at) }); openTag = null; bodyStart = -1; }
    }
  }
  return entries.map(({ openTag: tag, body }) => {
    const m = /\brelativeHeight="(-?\d+)"/.exec(tag);
    return { relativeHeight: m ? Number(m[1]) : null, family: anchorFamilyOf(body) };
  });
}

/**
 * `liveRows`: a document-order array of rows for ONE scope (images or shapes), already filtered
 * by the caller to the floating, in-scope subset -- this function never filters live rows, it
 * only zips by position. `family`: 'image' or 'shape' -- which stored anchors this `liveRows`
 * subset may be compared against (kor4: the stored anchor list is ALWAYS the whole document's,
 * so a mixed document needs this filter BEFORE the count check, or every row would fail-closed --
 * see the module header). Returns { rows (new array; every row is a NEW frozen object carrying
 * `relativeHeight` -- unlike attachFloatingAlign, there is no live value to compare against, so
 * every row is touched), reconciled, reason, count }. `documentXml` null, or `unavailableReason`
 * set, leaves every row's relativeHeight null (never a guess).
 */
const VALID_ZORDER_FAMILIES = Object.freeze(['image', 'shape']);
function attachZOrder(liveRows, documentXml, unavailableReason, family) {
  // HOTFIX (GH #447/#448 kor4 follow-up, dev-lead decision): the SAME hardening as
  // attachFloatingAlign's own sibling (image-shape-placement-align-xml.cjs) -- a missing/unknown
  // `family` used to filter to ZERO stored anchors silently, indistinguishable from a genuine
  // count mismatch. Required now, validated first, named throw on a missed/typo'd call site.
  if (!VALID_ZORDER_FAMILIES.includes(family)) throw new Error(`attachZOrder: family must be one of ${VALID_ZORDER_FAMILIES.join('/')} (got ${JSON.stringify(family)}) -- every caller must name its own family, never omit it`);
  const live = Array.isArray(liveRows) ? liveRows : [];
  if (unavailableReason || typeof documentXml !== 'string') {
    return { rows: Object.freeze(live.map(row => Object.freeze({ ...row, relativeHeight: null }))), reconciled: false, reason: unavailableReason || 'stored-read-unavailable: no document.xml', count: live.length };
  }
  const stored = storedAnchorZOrder(documentXml).filter(s => s.family === family);
  if (stored.length !== live.length) {
    return { rows: Object.freeze(live.map(row => Object.freeze({ ...row, relativeHeight: null }))), reconciled: false, reason: `live-document-differs-from-stored-package: floating-anchor-count live=${live.length} stored(${family})=${stored.length}`, count: live.length };
  }
  const rows = live.map((row, i) => Object.freeze({ ...row, relativeHeight: stored[i].relativeHeight }));
  return { rows: Object.freeze(rows), reconciled: true, reason: null, count: live.length };
}

module.exports = { storedAnchorZOrder, attachZOrder, anchorFamilyOf };
