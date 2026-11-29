'use strict';

/**
 * GH #440 U2 kor4 (decision B, zero): the live engine's own ToJSON align getter
 * for a floating image/shape can DISAGREE with the stored value ('top' stored, 'outside'
 * reported -- the kor3 LIVE finding, prod, zero, 2026-11-23) while every OFFSET-based axis
 * (hOffset/vOffset, relativeFrom) already round-trips correctly (U1 LIVE + GH #426/GH #306
 * evidence) -- so ONLY the align string (hAlign / vAlign) is ever replaced here, never the
 * offset / relativeFrom fields, and only when the engine actually used an align (the stored
 * <wp:align> element is present for that axis; an offset-based axis has none, and stays untouched).
 *
 * SOURCE: the SAME regex-token-scan pattern as table-row-cell-props-xml.cjs / noproof-xml.cjs --
 * pure functions, no XML parser dependency, the caller (read-tools.cjs) hands in the
 * word/document.xml text already read from the stored package.
 *
 * SCOPE (v1, named): the caller passes in exactly the document-order subset it wants reconciled
 * (read-tools.cjs: images filtered to part === 'body' && placement === 'floating'; shapes have no
 * `part` field today -- read_shapes covers the body only). A header/footer image is therefore
 * never in the subset handed to this module -- not a claim its align is wrong, only unreconciled
 * (the SAME "top-level only" boundary table-row-cell-props-xml.cjs's own header draws for tables).
 *
 * Fail-closed, like every other stored-package reconciliation in this family: the subset's length
 * must equal the stored document's own top-level <wp:anchor> count, in document order -- any
 * mismatch (live document differs from the stored one, or the subset was built on a different
 * notion of "floating" than the engine used) leaves EVERY row on its live ToJSON value, with the
 * reason returned (never a guessed align).
 *
 * GH #447/#448 kor4 (the cross-check requested on the sibling card): the SAME
 * defect its z-order sibling (image-shape-zorder-xml.cjs) had before kor4 -- the count check compared a FAMILY-
 * filtered live subset against the document's TOTAL top-level <wp:anchor> count. On ANY mixed
 * document (a floating image AND a floating shape in the same file -- the common case) the counts
 * never matched for EITHER call, so the align reconciliation silently fell back to the live
 * (possibly-wrong-per-kor3) value on every mixed document, with no indication anything failed.
 * Fixed the SAME way: each stored anchor is now tagged with its own `family`
 * ('image' | 'shape' | 'group' | null), and `attachFloatingAlign` filters to the CALLER's family
 * before the count check -- see image-shape-zorder-xml.cjs's own header for the full reasoning
 * (why the first drawing-content marker in the body is reliable, and why group/unclassifiable
 * anchors are excluded from BOTH family counts, matching the live side already doing the same).
 */

/** the first drawing-content marker inside an anchor's own body identifies the family the
 * anchor's OWN content belongs to -- duplicated from image-shape-zorder-xml.cjs's own
 * anchorFamilyOf (same reasoning, own file, per this family's existing one-module-per-concern
 * split; kept in sync by the SAME static test fixtures both files share). */
function anchorFamilyOf(body) {
  const m = /<(pic:pic|wps:wsp|wpg:wgp)(?=[\s/>])/.exec(body);
  if (!m) return null;
  return m[1] === 'pic:pic' ? 'image' : m[1] === 'wps:wsp' ? 'shape' : 'group';
}

/** every top-level <wp:anchor>...</wp:anchor> block's own positionH/positionV align AND its own
 * `family` (see anchorFamilyOf above), in document order. A nested <wp:anchor> (should not occur
 * per OOXML; defensive only) is not double-counted -- same depth-counted token-scan style as
 * table-row-cell-props-xml.cjs's storedTablesIn. */
function storedAnchorAligns(documentXml) {
  const xml = String(documentXml || '');
  const tokens = [...xml.matchAll(/<wp:anchor(?=[\s>])[^>]*>|<\/wp:anchor>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const bodies = [];
  let depth = 0;
  let start = -1;
  for (const k of tokens) {
    if (k.t.startsWith('<wp:anchor')) {
      if (depth === 0) start = k.end;
      depth += 1;
    } else {
      depth -= 1;
      if (depth === 0 && start !== -1) { bodies.push(xml.slice(start, k.at)); start = -1; }
    }
  }
  const alignOf = s => { const m = /<wp:align(?:\s[^>]*)?>([^<]*)<\/wp:align>/.exec(s); return m ? m[1] : null; };
  return bodies.map(body => {
    const ph = (/<wp:positionH(?=[\s>])[^>]*>([\s\S]*?)<\/wp:positionH>/.exec(body) || [])[1] || '';
    const pv = (/<wp:positionV(?=[\s>])[^>]*>([\s\S]*?)<\/wp:positionV>/.exec(body) || [])[1] || '';
    return { hAlign: alignOf(ph), vAlign: alignOf(pv), family: anchorFamilyOf(body) };
  });
}

/**
 * `liveRows`: a document-order array of rows for ONE scope (images or shapes), already filtered
 * by the caller to the floating, in-scope subset -- this function never filters, it only zips by
 * position. `family`: 'image' or 'shape' -- which stored anchors this `liveRows` subset may be
 * compared against (kor4: see the module header -- the stored anchor list is ALWAYS the whole
 * document's). Returns { rows (new array; a changed row is a new frozen object, an unchanged one
 * is the SAME reference), reconciled, reason, count }. `documentXml` null, or `unavailableReason`
 * set, leaves every row on its live value (`reconciled:false`, the reason given, never a guess).
 */
const VALID_ZORDER_FAMILIES = Object.freeze(['image', 'shape']);
function attachFloatingAlign(liveRows, documentXml, unavailableReason, family) {
  // HOTFIX (GH #447/#448 kor4 follow-up, dev-lead decision): a MISSING or UNKNOWN
  // `family` used to filter the stored anchor list down to ZERO, silently, every single time
  // (`s.family === undefined` is never true) -- which LOOKED like a normal count-mismatch
  // (reconciled:false), not a caller bug, so adapter.cjs's own missed 4th-argument call site
  // went undetected since kor4 shipped. `family` is now REQUIRED and validated FIRST, with its
  // own named failure -- a future missed/typo'd call site throws immediately, in CI/offline
  // tests, instead of silently degrading to a plausible-looking `reconciled:false`.
  if (!VALID_ZORDER_FAMILIES.includes(family)) throw new Error(`attachFloatingAlign: family must be one of ${VALID_ZORDER_FAMILIES.join('/')} (got ${JSON.stringify(family)}) -- every caller must name its own family, never omit it`);
  const live = Array.isArray(liveRows) ? liveRows : [];
  if (unavailableReason || typeof documentXml !== 'string') {
    return { rows: live, reconciled: false, reason: unavailableReason || 'stored-read-unavailable: no document.xml', count: live.length };
  }
  const stored = storedAnchorAligns(documentXml).filter(s => s.family === family);
  if (stored.length !== live.length) {
    return { rows: live, reconciled: false, reason: `live-document-differs-from-stored-package: floating-anchor-count live=${live.length} stored(${family})=${stored.length}`, count: live.length };
  }
  const rows = live.map((row, i) => {
    const s = stored[i];
    const hAlign = s.hAlign !== null ? s.hAlign : row.hAlign;
    const vAlign = s.vAlign !== null ? s.vAlign : row.vAlign;
    if (hAlign === row.hAlign && vAlign === row.vAlign) return row;
    return Object.freeze({ ...row, hAlign, vAlign });
  });
  return { rows: Object.freeze(rows), reconciled: true, reason: null, count: live.length };
}

module.exports = { storedAnchorAligns, attachFloatingAlign, anchorFamilyOf };
