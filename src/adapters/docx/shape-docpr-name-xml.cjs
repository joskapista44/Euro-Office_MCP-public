'use strict';

/**
 * GH #445 U3: the STORED wp:docPr name of every top-level floating <wp:anchor>, in document order, tagged with its own family -- the SAME
 * depth-counted token scan image-shape-zorder-xml.cjs uses (own file: one concern per file). WHY: `group_drawings` must carry each member's EXISTING docPr name across the
 * grouping. LIVE (GH #445 U2, prod): the group takes the GRAPHIC OBJECT's own name (wps:cNvPr), NOT the wp:docPr -- a docPr-only name is LOST-AT-GROUP, and the PUBLIC
 * ApiDrawing.SetName(name) called on the member BEFORE the group is NOT-LOST (N3). No live ToJSON/read row carries the docPr name, so it is read from the stored package
 * (enrichObservation) and zipped to the live floating-shape rows by position, exactly like attachZOrder.
 *
 * A name that cannot be read (no document.xml, a live/stored count mismatch, an anchor without a docPr name) is a NAMED null, never a guess: the caller then reports
 * `names-preserved: false` with the reason.
 */

const { anchorFamilyOf } = require('./image-shape-zorder-xml.cjs');

const decode = s => String(s).replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** the PAGE rectangle { off:[x,y], ext:[cx,cy] } (EMU) of an anchor whose BOTH positions are page-relative numeric offsets; null otherwise (a named gap, never a guess) */
function pageRectOf(body) {
  const axis = tag => { const m = new RegExp(`<wp:${tag}\\b[^>]*relativeFrom="([^"]*)"[^>]*>([\\s\\S]*?)</wp:${tag}>`).exec(body); if (!m || m[1] !== 'page') return null; const o = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(m[2]); return o ? Number(o[1]) : null; };
  const x = axis('positionH'); const y = axis('positionV');
  const e = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(body);
  return x === null || y === null || !e ? null : { off: [x, y], ext: [Number(e[1]), Number(e[2])] };
}

/** every top-level <wp:anchor> element's docPr name (decoded) and family, document order */
function storedAnchorNames(documentXml) {
  const xml = String(documentXml || '');
  const tokens = [...xml.matchAll(/<wp:anchor(?=[\s>])[^>]*>|<\/wp:anchor>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const bodies = [];
  let depth = 0; let bodyStart = -1;
  for (const k of tokens) {
    if (k.t.startsWith('<wp:anchor')) { if (depth === 0) bodyStart = k.end; depth += 1; } else {
      depth -= 1;
      if (depth === 0 && bodyStart !== -1) { bodies.push(xml.slice(bodyStart, k.at)); bodyStart = -1; }
    }
  }
  return bodies.map(body => {
    const dp = /<wp:docPr\b([^>]*?)\/?>/.exec(body);
    const nm = dp ? /\bname="([^"]*)"/.exec(dp[1]) : null;
    return { family: anchorFamilyOf(body), name: nm ? decode(nm[1]) : null, rect: pageRectOf(body) };
  });
}

/**
 * `liveRows`: the document-order FLOATING shape rows (drawingType 'anchor'), the SAME subset attachZOrder is handed for the 'shape' family. Returns
 * { reconciled, reason, count, names, rects } where rects[i] is the stored PAGE rectangle (or null) and names[i] is the stored docPr name of liveRows[i] (a string) or null; `reconciled:false` leaves every name null.
 */
function attachDocPrNames(liveRows, documentXml, unavailableReason) {
  const live = Array.isArray(liveRows) ? liveRows : [];
  const none = reason => ({ reconciled: false, reason, count: live.length, names: live.map(() => null), rects: live.map(() => null) });
  if (unavailableReason || typeof documentXml !== 'string') return none(unavailableReason || 'stored-read-unavailable: no document.xml');
  const stored = storedAnchorNames(documentXml).filter(s => s.family === 'shape');
  if (stored.length !== live.length) return none(`live-document-differs-from-stored-package: floating-shape-count live=${live.length} stored=${stored.length}`);
  return { reconciled: true, reason: null, count: live.length, names: stored.map(s => (typeof s.name === 'string' && s.name !== '' ? s.name : null)), rects: stored.map(s => s.rect) };
}

module.exports = { storedAnchorNames, attachDocPrNames };
