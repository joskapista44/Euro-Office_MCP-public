'use strict';

/**
 * GH #466 U1-G3: the STORED mirror of drawing-resolve.cjs's live chain walk for a chart target { afterParagraph, ordinal }. The live walk (chainFinderSource): the body element list; the anchor is the ONE paragraph
 * whose text equals the anchor text (zero or several = refused); then `ordinal` following elements, EACH a paragraph with EMPTY text holding EXACTLY ONE chart drawing; the last one is the target. This module answers the same question
 * from the SAVED word/document.xml, so a target that cannot resolve is refused BEFORE any editor session opens (nothing opened, nothing saved, the file byte-identical). Pure, no I/O.
 *
 * Body elements counted: top-level w:p, w:tbl and w:sdt (what the live element list is made of); bookmark / permission / section-property markers are not elements. A paragraph's text is its w:t runs (w:delText never).
 * A top-level element that is not a paragraph in the slot is refused by name; the READER never guesses -- when the body cannot be tokenised, the result is { ok: null } (unmeasured) and the caller falls through to the live walk.
 */

const { decodeXmlEntities: decode } = require('../../shared/xml-entities.cjs');
const ELEMENT = Object.freeze({ p: 'p', tbl: 'tbl', sdt: 'sdt' });

/** the top-level children of w:body that are body elements: [{ kind: 'p' | 'tbl' | 'sdt', text, charts }] ; null when the body cannot be tokenised */
function storedBodyElements(documentXml) {
  const xml = String(documentXml || '');
  const open = /<w:body\b[^>]*>/.exec(xml); const closeAt = xml.lastIndexOf('</w:body>');
  if (!open || closeAt < 0 || closeAt < open.index) return null;
  const inner = xml.slice(open.index + open[0].length, closeAt);
  const out = []; let depth = 0; let start = -1; let name = null; let drawingStart = 0;
  const tok = /<(\/?)([A-Za-z_][\w.-]*:[\w.-]+|[A-Za-z_][\w.-]*)\b[^>]*?(\/?)>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>/g;
  let m;
  while ((m = tok.exec(inner)) !== null) {
    if (m[2] === undefined) continue; // comment / processing instruction
    const closing = m[1] === '/'; const selfClosing = m[3] === '/';
    if (!closing && depth === 0) { start = m.index; name = m[2]; }
    if (!closing && !selfClosing) depth += 1;
    else if (closing) { depth -= 1; if (depth < 0) return null; }
    if (depth === 0 && start >= 0) {
      const kind = name && name.startsWith('w:') ? ELEMENT[name.slice(2)] : undefined;
      if (kind) {
        const s = inner.slice(start, m.index + m[0].length);
        const text = [...s.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(x => decode(x[1])).join('');
        const dr = [...s.matchAll(/<w:drawing\b[\s\S]*?<\/w:drawing>/g)].map(d => d[0]);
        const charts = dr.filter(d => /<c:chart\b/.test(d)).length;
        // GH #466 U1-G4: a drawing GROUP (wpg:wgp) is the live class 'group'; its own placement kind (anchor | inline) and its position among the paragraph's drawings are kept for the stored verify
        const groupAt = []; dr.forEach((d, k) => { if (/<wpg:wgp\b/.test(d)) groupAt.push({ k, placement: /<wp:anchor\b/.test(d) ? 'anchor' : (/<wp:inline\b/.test(d) ? 'inline' : null) }); });
        out.push({ kind, text, charts, groups: groupAt.length, groupAt, drawings: dr.length, drawingStart });
        drawingStart += dr.length;
      }
      start = -1; name = null;
    }
  }
  return depth === 0 ? out : null;
}

/** the chain walk for a drawing of `what` ('chart' | 'group'): { ok: true, index, drawingIndex, placement } | { ok: false, reason } | { ok: null } (body unreadable -> the live walk decides). drawingIndex = the target's position among ALL w:drawing of the body, document order */
function storedDrawingChain(documentXml, anchorText, ordinal, what) {
  const els = storedBodyElements(documentXml);
  if (els === null) return { ok: null };
  const field = what === 'group' ? 'groups' : 'charts';
  const hits = []; els.forEach((e, i) => { if (e.kind === 'p' && e.text === anchorText) hits.push(i); });
  if (hits.length === 0) return { ok: false, reason: 'anchor-paragraph-not-found' };
  if (hits.length > 1) return { ok: false, reason: 'anchor-paragraph-ambiguous' };
  let idx = -1;
  for (let slot = 1; slot <= ordinal; slot += 1) {
    const e = els[hits[0] + slot];
    if (!e) return { ok: false, reason: `slot-${slot}-missing` };
    if (e.kind !== 'p') return { ok: false, reason: `slot-${slot}-not-a-paragraph` };
    if (e.text !== '') return { ok: false, reason: `slot-${slot}-not-empty` };
    if (e[field] !== 1) return { ok: false, reason: `slot-${slot}-${what}-count-${e[field]}` };
    idx = hits[0] + slot;
  }
  const t = els[idx];
  return what === 'group' ? { ok: true, index: idx, drawingIndex: t.drawingStart + t.groupAt[0].k, placement: t.groupAt[0].placement } : { ok: true, index: idx };
}
/** the chart chain walk (the GH #466 U1-G3 name) */
const storedChartChain = (documentXml, anchorText, ordinal) => storedDrawingChain(documentXml, anchorText, ordinal, 'chart');

module.exports = { storedBodyElements, storedChartChain, storedDrawingChain };
