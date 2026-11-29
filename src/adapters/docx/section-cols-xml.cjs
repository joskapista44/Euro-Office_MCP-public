'use strict';

/**
 * GH #466 U1-G12: the STORED column layout of every section, read from `word/document.xml` only.
 *
 * `<w:cols w:num w:equalWidth w:space w:sep>` and its `<w:col w:w w:space>` children inside a section's own `<w:sectPr>`, listed in DOCUMENT ORDER -- the order `doc.GetSections()` answers (section-type-xml.cjs's measured
 * premise); a `<w:sectPrChange>` (a tracked section-property change) holds a NESTED `<w:sectPr>` with the OLD properties and is cut out first. An ABSENT element / attribute is `null`: the package does not STATE a value, so the reader
 * never writes one down for it (`cols: null` = no <w:cols> in that sectPr). The LAST child's own `space` is whatever the engine stored (LIVE: 0) -- the verify does not judge it. Pure function, no I/O.
 */

const attrOf = (xml, a) => { const m = new RegExp(`\\b${a}="([^"]*)"`).exec(xml || ''); return m ? m[1] : null; };

/** document.xml text -> { sections: [{ cols: { num, equalWidth, space, sep, children: [{ w, space }] } | null }] } in document order, or { sections: null, reason } when the part is not readable text */
function storedSectionColumns(documentXml) {
  if (typeof documentXml !== 'string' || documentXml.length === 0) return { sections: null, reason: 'document-xml-unreadable' };
  const text = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '');
  const sections = [];
  for (const m of text.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)) {
    const cm = /<w:cols\b([^>]*?)(?:\/>|>([\s\S]*?)<\/w:cols>)/.exec(m[0]);
    sections.push({ cols: cm ? { num: attrOf(cm[1], 'w:num'), equalWidth: attrOf(cm[1], 'w:equalWidth'), space: attrOf(cm[1], 'w:space'), sep: attrOf(cm[1], 'w:sep'),
      children: [...String(cm[2] || '').matchAll(/<w:col\b([^>]*)\/?>/g)].map(k => ({ w: attrOf(k[1], 'w:w'), space: attrOf(k[1], 'w:space') })) } : null });
  }
  return { sections };
}

module.exports = { storedSectionColumns };
