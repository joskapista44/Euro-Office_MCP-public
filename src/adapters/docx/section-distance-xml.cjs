'use strict';

/**
 * GH #464 U1c-b: the STORED header / footer DISTANCES of every section, read from `word/document.xml` only.
 *
 * OOXML's `<w:pgMar w:header="..." w:footer="...">` inside a section's own `<w:sectPr>` is the distance (twips) from the page edge to the header / footer. The sectPr elements are listed in DOCUMENT ORDER (the n-th sectPr is the n-th section, the same order
 * `doc.GetSections()` answers -- section-type-xml.cjs's own measured premise); a `<w:sectPrChange>` (a tracked section-property change) holds a NESTED `<w:sectPr>` with the OLD properties and is cut out first.
 * An ABSENT attribute is `null` -- the format has a default, but the package does not STATE one, so the reader never writes one down for it (a value is a measurement, `null` is "not stated").
 */

/** document.xml text -> { sections: [{ headerDistance, footerDistance }] } in document order, or { sections: null, reason } when the part is not readable text */
function storedSectionDistances(documentXml) {
  if (typeof documentXml !== 'string' || documentXml.length === 0) return { sections: null, reason: 'document-xml-unreadable' };
  const text = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '');
  const sections = [];
  const read = (attrs, name) => { const m = new RegExp(`\\bw:${name}="(-?\\d+)"`).exec(attrs); return m ? Number(m[1]) : null; };
  for (const m of text.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)) {
    const pm = /<w:pgMar\b([^>]*)\/?>/.exec(m[0]);
    sections.push({ headerDistance: pm ? read(pm[1], 'header') : null, footerDistance: pm ? read(pm[1], 'footer') : null });
  }
  return { sections };
}

module.exports = { storedSectionDistances };
