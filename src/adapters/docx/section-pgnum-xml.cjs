'use strict';

/**
 * GH #424 U1a: the STORED page-number settings (`<w:pgNumType>`) of every section, read from `word/document.xml` only.
 *
 * OOXML's `<w:pgNumType w:start="..." w:fmt="..." w:chapStyle="...">` inside a section's own `<w:sectPr>` restarts / formats that section's page numbers. The sectPr elements are listed in DOCUMENT ORDER (the n-th sectPr
 * is the section `doc.GetSections()` answers -- section-type-xml.cjs's / section-distance-xml.cjs's measured premise); a `<w:sectPrChange>` (a tracked section-property change) holds a NESTED `<w:sectPr>` with the OLD
 * properties and is cut out first. An ABSENT element or attribute is `null` -- the package does not STATE one, so the reader never writes a default down for it (a value is a measurement, `null` is "not stated").
 * `start` is a number (a stored negative number or 0 is kept verbatim: the reader reports, it does not judge).
 */

/** document.xml text -> { sections: [{ start, format, chapStyle }] } in document order, or { sections: null, reason } when the part is not readable text */
function storedSectionPageNumbers(documentXml) {
  if (typeof documentXml !== 'string' || documentXml.length === 0) return { sections: null, reason: 'document-xml-unreadable' };
  const text = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '');
  const sections = [];
  const str = (attrs, name) => { const m = new RegExp(`\\bw:${name}="([^"]*)"`).exec(attrs); return m ? m[1] : null; };
  for (const m of text.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)) {
    const pg = /<w:pgNumType\b([^>]*)\/?>/.exec(m[0]);
    const raw = pg ? str(pg[1], 'start') : null;
    const start = raw !== null && /^-?\d+$/.test(raw) ? Number(raw) : null;
    sections.push({ start, format: pg ? str(pg[1], 'fmt') : null, chapStyle: pg ? str(pg[1], 'chapStyle') : null });
  }
  return { sections };
}

module.exports = { storedSectionPageNumbers };
