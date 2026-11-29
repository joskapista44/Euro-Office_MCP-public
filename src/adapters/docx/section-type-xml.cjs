'use strict';

/**
 * GH #455 U2b: the STORED section break types, read from `word/document.xml` only.
 *
 * OOXML's `<w:type>` inside a section's own `<w:sectPr>` says how THAT section BEGINS (nextPage | evenPage | oddPage | continuous); an ABSENT `<w:type>` means the format's default, `nextPage`.
 * The sectPr elements are listed in DOCUMENT ORDER: a section that closes at a paragraph carries its sectPr in that paragraph's `<w:pPr>`, the FINAL section's sectPr is the body-level one at the end --
 * so the n-th sectPr is the n-th section (the same order `doc.GetSections()` answers; LIVE-measured, GH #455 U1b: secs[k].SetType lands on the k-th stored sectPr).
 *
 * A `<w:sectPrChange>` (a tracked section-property change) holds a NESTED `<w:sectPr>` with the OLD properties: it is cut out first, otherwise it would count as a section of its own.
 */

const DEFAULT_TYPE = 'nextPage';
const KNOWN = Object.freeze(['nextPage', 'evenPage', 'oddPage', 'continuous']);

/** document.xml text -> { sections: [{ type }] } in document order, or { sections: null, reason } when the package part is not readable text */
function storedSectionTypes(documentXml) {
  if (typeof documentXml !== 'string' || documentXml.length === 0) return { sections: null, reason: 'document-xml-unreadable' };
  const text = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '');
  const sections = [];
  for (const m of text.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)) {
    const t = m[0].match(/<w:type\b[^>]*?\bw:val="([^"]*)"/);
    sections.push({ type: t ? t[1] : DEFAULT_TYPE });
  }
  return { sections };
}

module.exports = { storedSectionTypes, DEFAULT_TYPE, KNOWN };
