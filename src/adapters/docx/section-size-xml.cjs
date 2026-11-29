'use strict';

/**
 * GH #466 U1-G1: the STORED page size of every section, read from `word/document.xml` only.
 *
 * `<w:pgSz w:w w:h w:orient>` and `<w:pgMar ...>` inside a section's own `<w:sectPr>`. The sectPr elements are listed in DOCUMENT ORDER -- the order `doc.GetSections()` answers (section-type-xml.cjs's own
 * measured premise); a `<w:sectPrChange>` (a tracked section-property change) holds a NESTED `<w:sectPr>` with the OLD properties and is cut out first. An ABSENT attribute is `null`: the package does not
 * STATE a value, so the reader never writes one down for it. `orientation` is the attribute as stored (`portrait` | `landscape` | null) -- the engine derives it from the w / h ratio (GH #466 U1-G1 probe).
 */

const MARGIN_ATTRS = Object.freeze(['top', 'right', 'bottom', 'left', 'header', 'footer', 'gutter']);

/** document.xml text -> { sections: [{ widthTwips, heightTwips, orientation, margins: { top, right, bottom, left, header, footer, gutter } }] } in document order, or { sections: null, reason } when the part is not readable text */
function storedSectionSizes(documentXml) {
  if (typeof documentXml !== 'string' || documentXml.length === 0) return { sections: null, reason: 'document-xml-unreadable' };
  const text = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '');
  const num = (attrs, name) => { const m = new RegExp(`\\bw:${name}="(-?\\d+)"`).exec(attrs); return m ? Number(m[1]) : null; };
  const sections = [];
  for (const m of text.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)) {
    const sz = /<w:pgSz\b([^>]*)\/?>/.exec(m[0]); const mar = /<w:pgMar\b([^>]*)\/?>/.exec(m[0]);
    const or = sz ? /\bw:orient="([^"]*)"/.exec(sz[1]) : null;
    sections.push({ widthTwips: sz ? num(sz[1], 'w') : null, heightTwips: sz ? num(sz[1], 'h') : null, orientation: or ? or[1] : null,
      margins: Object.fromEntries(MARGIN_ATTRS.map(k => [k, mar ? num(mar[1], k) : null])) });
  }
  return { sections };
}

module.exports = { storedSectionSizes, MARGIN_ATTRS };
