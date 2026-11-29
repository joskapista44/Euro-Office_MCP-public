'use strict';

/**
 * GH #455 U2: manual page breaks (`<w:br w:type="page"/>`) read from the STORED package only (`word/document.xml`). The live engine exposes no public getter for a run-level break (the same
 * situation class as note-numbering-xml.cjs / noproof-xml.cjs), so this is a pure parser over the raw XML, never a live-engine call.
 *
 * What it returns, per paragraph in document order: { text, count, endsWithBreak }.
 *   text          the paragraph's own <w:t> text, concatenated, entities unescaped (the SAME text the anchor convention of every DOCX family matches on)
 *   count         how many `<w:br w:type="page">` the paragraph carries (a column break, a plain line break and `<w:lastRenderedPageBreak/>` are NOT page breaks)
 *   endsWithBreak the LAST content token of the paragraph (a non-empty <w:t> or a page break) is a page break, i.e. no text follows the break
 *
 * NAMED limits, never silently widened: paragraphs inside a text box (`<w:txbxContent>`) are skipped (they are not body paragraphs); a break that Word expresses as a paragraph property
 * (`pageBreakBefore`) is a different thing and is NOT counted here (format_text owns it); header / footer parts are not read (document.xml only).
 */

const { unescapeXmlString: unescapeXml } = require('../../shared/xml-entities.cjs');

const PARAGRAPH = /<w:p\b(?:[^>]*\/>|[^>]*>[\s\S]*?<\/w:p>)/g;
const TOKEN = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:br\b([^>]*)\/?>/g;
const IS_PAGE_BREAK = attrs => /\bw:type\s*=\s*"page"/.test(attrs);

function paragraphOf(pXml) {
  let text = ''; let count = 0; let last = null;
  for (const m of pXml.matchAll(TOKEN)) {
    if (m[2] !== undefined) {
      if (IS_PAGE_BREAK(m[2])) { count += 1; last = 'break'; }
    } else if (m[1] !== '') { text += unescapeXml(m[1]); last = 'text'; }
  }
  return { text, count, endsWithBreak: count > 0 && last === 'break' };
}

function storedPageBreaks(documentXml) {
  if (typeof documentXml !== 'string' || documentXml === '') return { paragraphs: null, gap: 'UNOBSERVABLE:page-breaks-document-xml-unreadable' };
  const body = documentXml.replace(/<w:txbxContent\b[\s\S]*?<\/w:txbxContent>/g, '');
  return { paragraphs: (body.match(PARAGRAPH) || []).map(paragraphOf), gap: null };
}

module.exports = { storedPageBreaks };
