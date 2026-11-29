'use strict';

/**
 * GH #430 (parent #370): per-section footnote/endnote numbering (w:numFmt/w:numStart/w:numRestart/
 * w:pos), parsed from the STORED package only -- `word/settings.xml` (document-wide footnotePr/
 * endnotePr) and `word/document.xml` (per-section sectPr overrides). Never the live engine: GH #412
 * LIVE CONFIRMED (test/live/docx-gh412-note-numbering.live.cjs, landed 146d5d01) that ApiDocument
 * and ApiSection expose ZERO footnote/endnote-numbering methods, read or write, at either level.
 *
 * SECTION INDEXING (ECMA-376): every `<w:sectPr>` in `document.xml` -- one embedded in a paragraph's
 * `<w:pPr>` (marks the end of the section it closes) or the document body's own trailing one
 * (the LAST section's properties, outside any `<w:pPr>`) -- taken together, IN DOCUMENT ORDER, are
 * exactly the document's sections, in order. No other location is valid, so a plain, structured,
 * in-order extraction of every `<w:sectPr>` block already gives the correct section index: no
 * separate pPr-vs-trailing classification is needed for ordering (GH #412's own
 * `sectPrHasNotePrOverride` only asked "does ANY sectPr carry one", never per-section values or
 * position -- that is the gap this module closes).
 */

const attrOf = (tagXml, name) => { const m = tagXml && tagXml.match(new RegExp(`w:${name}="([^"]*)"`)); return m ? m[1] : null; };
const FIELDS = Object.freeze(['numFmt', 'numStart', 'numRestart', 'pos']);

/** One block of XML's own `<w:footnotePr>`/`<w:endnotePr>` -> per-field raw value or null (the
 * sub-tag is simply absent) -- the SAME sub-tag-inside-the-SAME-block discipline as GH #412's own
 * `storedNotePrIn` (w:numFmt/w:pos are shared tag names used elsewhere in the same files too), just
 * reused here against an ARBITRARY block (settings.xml's own text, or one `<w:sectPr>` block). */
function notePrFieldsOf(blockXml, kind) {
  const tag = kind === 'footnote' ? 'footnotePr' : 'endnotePr';
  const xml = String(blockXml || '');
  const openClose = new RegExp(`<w:${tag}\\b[^>]*>([\\s\\S]*?)<\\/w:${tag}>`).exec(xml);
  const selfClosed = new RegExp(`<w:${tag}\\b[^>]*\\/>`).test(xml);
  if (!openClose && !selfClosed) return { numFmt: null, numStart: null, numRestart: null, pos: null };
  const inner = openClose ? openClose[1] : '';
  const subTag = name => { const m = inner.match(new RegExp(`<w:${name}\\b[^>]*\\/?>`)); return m ? attrOf(m[0], 'val') : null; };
  return { numFmt: subTag('numFmt'), numStart: subTag('numStart'), numRestart: subTag('numRestart'), pos: subTag('pos') };
}

/** GH #430 v3 review: strips `<w:pPrChange>`/`<w:sectPrChange>` content before the sectPr
 * search below -- both can hold a NESTED, STALE `<w:sectPr>` that is NOT the current section's own
 * properties: `w:pPrChange` records a paragraph's PRIOR properties before a tracked edit (and, on
 * the paragraph that ends a section, that prior-pPr can itself carry a `<w:sectPr>` for a tracked
 * section-break change) -- left in, it is counted as an EXTRA section and shifts every later index;
 * `w:sectPrChange` is a CHILD of a real, current `<w:sectPr>` holding the section's PRIOR properties
 * before a tracked section-property change -- left in, the OUTER sectPrBlocksIn regex (lazy,
 * `[\s\S]*?`) terminates at the FIRST `</w:sectPr>` it finds, which is the INNER, stale one, so the
 * outer block's own match is truncated and its real footnotePr/endnotePr (if positioned after the
 * sectPrChange child) is silently dropped from the match entirely. Stripping both BEFORE the sectPr
 * search removes only the nested/stale content; the real, current `<w:sectPr>...</w:sectPr>`
 * boundaries (and everything else inside them) are untouched. GH #470 Track Changes: a real
 * document shape, not theoretical. */
function stripRevisionMarkup(documentXml) {
  return String(documentXml || '')
    .replace(/<w:pPrChange\b[^>]*>[\s\S]*?<\/w:pPrChange>/g, '')
    .replace(/<w:sectPrChange\b[^>]*>[\s\S]*?<\/w:sectPrChange>/g, '');
}

/** every `<w:sectPr>` block in `document.xml`, in document order (self-closing or open/close) --
 * AFTER stripping revision-tracking markup that can carry a stale, nested `<w:sectPr>` of its own
 * (stripRevisionMarkup above). */
function sectPrBlocksIn(documentXml) {
  return stripRevisionMarkup(documentXml).match(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g) || [];
}

/** per field: the SECTION's own value if its sectPr carries it, else the DOCUMENT-wide (settings.xml)
 * value if that carries it, else null -- each independently named `source`: 'section' | 'document' |
 * 'absent'. Never a guessed engine default (decimal/1/continuous/pageBottom|docEnd) -- GH #412's own
 * v1 lesson: a measured value indistinguishable from the engine's default proves nothing. */
function resolveFields(sectionFields, documentFields) {
  const out = {};
  for (const field of FIELDS) {
    if (sectionFields[field] !== null) out[field] = { value: sectionFields[field], source: 'section' };
    else if (documentFields[field] !== null) out[field] = { value: documentFields[field], source: 'document' };
    else out[field] = { value: null, source: 'absent' };
  }
  return out;
}

/** GH #430: the full per-section projection -- one entry per section, in document order:
 * { sectionIndex, footnote, endnote }, each of footnote/endnote resolved PER FIELD (resolveFields).
 * A document with zero sectPr blocks (should not happen -- every DOCX has at least the body-trailing
 * one -- but a malformed/truncated document.xml is possible) returns an empty array, never a guess. */
function parseNoteNumbering(settingsXml, documentXml) {
  const docFootnote = notePrFieldsOf(settingsXml, 'footnote');
  const docEndnote = notePrFieldsOf(settingsXml, 'endnote');
  return sectPrBlocksIn(documentXml).map((block, sectionIndex) => ({
    sectionIndex,
    footnote: resolveFields(notePrFieldsOf(block, 'footnote'), docFootnote),
    endnote: resolveFields(notePrFieldsOf(block, 'endnote'), docEndnote),
  }));
}

module.exports = { parseNoteNumbering, notePrFieldsOf, sectPrBlocksIn, resolveFields, FIELDS, stripRevisionMarkup };
