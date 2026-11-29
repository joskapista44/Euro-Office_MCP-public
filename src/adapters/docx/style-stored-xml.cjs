'use strict';

/**
 * GH #466 U1-G10: the STORED paragraph properties of every style of the saved package, read from `word/styles.xml` only.
 *
 * A style is addressed by its NAME (`<w:name w:val>`), never by its styleId -- the engine may mint a new styleId on a real write (GH #292: measured `1_1`). The style's own `<w:pPr>` is read (spacing before / after / line / lineRule, indent,
 * jc -- the SAME raw-attribute shape as a paragraph's, table-props-stored-xml.cjs pPrOf) plus the flags a modify must not move (keepNext, keepLines, pageBreakBefore, outlineLvl); a `<w:tblStylePr>` (a table style's conditional block) and a tracked
 * `<w:pPrChange>` are cut out first, so neither leaks into the style's own pPr. The `must not change` comparison of every OTHER style is by VALUE on `pr` (the engine re-serialises styles.xml on a real write, so the raw block of a pre-write original is not comparable). An ABSENT element is `null` -- the package does not state a value,
 * so the reader never writes one down. Pure function, no I/O: the caller (docx-write-tools.cjs) hands in the saved package's styles.xml.
 */

const { pPrOf } = require('./table-props-stored-xml.cjs');

const { unescapeXmlOrEmpty: unescapeXml } = require('../../shared/xml-entities.cjs');
const flagOf = (xml, tag) => { const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(xml || ''); if (!m) return null; const v = /\bw:val="([^"]*)"/.exec(m[1]); return v ? v[1] : 'true'; };
const valOf = (xml, tag) => { const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(xml || ''); if (!m) return null; const v = /\bw:val="([^"]*)"/.exec(m[1]); return v ? v[1] : null; };

/** styles.xml text -> { styles: { name: { pr } }, duplicates: [name] } in file order, or { styles: null, reason } when the part is not readable text. Names are matched exactly; a case-insensitive twin is `duplicates`-listed only when its exact name repeats. */
function storedStyles(stylesXml) {
  if (typeof stylesXml !== 'string' || stylesXml.length === 0) return { styles: null, reason: 'styles-xml-unreadable' };
  const styles = {}; const duplicates = [];
  for (const block of stylesXml.match(/<w:style(?=[\s>])[\s\S]*?<\/w:style>/g) || []) {
    const n = /<w:name(?=[\s/>])[^>]*\bw:val="([^"]*)"/.exec(block); if (!n) continue;
    const name = unescapeXml(n[1]);
    const own = block.replace(/<w:tblStylePr\b[\s\S]*?<\/w:tblStylePr>/g, '').replace(/<w:pPrChange\b[\s\S]*?<\/w:pPrChange>/g, '');
    const pPr = (/<w:pPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:pPr>/.exec(own) || [])[1] || '';
    const pr = { ...pPrOf(pPr), keepNext: flagOf(pPr, 'keepNext'), keepLines: flagOf(pPr, 'keepLines'), pageBreakBefore: flagOf(pPr, 'pageBreakBefore'), outlineLvl: valOf(pPr, 'outlineLvl') };
    if (Object.prototype.hasOwnProperty.call(styles, name)) { duplicates.push(name); continue; }
    styles[name] = { pr };
  }
  return { styles, duplicates };
}

module.exports = { storedStyles };
