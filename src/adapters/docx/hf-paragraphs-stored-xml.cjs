'use strict';

/**
 * GH #466 U1-G11: the STORED paragraphs of the document body and of every header / footer part, addressed by ROLE (section index, header | footer, variant), read from the saved package.
 *
 * `word/document.xml` lists the sections' `<w:sectPr>` in DOCUMENT ORDER (the order `doc.GetSections()` answers; section-type-xml.cjs's measured premise, a `<w:sectPrChange>` cut out first); each sectPr names its parts with
 * `<w:headerReference w:type="default|first|even" r:id>` / `<w:footerReference ...>`, and `word/_rels/document.xml.rels` maps the id to the part. The task's variant `title` is the OOXML `first`. A role is
 * keyed `s<section>.<header|footer>.<default|title|even>`; the engine may RENAME a part on a real write, so parts are always compared by ROLE, never by file name. Pure functions, no I/O: the caller hands in the text of the parts.
 */

const { storedParagraphs } = require('./table-props-stored-xml.cjs');

const VARIANT_OF_TYPE = Object.freeze({ default: 'default', first: 'title', even: 'even' });

/** document.xml + rels text -> [{ role, target }]: every header / footer reference of every section, the part path as `word/<target>` (null target when the relationship is missing) */
function storedHfRoles(documentXml, relsXml) {
  if (typeof documentXml !== 'string' || !documentXml) return { roles: null, reason: 'document-xml-unreadable' };
  if (typeof relsXml !== 'string') return { roles: null, reason: 'document-rels-unreadable' };
  const rels = {}; for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) { const id = /\bId="([^"]*)"/.exec(m[1]); const tg = /\bTarget="([^"]*)"/.exec(m[1]); if (id && tg) rels[id[1]] = tg[1]; }
  const text = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '');
  const roles = []; let section = 0;
  for (const m of text.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)) {
    for (const r of m[0].matchAll(/<w:(header|footer)Reference\b([^>]*)\/?>/g)) {
      const type = (/\bw:type="([^"]*)"/.exec(r[2]) || [])[1]; const rid = (/\br:id="([^"]*)"/.exec(r[2]) || [])[1];
      const variant = VARIANT_OF_TYPE[type]; if (!variant) continue;
      const target = rid && rels[rid] ? (rels[rid].startsWith('/') ? rels[rid].slice(1) : `word/${rels[rid]}`) : null;
      roles.push({ role: `s${section}.${r[1]}.${variant}`, target });
    }
    section += 1;
  }
  return { roles, sectionCount: section };
}

/** -> { body: [paragraph], parts: { role: [paragraph] | null } } -- `readPart(path)` -> the part's XML text | null. A role whose part is missing / unreadable maps to null (never to an empty list). */
function storedHfParagraphs(documentXml, relsXml, readPart) {
  const r = storedHfRoles(documentXml, relsXml);
  if (!r.roles) return { body: null, parts: null, reason: r.reason };
  const parts = {};
  for (const x of r.roles) { const xml = x.target ? readPart(x.target) : null; parts[x.role] = typeof xml === 'string' ? storedParagraphs(xml) : null; }
  return { body: storedParagraphs(documentXml), parts, sectionCount: r.sectionCount };
}

module.exports = { storedHfRoles, storedHfParagraphs };
