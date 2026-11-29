'use strict';

/**
 * GH #466 U1-G7: the STORED table-level alignment / cell spacing and the per-cell vertical alignment of every TOP-LEVEL table, read from `word/document.xml` only.
 *
 * `<w:tblPr><w:jc w:val>` (table alignment), `<w:tblPr><w:tblCellSpacing w:w w:type>` (the PER-SIDE cell spacing, twips when type is `dxa`), `<w:tcPr><w:vAlign w:val>` (cell vertical alignment). Tables are listed in
 * DOCUMENT ORDER and are depth-aware: a nested table never leaks its properties into its parent (the parent cell's own `tcPr` is the one before its first paragraph / nested table). An ABSENT element is `null` -- the
 * package does not STATE a value, so the reader never writes one down for it (the engine drops `w:jc` for `left`, the OOXML default: GH #466 U1-G7 LIVE probe). `text` is the cell's normalised text (every paragraph, joined by a space).
 *
 * GH #504 addition: `layout` is the table's own `<w:tblPr><w:tblLayout w:type>` (the raw `w:type` string, e.g. `fixed` / `autofit`, or `null` when absent). Read from the SAME `tblPr` slice as `jc`/`cellSpacing`, so it is
 * subject to the same tracked-change stripping above.
 *
 * Pure function, no I/O: the caller (docx-write-tools.cjs) hands in the saved package's document.xml.
 */

const { unescapeXmlOrEmpty: unescapeXml } = require('../../shared/xml-entities.cjs');
const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const attrOf = (xml, tag, attr) => { const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(xml || ''); if (!m) return null; const v = new RegExp(`\\b${attr}="([^"]*)"`).exec(m[1]); return v ? v[1] : null; };
/** the paragraph properties as STORED (raw attribute strings; null = not present): spacing before / after / line / lineRule, indent left / right / firstLine / hanging (w:start / w:end read as left / right), jc */
function pPrOf(pPrXml) {
  const x = pPrXml || '';
  const first = (a, b) => (a !== null ? a : b);
  return {
    before: attrOf(x, 'spacing', 'w:before'), after: attrOf(x, 'spacing', 'w:after'), line: attrOf(x, 'spacing', 'w:line'), lineRule: attrOf(x, 'spacing', 'w:lineRule'),
    left: first(attrOf(x, 'ind', 'w:left'), attrOf(x, 'ind', 'w:start')), right: first(attrOf(x, 'ind', 'w:right'), attrOf(x, 'ind', 'w:end')),
    firstLine: attrOf(x, 'ind', 'w:firstLine'), hanging: attrOf(x, 'ind', 'w:hanging'), jc: attrOf(x, 'jc', 'w:val'),
  };
}
/** every paragraph of ONE part (document.xml / a header / a footer), in order: [{ text, pr }] -- a paragraph's own w:pPr is the first one before its first run / content (a run-level or a section-level pPr never leaks) */
function storedParagraphs(partXml) {
  const xml = String(partXml || '');
  return [...xml.matchAll(/<w:p(?=[\s>])[^>]*>([\s\S]*?)<\/w:p>/g)].map(m => {
    const inner = m[1]; const first = inner.search(/<w:r(?=[\s>])|<w:hyperlink|<w:ins|<w:del/);
    const head = first === -1 ? inner : inner.slice(0, first);
    const pPr = (/<w:pPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:pPr>/.exec(head) || [])[1] || '';
    return { text: norm(unescapeXml([...inner.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(t => t[1]).join(''))), pr: pPrOf(pPr) };
  });
}
/** an on/off OOXML property element (w:cantSplit): present without a val or with a true value -> true; val 0 / false / off -> false; absent -> false (the default) */
const onOff = (xml, tag) => { const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(xml || ''); if (!m) return false; const v = /\bw:val="([^"]*)"/.exec(m[1]); return !(v && /^(0|false|off)$/i.test(v[1])); };
const valOf = (xml, tag, attr = 'w:val') => { const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(xml || ''); if (!m) return null; const v = new RegExp(`\\b${attr}="([^"]*)"`).exec(m[1]); return v ? v[1] : true; };
/** document.xml text -> { tables: [{ jc, cellSpacing: { w, type } | null, layout, rows: [{ cells: [{ vAlign, text }] }] }] } in document order, or { tables: null, reason } when the part is not readable text */
function storedTableProps(documentXml) {
  if (typeof documentXml !== 'string' || documentXml.length === 0) return { tables: null, reason: 'document-xml-unreadable' };
  const xml = documentXml.replace(/<w:tblPrChange\b[\s\S]*?<\/w:tblPrChange>/g, '').replace(/<w:tcPrChange\b[\s\S]*?<\/w:tcPrChange>/g, '').replace(/<w:trPrChange\b[\s\S]*?<\/w:trPrChange>/g, '');
  const toks = [...xml.matchAll(/<w:tbl(?=[\s>])[^>]*>|<\/w:tbl>|<w:tr(?=[\s>])[^>]*>|<\/w:tr>|<w:tc(?=[\s>])[^>]*>|<\/w:tc>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const top = []; const stack = [];
  for (const k of toks) {
    const open = /^<w:(tbl|tr|tc)\b/.exec(k.t); const close = /^<\/w:(tbl|tr|tc)>/.exec(k.t);
    if (open) { const node = { kind: open[1], contentStart: k.end, children: [], depth: stack.length }; if (stack.length) stack[stack.length - 1].children.push(node); stack.push(node); if (open[1] === 'tbl' && node.depth === 0) top.push(node); }
    else if (close && stack.length) { const node = stack.pop(); node.contentEnd = k.at; }
  }
  const slice = n => xml.slice(n.contentStart, n.contentEnd === undefined ? xml.length : n.contentEnd);
  const tables = top.map(tb => {
    const tbXml = slice(tb); const first = tbXml.search(/<w:tr(?=[\s>])/);
    const tblPr = (/<w:tblPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:tblPr>/.exec(first === -1 ? tbXml : tbXml.slice(0, first)) || [])[1] || '';
    const cs = /<w:tblCellSpacing(?=[\s/>])([^>]*)\/?>/.exec(tblPr);
    return {
      jc: valOf(tblPr, 'jc'),
      cellSpacing: cs ? { w: (/\bw:w="([^"]*)"/.exec(cs[1]) || [])[1] || null, type: (/\bw:type="([^"]*)"/.exec(cs[1]) || [])[1] || null } : null,
      layout: valOf(tblPr, 'tblLayout', 'w:type'),
      rows: tb.children.filter(c => c.kind === 'tr').map(tr => ({
        // GH #466 U1-G8: the row's own w:trPr/w:cantSplit (the trPr before the row's first cell; an absent element is the default, false)
        cantSplit: (() => { const trXml = slice(tr); const firstTc = trXml.search(/<w:tc(?=[\s>])/); return onOff((/<w:trPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:trPr>/.exec(firstTc === -1 ? trXml : trXml.slice(0, firstTc)) || [])[1] || '', 'cantSplit'); })(),
        cells: tr.children.filter(c => c.kind === 'tc').map(tc => {
          const tcXml = slice(tc); const body = tcXml.search(/<w:p(?=[\s>])|<w:tbl(?=[\s>])/);
          const tcPr = (/<w:tcPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:tcPr>/.exec(body === -1 ? tcXml : tcXml.slice(0, body)) || [])[1] || '';
          const paras = storedParagraphs(tcXml);
          return { vAlign: valOf(tcPr, 'vAlign'), text: norm(paras.map(p => p.text).join(' ')), paras };
        }),
      })),
    };
  });
  return { tables };
}

module.exports = { storedTableProps, storedParagraphs, pPrOf };
