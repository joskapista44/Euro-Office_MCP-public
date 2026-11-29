'use strict';

/**
 * GH #417 U2: READ the row and cell properties read_tables did not report -- per ROW `header` (w:tblHeader, the repeating header row) and `cantSplit` (w:cantSplit), per CELL `verticalAlign` (w:vAlign:
 * top | center | bottom) and `textDirection` (w:textDirection, the raw OOXML value). All four survive every released table write (GH #404/#405 LIVE) and had no reader.
 *
 * SOURCE: the STORED package (word/document.xml), the same pattern as noproof-xml.cjs / cross-reference-xml.cjs / comment-anchor-xml.cjs -- the live read gives the table GRID (rows, cells, text), the
 * stored XML gives these four properties. Pure functions only (no I/O): the caller (read-tools.cjs) reads word/document.xml from the stored package and hands it in.
 *
 * Fail-closed, like the other stored-package reads: a property is assigned ONLY when the live tables and the stored top-level tables RECONCILE -- the same table count, the same row count per table, the
 * same cell count per row, and (where the stored cell holds no nested table) the same normalised cell text at every position. Otherwise every row / cell carries the NAMED string
 * `UNOBSERVABLE:stored-package-unreconciled`, with the reason in the top-level `rowCellPropertiesRead` -- never a guessed `false` / `null` (which would read as "confirmed absent").
 * When reconciled, an ABSENT property is the confirmed default: header false, cantSplit false, verticalAlign null, textDirection null.
 *
 * NAMED limits: only TOP-LEVEL tables (a nested table's rows / cells carry no property fields); a vAlign other than top / center / bottom (OOXML also has `both`) reads as
 * `UNOBSERVABLE:unsupported-valign:<value>`, never mapped to a neighbour; the live engine's own getters (ApiTableRow / ApiTableCell) were NOT probed -- the stored package is the source.
 */

const { unescapeXmlOrEmpty: unescapeXml } = require('../../shared/xml-entities.cjs');
const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const UNRECONCILED = 'UNOBSERVABLE:stored-package-unreconciled';
const VALIGN = Object.freeze(['top', 'center', 'bottom']);

/** an on/off OOXML property element (w:tblHeader, w:cantSplit): present without val or with a true value -> true; val 0 / false / off -> false; absent -> false */
function onOff(propsXml, tag) {
  const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(propsXml || '');
  if (!m) return false;
  const v = /\bw:val="([^"]*)"/.exec(m[1]);
  return !(v && /^(0|false|off)$/i.test(v[1]));
}
const valOf = (propsXml, tag) => { const m = new RegExp(`<w:${tag}(?=[\\s/>])([^>]*)/?>`).exec(propsXml || ''); if (!m) return null; const v = /\bw:val="([^"]*)"/.exec(m[1]); return v ? v[1] : null; };

/**
 * The stored TOP-LEVEL tables, depth-aware (a nested table / row / cell never leaks into its parent's lists): [{ rows: [{ header, cantSplit, cells: [{ verticalAlign, textDirection, text, hasNested }] }] }].
 * Properties come from the row's own <w:trPr> (before its first cell) and the cell's own <w:tcPr> (before its first paragraph / nested table).
 */
function storedTablesIn(documentXml) {
  const xml = String(documentXml || '');
  const tokens = [...xml.matchAll(/<w:tbl(?=[\s>])[^>]*>|<\/w:tbl>|<w:tr(?=[\s>])[^>]*>|<\/w:tr>|<w:tc(?=[\s>])[^>]*>|<\/w:tc>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const tables = [];
  const stack = [];
  for (const k of tokens) {
    const open = /^<w:(tbl|tr|tc)\b/.exec(k.t);
    const close = /^<\/w:(tbl|tr|tc)>/.exec(k.t);
    if (open) {
      const node = { kind: open[1], start: k.at, contentStart: k.end, children: [], depth: stack.length };
      if (stack.length) stack[stack.length - 1].children.push(node);
      stack.push(node);
      if (open[1] === 'tbl' && node.depth === 0) tables.push(node);
    } else if (close && stack.length) {
      const node = stack.pop();
      node.contentEnd = k.at; node.end = k.end;
    }
  }
  const slice = n => xml.slice(n.contentStart, n.contentEnd === undefined ? xml.length : n.contentEnd);
  const textOf = cellXml => unescapeXml([...cellXml.matchAll(/<w:p(?=[\s>])[^>]*>[\s\S]*?<\/w:p>/g)].map(p => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(t => t[1]).join('')).join(' '));
  return tables.map(tbl => ({
    rows: tbl.children.filter(c => c.kind === 'tr').map(tr => {
      const trXml = slice(tr);
      const firstTc = trXml.search(/<w:tc(?=[\s>])/);
      const trPr = (/<w:trPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:trPr>/.exec(firstTc === -1 ? trXml : trXml.slice(0, firstTc)) || [])[1] || '';
      return {
        header: onOff(trPr, 'tblHeader'), cantSplit: onOff(trPr, 'cantSplit'),
        cells: tr.children.filter(c => c.kind === 'tc').map(tc => {
          const tcXml = slice(tc);
          const body = tcXml.search(/<w:p(?=[\s>])|<w:tbl(?=[\s>])/);
          const tcPr = (/<w:tcPr(?=[\s>])[^>]*>([\s\S]*?)<\/w:tcPr>/.exec(body === -1 ? tcXml : tcXml.slice(0, body)) || [])[1] || '';
          const hasNested = tc.children.some(c => c.kind === 'tbl');
          return { verticalAlign: valOf(tcPr, 'vAlign'), textDirection: valOf(tcPr, 'textDirection'), text: hasNested ? null : norm(textOf(tcXml)), hasNested };
        }),
      };
    }),
  }));
}

/** the live tables ({ rows: [[cell]] }, cell.text normalised) against the stored ones: { ok, reason } */
function reconcileTables(liveTables, storedTables) {
  const live = Array.isArray(liveTables) ? liveTables : [];
  if (live.length !== storedTables.length) return { ok: false, reason: `live-document-differs-from-stored-package: table-count live=${live.length} stored=${storedTables.length}` };
  for (let ti = 0; ti < live.length; ti += 1) {
    const lr = live[ti].rows || []; const sr = storedTables[ti].rows;
    if (lr.length !== sr.length) return { ok: false, reason: `live-document-differs-from-stored-package: row-count table=${ti} live=${lr.length} stored=${sr.length}` };
    for (let ri = 0; ri < lr.length; ri += 1) {
      if (lr[ri].length !== sr[ri].cells.length) return { ok: false, reason: `live-document-differs-from-stored-package: cell-count table=${ti} row=${ri} live=${lr[ri].length} stored=${sr[ri].cells.length}` };
      for (let ci = 0; ci < lr[ri].length; ci += 1) {
        const sc = sr[ri].cells[ci];
        if (!sc.hasNested && norm(lr[ri][ci].text) !== sc.text) return { ok: false, reason: `live-document-differs-from-stored-package: cell-text table=${ti} row=${ri} cell=${ci} live=${JSON.stringify(norm(lr[ri][ci].text).slice(0, 30))} stored=${JSON.stringify(String(sc.text).slice(0, 30))}` };
      }
    }
  }
  return { ok: true, reason: null };
}

const valignOf = raw => (raw === null ? null : VALIGN.includes(raw) ? raw : `UNOBSERVABLE:unsupported-valign:${raw}`);

/**
 * Returns the tables with `rowProperties: [{ header, cantSplit }]` per table and `verticalAlign` / `textDirection` per top-level cell (new frozen objects; nested cells untouched), plus
 * { reconciled, reason, tableCount }. `documentXml` null / unreadable -> every property is the UNRECONCILED string with `unavailableReason`.
 */
function attachRowCellProperties(liveTables, documentXml, unavailableReason) {
  const live = Array.isArray(liveTables) ? liveTables : [];
  let stored = null; let reconciled = false; let reason = unavailableReason || 'stored-read-unavailable';
  if (typeof documentXml === 'string') { stored = storedTablesIn(documentXml); const rec = reconcileTables(live, stored); reconciled = rec.ok; reason = rec.reason; }
  const tables = live.map((t, ti) => Object.freeze({
    ...t,
    rowProperties: Object.freeze((t.rows || []).map((row, ri) => Object.freeze(reconciled ? { header: stored[ti].rows[ri].header, cantSplit: stored[ti].rows[ri].cantSplit } : { header: UNRECONCILED, cantSplit: UNRECONCILED }))),
    rows: Object.freeze((t.rows || []).map((row, ri) => Object.freeze(row.map((c, ci) => Object.freeze({
      ...c,
      verticalAlign: reconciled ? valignOf(stored[ti].rows[ri].cells[ci].verticalAlign) : UNRECONCILED,
      textDirection: reconciled ? stored[ti].rows[ri].cells[ci].textDirection : UNRECONCILED,
    }))))),
  }));
  return { tables: Object.freeze(tables), reconciled, reason, tableCount: live.length };
}

module.exports = { storedTablesIn, reconcileTables, attachRowCellProperties, UNRECONCILED, VALIGN };
