'use strict';

/**
 * GH #452 U1 (design: docs/GH452-U0-DOCX-TABLE-RENDER-GEOMETRY-DESIGN-20261124.md sections 3.1, 4): the PURE reader of the TABLE STRUCTURE of a saved DOCX -- the top-level tables of `word/document.xml` in body order, each row's cells (`gridSpan`, `vMerge`),
 * `tblHeader`, `cantSplit`, `trHeight` with `hRule="exact"` (GH #457 U1c: `exactHeight`), and the nested tables carried on the cell that holds them. NO process is spawned and nothing is read from disk or the network: a package buffer (or the xml text) comes in, plain objects go out.
 *
 * The identity space is `docx_read`'s `read_tables`: a table = its index among the TOP-LEVEL tables of the body; a cell = its XML position in its row (a `vMerge` continue cell keeps its position and is a cell of its row in the XML, not a grid cell in the render);
 * the holding cell of a nested table carries the nested tables (`nested`), and its pairing text is its own paragraphs plus the nested cells' texts (see `fullText`). An unbalanced / truncated document.xml is `null` -- never a partial read.
 * NOT read (a named limit, U0c section 3.10): a table inside a content control, a text box, a header or a footer part; `mc:AlternateContent`. Tracked changes are read as the XML carries them (inserted and deleted runs both appear in `w:t` / `w:delText`: only `w:t` is text).
 */

const { extractZipEntry } = require('../adapters/docx/core-xml.cjs');

const norm = s => String(s).normalize('NFC').replace(/[ ­]/g, ' ').replace(/\s+/g, ' ').trim();
const { unescapeXmlString: unescapeXml } = require('../shared/xml-entities.cjs');

/**
 * document.xml text -> [{ index, rows:[{ header, cantSplit, cells:[{ cell, gridCol, gridSpan, vMerge: null|'restart'|'continue', text, nested:[table...] }] }] }] | null
 * `text` is the cell's own paragraphs joined with one space (raw, not normalised: `norm` is the comparison form).
 */
/**
 * GH #457 U1d: the RUNS of a paragraph concatenate (a word split over runs -- a bold part of a word, a soft hyphen element between runs -- is ONE word, as the real DS render draws it); the PARAGRAPHS of a cell are joined with one space. A tab, a line break, the edge of a tracked change, a field character
 * and a footnote reference separate words (the same rule as docx-body-structure.cjs, GH #457 U1c).
 */
const SEPARATORS = new Set(['tab', 'br', 'ins', 'del', 'fldChar', 'fldSimple', 'footnoteReference']);
const flush = node => { if (node.cur) { node.parts.push(node.cur); node.cur = ''; } };
function readDocxTables(xml) {
  if (typeof xml !== 'string') return null;
  const re = /<(\/?)w:(tbl|tr|tc|t|gridSpan|vMerge|tblHeader|cantSplit|trHeight|p|tab|br|ins|del|fldChar|fldSimple|footnoteReference)\b([^>]*?)(\/?)>/g; let m;
  const root = { tables: [] }; const stack = [{ k: 'root', node: root }];
  const top = () => stack[stack.length - 1];
  const up = k => { for (let i = stack.length - 1; i >= 0; i -= 1) if (stack[i].k === k) return stack[i]; return null; };
  while ((m = re.exec(xml))) {
    const [, close, tag, attrs, self] = m;
    if (close) {
      if (tag === 'tbl') { if (stack.pop().k !== 'tbl') return null; } else if (tag === 'tr') { if (stack.pop().k !== 'tr') return null; } else if (tag === 'tc') { const c = stack.pop(); if (c.k !== 'tc') return null; flush(c.node); c.node.text = c.node.parts.join(' ').replace(/\s+/g, ' ').trim(); delete c.node.parts; delete c.node.cur; }
      else if (tag === 'p') { const tc = up('tc'); if (tc) flush(tc.node); } else if (SEPARATORS.has(tag)) { const tc = up('tc'); if (tc) tc.node.cur += ' '; }
      continue;
    }
    if (SEPARATORS.has(tag)) { const tc = up('tc'); if (tc) tc.node.cur += ' '; continue; }
    if (tag === 'p') continue;
    if (tag === 'tbl') { const node = { rows: [] }; const holder = top(); if (holder.k === 'tc') holder.node.nested.push(node); else if (holder.k === 'root') root.tables.push(node); else return null; stack.push({ k: 'tbl', node }); } else if (tag === 'tr') { const tb = top(); if (tb.k !== 'tbl') return null; const node = { header: false, cantSplit: false, cells: [] }; tb.node.rows.push(node); stack.push({ k: 'tr', node }); } else if (tag === 'tc') {
      const tr = top(); if (tr.k !== 'tr') return null; const node = { cell: tr.node.cells.length, gridSpan: 1, vMerge: null, parts: [], cur: '', nested: [] }; tr.node.cells.push(node); stack.push({ k: 'tc', node });
    } else if (tag === 'gridSpan') { const tc = up('tc'); const v = /w:val="(\d+)"/.exec(attrs); if (tc && v) tc.node.gridSpan = Number(v[1]); } else if (tag === 'vMerge') { const tc = up('tc'); const v = /w:val="(\w+)"/.exec(attrs); if (tc) tc.node.vMerge = v && v[1] === 'restart' ? 'restart' : 'continue'; } else if (tag === 'tblHeader') { const tr = up('tr'); if (tr && !/w:val="(?:0|false|off)"/.test(attrs)) tr.node.header = true; } else if (tag === 'trHeight') { const tr = up('tr'); if (tr && /w:hRule="exact"/.test(attrs)) tr.node.exactHeight = true; } else if (tag === 'cantSplit') { const tr = up('tr'); if (tr && !/w:val="(?:0|false|off)"/.test(attrs)) tr.node.cantSplit = true; } else if (tag === 't' && !self) {
      const tc = up('tc'); const end = xml.indexOf('</w:t>', m.index + m[0].length); if (tc && end >= 0) tc.node.cur += unescapeXml(xml.slice(m.index + m[0].length, end));
    }
  }
  if (stack.length !== 1) return null;
  const fix = t => { t.rows.forEach(r => { let gc = 0; r.cells.forEach(c => { c.gridCol = gc; gc += c.gridSpan; c.nested = c.nested.map(fix); }); }); return t; };
  return root.tables.map((t, i) => ({ index: i, ...fix(t) }));
}

/** a saved package (a Buffer) -> readDocxTables of its word/document.xml; null when the part is missing or unreadable */
function docxTablesOf(pkg) {
  const part = extractZipEntry(pkg, 'word/document.xml');
  return part ? readDocxTables(part.toString('utf8')) : null;
}

/** the text a holding cell has IN THE RENDER: its own paragraphs, then the words of every nested table (row-major) -- the `docx_read` `text` of a holding cell is the same. Normalised. */
const fullText = c => norm([c.text, ...c.nested.flatMap(n => n.rows.flatMap(r => r.cells.map(x => fullText(x))))].join(' '));
/** the cells a row has in the GRID: the vMerge continue cells are cells of the row in the XML only */
const gridCells = r => r.cells.filter(c => c.vMerge !== 'continue');
/** the number of leading tblHeader rows (a repeating header must START the table) */
const headerRowCount = t => { let n = 0; while (n < t.rows.length && t.rows[n].header) n += 1; return n; };

module.exports = { norm, readDocxTables, docxTablesOf, fullText, gridCells, headerRowCount };
