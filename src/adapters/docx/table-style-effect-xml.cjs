'use strict';

/**
 * GH #417 U3b: READ the EFFECTIVE (table-style-resolved) borders / shading / cell margins of every table and top-level cell -- a SEPARATE `effective` object next to the direct fields read_tables already
 * reports (`format`, `cellFormat`, ... stay byte for byte as they were). The derivation is the U3a technique probe's (test/live/docx-gh417-u3a-table-style-effect-technique-probe.live.cjs, LIVE:
 * MATCHES_KNOWN_SEED on a custom style, Table Grid single/4, default style 'Normal Table' margins 0/108/0/108), lifted into a product module. The public engine API exposes NO style-resolved value
 * (U3a LIVE: RAW_ONLY), so the source is the STORED package: word/styles.xml (basedOn chain, tblPr / tcPr, tblStylePr conditions) + the table's tblLook / direct tblPr + the cell's direct tcPr in
 * word/document.xml. Pure functions only (no I/O): the caller (read-tools.cjs) reads both parts from the stored package and hands them in.
 *
 * RULES: style chain = the basedOn chain, base first; per style the wholeTable layer, then the conditional layers in the ECMA-376 17.7.6 application order (wholeTable, band1Vert, band2Vert, band1Horz,
 * band2Horz, firstCol, lastCol, firstRow, lastRow, nwCell, neCell, swCell, seCell), applied by the table's tblLook and the cell position (banding counts from the first body row / column when the header
 * row / column is enabled; header / footer rows take no band). Per property the LAST applied layer wins; the table's DIRECT tblBorders / tblCellMar and the cell's DIRECT tcBorders / shd / tcMar win over
 * every style layer. A table with NO tblStyle, or one carrying the literal string "undefined" (the Api.CreateTable seed artefact, GH #417 U1), takes the styles.xml `w:default="1"` table style, named
 * `styleSource: "default-table-style"`; a stored tblStyle that names no table style in styles.xml is NOT guessed (the table reads effective null, reason `unknown-table-style:<id>`).
 *
 * FAIL-CLOSED like the other stored-package reads: the live tables and the stored top-level tables must RECONCILE (table-row-cell-props-xml.cjs reconcileTables: same counts + same cell texts);
 * otherwise (or without a styles.xml) every `effective` is null with the NAMED reason, never a guessed value.
 *
 * NAMED limits (also in the tool description and in the top-level `tableStyleEffectRead.limits`): border CONFLICT resolution between neighbouring cells (the heavier / winning edge) is NOT resolved; a
 * theme colour / fill is NOT resolved to rgb (the stored rgb is reported and `themeColor` names the theme slot beside it); a MERGED cell (gridSpan > 1 / vMerge) and a NESTED table's cells read effective
 * null (`merged-cell` / `nested-table`); an ABSENT tblLook is read as "no conditions" (an assumption -- Word's default for an absent tblLook is not measured); how the DS treats an `undefined` /
 * absent tblStyle is not measured (no render path), only the stored value and this derivation are reported.
 */

const { reconcileTables, UNRECONCILED } = require('./table-row-cell-props-xml.cjs');

const { unescapeXmlOrEmpty: unescapeXml } = require('../../shared/xml-entities.cjs');
const norm = s => String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
const EDGES = Object.freeze(['top', 'left', 'bottom', 'right']);
const ALL_EDGES = Object.freeze(['top', 'left', 'bottom', 'right', 'insideH', 'insideV']);
const COND_ORDER = Object.freeze(['wholeTable', 'band1Vert', 'band2Vert', 'band1Horz', 'band2Horz', 'firstCol', 'lastCol', 'firstRow', 'lastRow', 'nwCell', 'neCell', 'swCell', 'seCell']);
const MAX_CHAIN = 20;
const LIMITS = Object.freeze([
  'neighbour-cell border conflict (the winning edge) is not resolved',
  'a theme colour / fill is not resolved to rgb (themeColor names the slot beside the stored rgb)',
  'a merged cell and the cells of a nested table read effective null',
  'an absent tblLook is read as no conditions (assumption)',
  'the DS treatment of an undefined / absent tblStyle is not measured',
]);

const attrOf = (tag, name) => { const m = tag && new RegExp(`w:${name}="([^"]*)"`).exec(tag); return m ? m[1] : null; };
const numOf = (tag, name) => { const v = attrOf(tag, name); return v === null || v === '' || !Number.isFinite(Number(v)) ? null : Number(v); };
/** the first <w:name ...>...</w:name> or <w:name .../> element of `xml` ('' if none); `(?=[\s/>])` keeps tblPr from matching tblPrEx and top from topLeft... */
function elem(xml, name) {
  const m = new RegExp(`<w:${name}(?=[\\s/>])[^>]*?(?:/>|>[\\s\\S]*?</w:${name}>)`).exec(String(xml || ''));
  return m ? m[0] : '';
}
function borderEdges(body) {
  const out = {};
  for (const e of ALL_EDGES) {
    const alias = e === 'left' ? '(?:left|start)' : e === 'right' ? '(?:right|end)' : e;
    const m = new RegExp(`<w:${alias}(?=[\\s/>])[^>]*/?>`).exec(String(body || ''));
    out[e] = m ? { val: attrOf(m[0], 'val'), sz: numOf(m[0], 'sz'), color: (attrOf(m[0], 'color') || '').toLowerCase() || null, theme: attrOf(m[0], 'themeColor') } : null;
  }
  return out;
}
function marEdges(body) {
  const out = {};
  for (const e of EDGES) {
    const alias = e === 'left' ? '(?:left|start)' : e === 'right' ? '(?:right|end)' : e;
    const m = new RegExp(`<w:${alias}(?=[\\s/>])[^>]*/?>`).exec(String(body || ''));
    if (!m) { out[e] = null; continue; }
    const w = numOf(m[0], 'w'); const type = attrOf(m[0], 'type');
    out[e] = w === null ? null : (type === null || type === 'dxa' ? w : { type, w });
  }
  return out;
}
function shdOf(body) {
  const m = /<w:shd(?=[\s/>])[^>]*\/?>/.exec(String(body || ''));
  return m ? { val: attrOf(m[0], 'val'), fill: (attrOf(m[0], 'fill') || '').toLowerCase() || null, theme: attrOf(m[0], 'themeFill') } : null;
}
function layerOf(body) {
  const tblPr = elem(body, 'tblPr'); const tcPr = elem(body, 'tcPr');
  return { tblBorders: borderEdges(elem(tblPr, 'tblBorders')), tblCellMar: marEdges(elem(tblPr, 'tblCellMar')), tcBorders: borderEdges(elem(tcPr, 'tcBorders')), tcMar: marEdges(elem(tcPr, 'tcMar')), shd: shdOf(tcPr) };
}

/** word/styles.xml -> { styleId: { id, isDefault, name, basedOn, whole, cond: { type: layer } } } (TABLE styles only) */
function parseTableStyles(stylesXml) {
  const out = {};
  for (const m of String(stylesXml || '').matchAll(/<w:style(?=[\s>])[^>]*>[\s\S]*?<\/w:style>/g)) {
    const xml = m[0];
    const head = /<w:style(?=[\s>])[^>]*>/.exec(xml)[0];
    if (attrOf(head, 'type') !== 'table') continue;
    const id = attrOf(head, 'styleId');
    const cond = {};
    for (const c of xml.matchAll(/<w:tblStylePr(?=[\s>])[^>]*>[\s\S]*?<\/w:tblStylePr>/g)) {
      const ty = attrOf(/<w:tblStylePr(?=[\s>])[^>]*>/.exec(c[0])[0], 'type');
      if (COND_ORDER.includes(ty)) cond[ty] = layerOf(c[0]);
    }
    out[id] = { id, isDefault: attrOf(head, 'default') === '1', name: attrOf(elem(xml, 'name'), 'val'), basedOn: attrOf(elem(xml, 'basedOn'), 'val'), whole: layerOf(xml.replace(/<w:tblStylePr[\s\S]*?<\/w:tblStylePr>/g, '')), cond };
  }
  return out;
}
function styleChain(styles, id) {
  const chain = []; const seen = new Set();
  for (let cur = id, g = 0; cur && styles[cur] && !seen.has(cur) && g < MAX_CHAIN; g += 1) { seen.add(cur); chain.unshift(styles[cur]); cur = styles[cur].basedOn; }
  return chain;
}
const defaultTableStyleIds = styles => Object.values(styles).filter(s => s.isDefault).map(s => s.id);

function parseTblLook(tblPr) {
  const tag = (/<w:tblLook(?=[\s/>])[^>]*\/?>/.exec(String(tblPr || '')) || [''])[0];
  if (!tag) return null;
  const flag = n => { const v = attrOf(tag, n); return v === null ? null : v === '1' || v === 'true'; };
  const named = { firstRow: flag('firstRow'), lastRow: flag('lastRow'), firstColumn: flag('firstColumn'), lastColumn: flag('lastColumn'), noHBand: flag('noHBand'), noVBand: flag('noVBand') };
  if (Object.values(named).some(v => v !== null)) return Object.fromEntries(Object.entries(named).map(([k, v]) => [k, v === true]));
  const hex = attrOf(tag, 'val');
  if (hex === null || !/^[0-9a-fA-F]+$/.test(hex)) return null;
  const bits = parseInt(hex, 16);
  return { firstRow: !!(bits & 0x20), lastRow: !!(bits & 0x40), firstColumn: !!(bits & 0x80), lastColumn: !!(bits & 0x100), noHBand: !!(bits & 0x200), noVBand: !!(bits & 0x400) };
}

/**
 * The stored TOP-LEVEL tables, depth-aware, with the pieces the derivation needs: [{ tblStyle, look, directBorders, directMar, nGridCols,
 * rows: [{ cells: [{ text, hasNested, merged, gridCol, gridSpan, direct: { borders, shd, margins } }] }] }]. `rows[].cells[].text / hasNested` have the shape reconcileTables expects.
 */
function storedStyleTablesIn(documentXml) {
  const xml = String(documentXml || '');
  const tokens = [...xml.matchAll(/<w:tbl(?=[\s>])[^>]*>|<\/w:tbl>|<w:tr(?=[\s>])[^>]*>|<\/w:tr>|<w:tc(?=[\s>])[^>]*>|<\/w:tc>/g)].map(m => ({ t: m[0], at: m.index, end: m.index + m[0].length }));
  const tables = []; const stack = [];
  for (const k of tokens) {
    const open = /^<w:(tbl|tr|tc)\b/.exec(k.t);
    const close = /^<\/w:(tbl|tr|tc)>/.exec(k.t);
    if (open) {
      const node = { kind: open[1], contentStart: k.end, children: [], depth: stack.length };
      if (stack.length) stack[stack.length - 1].children.push(node);
      stack.push(node);
      if (open[1] === 'tbl' && node.depth === 0) tables.push(node);
    } else if (close && stack.length) { const node = stack.pop(); node.contentEnd = k.at; }
  }
  const slice = n => xml.slice(n.contentStart, n.contentEnd === undefined ? xml.length : n.contentEnd);
  const textOf = cellXml => unescapeXml([...cellXml.matchAll(/<w:p(?=[\s>])[^>]*>[\s\S]*?<\/w:p>/g)].map(p => [...p[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(t => t[1]).join('')).join(' '));
  return tables.map(tbl => {
    const tblXml = slice(tbl);
    const firstTr = tblXml.search(/<w:tr(?=[\s>])/);
    const tblPr = elem(firstTr === -1 ? tblXml : tblXml.slice(0, firstTr), 'tblPr');
    const styleTag = (/<w:tblStyle(?=[\s/>])[^>]*\/?>/.exec(tblPr) || [''])[0];
    let nGridCols = 0;
    const rows = tbl.children.filter(c => c.kind === 'tr').map(tr => {
      let col = 0;
      const cells = tr.children.filter(c => c.kind === 'tc').map(tc => {
        const tcXml = slice(tc);
        const body = tcXml.search(/<w:p(?=[\s>])|<w:tbl(?=[\s>])/);
        const tcPr = elem(body === -1 ? tcXml : tcXml.slice(0, body), 'tcPr');
        const span = numOf(elem(tcPr, 'gridSpan'), 'val') || 1;
        const vMerge = elem(tcPr, 'vMerge') !== '';
        const hasNested = tc.children.some(c => c.kind === 'tbl');
        const cell = { text: hasNested ? null : norm(textOf(tcXml)), hasNested, merged: span > 1 || vMerge, gridCol: col, gridSpan: span, direct: { borders: borderEdges(elem(tcPr, 'tcBorders')), shd: shdOf(tcPr), margins: marEdges(elem(tcPr, 'tcMar')) } };
        col += span;
        return cell;
      });
      nGridCols = Math.max(nGridCols, col);
      return { cells };
    });
    return { tblStyle: styleTag ? attrOf(styleTag, 'val') : null, look: parseTblLook(tblPr), directBorders: borderEdges(elem(tblPr, 'tblBorders')), directMar: marEdges(elem(tblPr, 'tblCellMar')), nGridCols, rows };
  });
}

/** which conditional layers apply to the cell at (r, gridCol) -- in COND_ORDER */
function appliedConditions(look, r, c, nRows, nCols) {
  if (!look) return ['wholeTable'];
  const hdr = look.firstRow && r === 0; const ftr = look.lastRow && r === nRows - 1;
  const fc = look.firstColumn && c === 0; const lc = look.lastColumn && c === nCols - 1;
  const set = new Set(['wholeTable']);
  if (!look.noHBand && !hdr && !ftr) set.add((r - (look.firstRow ? 1 : 0)) % 2 === 0 ? 'band1Horz' : 'band2Horz');
  if (!look.noVBand && !fc && !lc) set.add((c - (look.firstColumn ? 1 : 0)) % 2 === 0 ? 'band1Vert' : 'band2Vert');
  if (fc) set.add('firstCol'); if (lc) set.add('lastCol'); if (hdr) set.add('firstRow'); if (ftr) set.add('lastRow');
  if (look.firstRow && look.firstColumn && r === 0 && c === 0) set.add('nwCell');
  if (look.firstRow && look.lastColumn && r === 0 && c === nCols - 1) set.add('neCell');
  if (look.lastRow && look.firstColumn && r === nRows - 1 && c === 0) set.add('swCell');
  if (look.lastRow && look.lastColumn && r === nRows - 1 && c === nCols - 1) set.add('seCell');
  return COND_ORDER.filter(x => set.has(x));
}
const edgeKey = (e, r, cStart, cEnd, nRows, nCols) => (e === 'top' ? (r === 0 ? 'top' : 'insideH') : e === 'bottom' ? (r === nRows - 1 ? 'bottom' : 'insideH') : e === 'left' ? (cStart === 0 ? 'left' : 'insideV') : (cEnd === nCols ? 'right' : 'insideV'));

// ---- projection into the read_tables vocabulary (the SAME as cellFormat: borders { style, size, color '#RRGGBB' | 'auto' }, shading '#RRGGBB', margins twips) ----
const colorOut = c => (c === null ? null : c === 'auto' ? 'auto' : `#${String(c).toUpperCase()}`);
function borderOut(b) {
  if (b === null || b === undefined) return null;
  if (b.val === 'nil' || b.val === 'none') return { style: 'none' };
  return { style: b.val, size: b.sz, color: colorOut(b.color), ...(b.theme ? { themeColor: b.theme } : {}) };
}
function shadingOut(s) {
  if (s === null || s === undefined) return null;
  const fill = s.fill === null || s.fill === 'auto' ? null : `#${s.fill.toUpperCase()}`;
  if (s.val === 'clear' || s.val === null) return fill === null && !s.theme ? null : (s.theme ? { fill, themeColor: s.theme } : fill);
  return { pattern: s.val, fill, ...(s.theme ? { themeColor: s.theme } : {}) };
}

/** how the table's style resolves: { source, styleId, chain, storedTblStyle } | { unobservable } */
function resolveTableStyle(styles, tblStyle) {
  const stored = tblStyle;
  const defIds = defaultTableStyleIds(styles);
  if (stored === null || stored === 'undefined') {
    if (defIds.length !== 1) return { source: 'none', styleId: null, chain: [], storedTblStyle: stored, note: defIds.length === 0 ? 'no-default-table-style-in-styles-xml' : 'ambiguous-default-table-style' };
    return { source: 'default-table-style', styleId: defIds[0], chain: styleChain(styles, defIds[0]), storedTblStyle: stored };
  }
  if (!styles[stored]) return { unobservable: `unknown-table-style:${stored}` };
  return { source: 'table-style', styleId: stored, chain: styleChain(styles, stored), storedTblStyle: stored };
}

function effectiveCell(table, resolved, r, ci) {
  const nRows = table.rows.length; const cell = table.rows[r].cells[ci];
  if (cell.hasNested) return { effective: null, reason: 'nested-table' };
  if (cell.merged) return { effective: null, reason: 'merged-cell' };
  const c0 = cell.gridCol; const c1 = cell.gridCol + cell.gridSpan; const nCols = table.nGridCols;
  const applied = appliedConditions(table.look, r, c0, nRows, nCols);
  const layers = [];
  for (const st of resolved.chain) for (const ty of applied) { const l = ty === 'wholeTable' ? st.whole : st.cond[ty]; if (l) layers.push(l); }
  const borders = {}; const margins = {}; let shd = null;
  for (const e of EDGES) {
    const key = edgeKey(e, r, c0, c1, nRows, nCols);
    let v = null; let m = null;
    for (const l of layers) {
      if (l.tblBorders[key]) v = l.tblBorders[key]; if (l.tcBorders[e]) v = l.tcBorders[e]; if (l.tcBorders[key] && key !== e) v = l.tcBorders[key];
      if (l.tblCellMar[e] !== null) m = l.tblCellMar[e]; if (l.tcMar[e] !== null) m = l.tcMar[e];
    }
    const d = cell.direct.borders[e] || table.directBorders[key] || null; if (d) v = d;
    const dm = cell.direct.margins[e] !== null ? cell.direct.margins[e] : table.directMar[e]; if (dm !== null) m = dm;
    borders[e] = borderOut(v); margins[e] = m;
  }
  for (const l of layers) if (l.shd) shd = l.shd;
  if (cell.direct.shd) shd = cell.direct.shd;
  return { effective: Object.freeze({ borders: Object.freeze({ top: borders.top, right: borders.right, bottom: borders.bottom, left: borders.left }), shading: shadingOut(shd), margins: Object.freeze({ top: margins.top, right: margins.right, bottom: margins.bottom, left: margins.left }), appliedConditions: Object.freeze(applied) }), reason: null };
}

/**
 * Returns the live tables with `effective` (+ `effectiveReason` when null) per table and per top-level cell (new frozen objects; nested cells untouched), plus
 * { reconciled, reason, tableCount }. `documentXml` / `stylesXml` null -> every effective is null with the named reason.
 */
function attachTableStyleEffect(liveTables, documentXml, stylesXml, unavailableReason) {
  const live = Array.isArray(liveTables) ? liveTables : [];
  let stored = null; let styles = null; let reconciled = false; let reason = unavailableReason || 'stored-read-unavailable';
  if (typeof documentXml === 'string' && typeof stylesXml === 'string') {
    stored = storedStyleTablesIn(documentXml);
    const rec = reconcileTables(live, stored);
    reconciled = rec.ok; reason = rec.reason;
    if (reconciled) styles = parseTableStyles(stylesXml);
  } else if (typeof documentXml === 'string') reason = 'stored-read-unavailable: word/styles.xml missing or unreadable in the stored package';
  const blank = why => ({ effective: null, effectiveReason: why });
  const tables = live.map((t, ti) => {
    if (!reconciled) {
      const why = reason && /^live-document-differs/.test(reason) ? UNRECONCILED : reason;
      return Object.freeze({ ...t, ...blank(why), rows: Object.freeze((t.rows || []).map(row => Object.freeze(row.map(c => Object.freeze({ ...c, ...blank(why) }))))) });
    }
    const st = stored[ti]; const resolved = resolveTableStyle(styles, st.tblStyle);
    if (resolved.unobservable) return Object.freeze({ ...t, ...blank(resolved.unobservable), rows: Object.freeze((t.rows || []).map(row => Object.freeze(row.map(c => Object.freeze({ ...c, ...blank(resolved.unobservable) }))))) });
    const tableEffective = Object.freeze({ styleSource: resolved.source, styleId: resolved.styleId, storedTblStyle: resolved.storedTblStyle, chain: Object.freeze(resolved.chain.map(s => s.id)), tblLook: st.look, tblLookSource: st.look ? 'stored-tblLook' : 'absent-assumed-no-conditions', ...(resolved.note ? { note: resolved.note } : {}) });
    return Object.freeze({
      ...t, effective: tableEffective,
      rows: Object.freeze((t.rows || []).map((row, ri) => Object.freeze(row.map((c, ci) => { const e = effectiveCell(st, resolved, ri, ci); return Object.freeze({ ...c, effective: e.effective, ...(e.reason ? { effectiveReason: e.reason } : {}) }); })))),
    });
  });
  return { tables: Object.freeze(tables), reconciled, reason, tableCount: live.length };
}

module.exports = { attachTableStyleEffect, storedStyleTablesIn, parseTableStyles, styleChain, defaultTableStyleIds, resolveTableStyle, appliedConditions, parseTblLook, effectiveCell, LIMITS, COND_ORDER };
