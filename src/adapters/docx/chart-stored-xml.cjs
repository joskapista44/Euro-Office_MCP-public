'use strict';

/**
 * GH #454 U2: pure helpers over the STORED word/charts/chartN.xml (and the embedded workbook word/embeddings/*.xlsx) of every native DOCX chart -- the plot type detail, the axes, every series' fill / line /
 * marker / data labels / workbook references, the legend, the title, and whether the embedded workbook still agrees with each series' cache. The engine does NOT carry all of it (GH #454 U1 LIVE: the
 * ToJSON has no axis title, reports null for a stored axis max / min, and disagrees with the stored data-label flags -- the engine reads the chart-type element's own c:dLbls while a series' own c:dLbls
 * overrides it), so the STORED package is the authority. Pure (no I/O): the package fetch happens in the server layer (read-tools.cjs), exactly like textbox-stored-xml.cjs.
 *
 * NEVER A GUESS: every field is null when it is not stored (no default is invented); a chart part / workbook that cannot be read is one NAMED gap on that chart. The stored chart list is joined to the live
 * read_charts rows by POSITION and the join is RECONCILED (count, series count, series names, categories, readable title) -- on any disagreement every row gets the same ONE named gap, never a partial join.
 *
 * DATA LABELS carry BOTH levels and the effective one: `group` = the chart-type element's own c:dLbls (what the engine's public getter reads), `series` = the series' own c:dLbls, and the top-level flags =
 * the EFFECTIVE value with the OOXML precedence (a series' own c:dLbls overrides the group's); `source` names which level decided ('series' | 'group' | 'none').
 */

const { readZipEntries } = require('./linked-image-restore.cjs');
const { swallowSpans } = require('./textbox-stored-xml.cjs');

const { decodeXmlEntitiesAndCharRefs: decode } = require('../../shared/xml-entities.cjs');
const attrsOf = s => { const o = {}; for (const m of String(s || '').matchAll(/([A-Za-z:]+)="([^"]*)"/g)) o[m[1]] = decode(m[2]); return o; };
const numOrNull = v => (v === null || v === undefined || v === '' || !/^-?\d+(\.\d+)?([eE]-?\d+)?$/.test(String(v).trim()) ? null : Number(v));
/** the first self-closed or open `<tag ...>` start tag's attributes, or null when the element is absent */
const startTag = (xml, tag) => { const m = String(xml || '').match(new RegExp(`<${tag}\\b([^>]*?)\\/?>`)); return m ? attrsOf(m[1]) : null; };
const attrOf = (xml, tag, attr) => { const a = startTag(xml, tag); return a && a[attr] !== undefined ? a[attr] : null; };
/** a CT_Boolean element: absent -> null; present with no val -> true (the schema default); '1' / 'true' -> true; '0' / 'false' -> false; anything else -> null */
const boolEl = (xml, tag) => { const a = startTag(xml, tag); if (!a) return null; if (a.val === undefined) return true; if (a.val === '1' || a.val === 'true') return true; if (a.val === '0' || a.val === 'false') return false; return null; };
/** xml with every <tag ...>...</tag> block (and self-closed <tag/>) of the given tags removed, so a LEVEL-specific match is not fooled by a nested block */
const stripBlocks = (xml, tags) => tags.reduce((acc, t) => acc.replace(new RegExp(`<${t}\\b[^>]*?\\/>|<${t}\\b[\\s\\S]*?<\\/${t}>`, 'g'), ''), String(xml || ''));
const textsOf = xml => (String(xml || '').match(/<a:t>([^<]*)<\/a:t>/g) || []).map(t => decode(t.replace(/<\/?a:t>/g, '')));
const blockOf = (xml, tag) => (String(xml || '').match(new RegExp(`<${tag}\\b[^>]*?\\/>|<${tag}\\b[\\s\\S]*?<\\/${tag}>`)) || [''])[0];
/** a c:strCache / c:numCache block -> the points in idx order; a missing idx stays null (never shifted) */
function cacheOf(block) {
  const b = String(block || '');
  const pts = (b.match(/<c:pt\b[^>]*>[\s\S]*?<\/c:pt>/g) || []).map(p => ({ idx: Number(attrOf(p, 'c:pt', 'idx')), v: decode(((p.match(/<c:v>([\s\S]*?)<\/c:v>/) || [])[1]) || '') }));
  const n = numOrNull(attrOf(b, 'c:ptCount', 'val'));
  const out = new Array(n === null ? pts.length : n).fill(null);
  for (const p of pts) if (Number.isInteger(p.idx) && p.idx >= 0 && p.idx < out.length) out[p.idx] = p.v;
  return out;
}

/** a colour-bearing fragment -> 'RRGGBB' | 'scheme:<name>' | 'sys:<name>' | 'preset:<name>' | null */
function colorOf(frag) {
  const f = String(frag || '');
  const rgb = attrOf(f, 'a:srgbClr', 'val'); if (rgb !== null) return rgb.toUpperCase();
  const sch = attrOf(f, 'a:schemeClr', 'val'); if (sch !== null) return `scheme:${sch}`;
  const sys = attrOf(f, 'a:sysClr', 'val'); if (sys !== null) return `sys:${sys}`;
  const pre = attrOf(f, 'a:prstClr', 'val'); if (pre !== null) return `preset:${pre}`;
  return null;
}
/** the fill that is a DIRECT child of an spPr (the a:ln block's own fill is not it) -> { kind: solid | none | gradient | pattern | picture, color } | null when no fill element is stored */
function fillOf(spPr) {
  const own = stripBlocks(spPr, ['a:ln']);
  const sf = own.match(/<a:solidFill>([\s\S]*?)<\/a:solidFill>|<a:solidFill\s*\/>/); if (sf) return { kind: 'solid', color: colorOf(sf[1] || '') };
  if (/<a:noFill\b/.test(own)) return { kind: 'none', color: null };
  const gf = own.match(/<a:gradFill\b[\s\S]*?<\/a:gradFill>/); if (gf) return { kind: 'gradient', color: colorOf(gf[0]) };
  if (/<a:pattFill\b/.test(own)) return { kind: 'pattern', color: null };
  if (/<a:blipFill\b/.test(own)) return { kind: 'picture', color: null };
  return null;
}
/** the a:ln of an spPr -> { widthEmu, dash, fill } | null when no a:ln is stored */
function lineOf(spPr) {
  const m = String(spPr || '').match(/<a:ln\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:ln>)/); if (!m) return null;
  return { widthEmu: numOrNull(attrsOf(m[1]).w), dash: attrOf(m[2] || '', 'a:prstDash', 'val'), fill: fillOf(m[2] || '') };
}
const spPrOf = xml => blockOf(xml, 'c:spPr');

/**
 * a c:dLbls block -> the flags of THAT level + its per-point c:dLbl overrides, or null when the block is absent.
 * GH #453 U2 (a defect the GH #453 U1 LIVE run exposed in the GH #454 reader): the level's own flags are read from the block WITHOUT its c:dLbl children -- a c:dLbl (one point's label, which the engine writes FIRST inside
 * the series' c:dLbls) carries its own showVal / delete, and the old whole-block read took the first of them as the series' own, so one labelled point made the whole series read as labelled. `points` lists every c:dLbl.
 */
function dataLabelsOf(block) {
  if (!block) return null;
  const level = stripBlocks(block, ['c:dLbl']);
  const nf = startTag(level, 'c:numFmt');
  const points = (String(block).match(/<c:dLbl\b[\s\S]*?<\/c:dLbl>/g) || []).map(p => ({ idx: numOrNull(attrOf(p, 'c:idx', 'val')), showVal: boolEl(p, 'c:showVal'), showCatName: boolEl(p, 'c:showCatName'), showSerName: boolEl(p, 'c:showSerName'), showPercent: boolEl(p, 'c:showPercent'), deleted: boolEl(p, 'c:delete') }));
  return {
    showVal: boolEl(level, 'c:showVal'), showCatName: boolEl(level, 'c:showCatName'), showSerName: boolEl(level, 'c:showSerName'), showPercent: boolEl(level, 'c:showPercent'), showLegendKey: boolEl(level, 'c:showLegendKey'),
    position: attrOf(level, 'c:dLblPos', 'val'), numFmt: nf ? { formatCode: nf.formatCode === undefined ? null : nf.formatCode, sourceLinked: nf.sourceLinked === undefined ? null : (nf.sourceLinked === '1' || nf.sourceLinked === 'true') } : null,
    deleted: boolEl(level, 'c:delete'), points,
  };
}
const effectiveLabels = (own, group) => {
  const src = own ? 'series' : (group ? 'group' : 'none'); const lv = own || group;
  if (!lv) return { showVal: null, showCatName: null, showSerName: null, showPercent: null, source: 'none', series: null, group: null, points: [] };
  return { showVal: lv.deleted === true ? false : lv.showVal, showCatName: lv.deleted === true ? false : lv.showCatName, showSerName: lv.deleted === true ? false : lv.showSerName, showPercent: lv.deleted === true ? false : lv.showPercent, position: lv.position, numFmt: lv.numFmt, source: src, series: own, group, points: own ? own.points : [] };
};

const TYPE_TAG = /<c:(bar|bar3D|line|line3D|area|area3D|pie|pie3D|doughnut|scatter|radar|bubble|stock|surface|surface3D|ofPie)Chart>/g;
const TYPE_BLOCK = /<c:(?:bar|bar3D|line|line3D|area|area3D|pie|pie3D|doughnut|scatter|radar|bubble|stock|surface|surface3D|ofPie)Chart>[\s\S]*?<\/c:(?:bar|bar3D|line|line3D|area|area3D|pie|pie3D|doughnut|scatter|radar|bubble|stock|surface|surface3D|ofPie)Chart>/g;
const AXIS_KIND = Object.freeze({ valAx: 'val', catAx: 'cat', dateAx: 'date', serAx: 'ser' });

/** word/charts/chartN.xml text -> the stored chart facts (no workbook yet): { plot, axes, series, legend, title }; a parser of the chart part only. Every field null / [] when not stored. */
function storedChartFacts(xml) {
  const x = String(xml || '');
  const plotArea = blockOf(x, 'c:plotArea');
  const typeTags = [...plotArea.matchAll(TYPE_TAG)].map(m => m[1]);
  const typeBlocks = plotArea.match(TYPE_BLOCK) || [];
  const first = typeBlocks[0] || '';
  const level = stripBlocks(first, ['c:ser', 'c:dLbls']);
  const groupLabels = dataLabelsOf(blockOf(stripBlocks(first, ['c:ser']), 'c:dLbls'));
  const series = [];
  for (const tb of typeBlocks) {
    const tbGroup = dataLabelsOf(blockOf(stripBlocks(tb, ['c:ser']), 'c:dLbls'));
    for (const s of (tb.match(/<c:ser>[\s\S]*?<\/c:ser>/g) || [])) {
      const own = stripBlocks(s, ['c:marker', 'c:dLbls', 'c:dPt', 'c:tx', 'c:cat', 'c:val', 'c:xVal', 'c:yVal', 'c:bubbleSize', 'c:trendline', 'c:errBars']);
      const spPr = spPrOf(own); const mk = blockOf(s, 'c:marker'); const tx = blockOf(s, 'c:tx'); const cat = blockOf(s, 'c:cat') || blockOf(s, 'c:xVal'); const val = blockOf(s, 'c:val') || blockOf(s, 'c:yVal');
      const f = b => { const m = String(b).match(/<c:f>([\s\S]*?)<\/c:f>/); return m ? decode(m[1]) : null; };
      const nm = cacheOf(tx);
      series.push({
        idx: numOrNull(attrOf(s, 'c:idx', 'val')), order: numOrNull(attrOf(s, 'c:order', 'val')), name: nm.length ? nm[0] : null,
        fill: fillOf(spPr), line: lineOf(spPr),
        marker: mk ? { symbol: attrOf(mk, 'c:symbol', 'val'), size: numOrNull(attrOf(mk, 'c:size', 'val')), fill: fillOf(spPrOf(mk)), line: lineOf(spPrOf(mk)) } : null,
        dataLabels: effectiveLabels(dataLabelsOf(blockOf(s, 'c:dLbls')), tbGroup), dataPointCount: (s.match(/<c:dPt>/g) || []).length, pointCount: cacheOf(val).length,
        ref: { name: f(tx), cat: f(cat), val: f(val) }, categories: cacheOf(cat), values: cacheOf(val).map(v => (v === null ? null : numOrNull(v))),
      });
    }
  }
  const axes = (plotArea.match(/<c:(valAx|catAx|dateAx|serAx)>[\s\S]*?<\/c:\1>/g) || []).map(a => {
    const kind = AXIS_KIND[(a.match(/^<c:(\w+)>/) || [])[1]] || null; const scaling = blockOf(a, 'c:scaling'); const title = blockOf(a, 'c:title'); const nf = startTag(a, 'c:numFmt');
    return {
      id: attrOf(a, 'c:axId', 'val'), kind, position: attrOf(a, 'c:axPos', 'val'), title: title ? textsOf(title).join('') : null,
      min: numOrNull(attrOf(scaling, 'c:min', 'val')), max: numOrNull(attrOf(scaling, 'c:max', 'val')), majorUnit: numOrNull(attrOf(a, 'c:majorUnit', 'val')), minorUnit: numOrNull(attrOf(a, 'c:minorUnit', 'val')),
      orientation: attrOf(scaling, 'c:orientation', 'val'), numFmt: nf && nf.formatCode !== undefined ? nf.formatCode : null, numFmtSourceLinked: nf && nf.sourceLinked !== undefined ? (nf.sourceLinked === '1' || nf.sourceLinked === 'true') : null,
      majorGridlines: /<c:majorGridlines\b/.test(a), minorGridlines: /<c:minorGridlines\b/.test(a), deleted: boolEl(a, 'c:delete'), tickLabelPosition: attrOf(a, 'c:tickLblPos', 'val'),
    };
  });
  const legend = blockOf(x, 'c:legend'); const chartTitle = blockOf(x.replace(plotArea, ''), 'c:title');
  return {
    plot: { type: typeTags[0] || null, types: typeTags, barDir: attrOf(level, 'c:barDir', 'val'), grouping: attrOf(level, 'c:grouping', 'val'), gapWidth: numOrNull(attrOf(level, 'c:gapWidth', 'val')), overlap: numOrNull(attrOf(level, 'c:overlap', 'val')), varyColors: boolEl(level, 'c:varyColors'), showMarker: boolEl(level, 'c:marker'), groupDataLabels: groupLabels },
    axes, series, legend: legend ? { position: attrOf(legend, 'c:legendPos', 'val'), overlay: boolEl(legend, 'c:overlay') } : null,
    title: chartTitle ? { text: textsOf(chartTitle).join('') } : null, autoTitleDeleted: boolEl(x, 'c:autoTitleDeleted'),
    externalDataRid: attrOf(x, 'c:externalData', 'r:id'), hasExternalData: /<c:externalData\b/.test(x),
  };
}

/** a cell ref "B2" / "$B$2" -> { col, row } */
const refOf = s => { const m = String(s).replace(/\$/g, '').match(/^([A-Z]+)(\d+)$/); if (!m) return null; let col = 0; for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64); return { col, row: Number(m[2]) }; };
const colName = c => { let s = ''; for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
/** "Sheet1!$B$2:$B$5" -> { sheet, cells: [...] } in row-major order; null when it is not one plain rectangular reference */
function cellsOfFormula(f) {
  const m = String(f || '').match(/^'?([^'!]+)'?!(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?$/); if (!m) return null;
  const a = refOf(m[2]); const b = m[3] ? refOf(m[3]) : a; if (!a || !b) return null;
  const cells = []; for (let r = Math.min(a.row, b.row); r <= Math.max(a.row, b.row); r += 1) for (let c = Math.min(a.col, b.col); c <= Math.max(a.col, b.col); c += 1) cells.push(`${colName(c)}${r}`);
  return { sheet: m[1], cells };
}

/** the nested workbook's entries (Map name -> Buffer) -> { ok, sheetNames, sheets: { name: { ref: value } } } -- shared strings resolved; a cell with no value is absent */
function workbookFacts(entries) {
  const txt = n => (entries && entries.get(n) ? entries.get(n).toString('utf8') : null);
  const wb = txt('xl/workbook.xml'); if (wb === null) return { ok: false, reason: 'workbook-part-has-no-xl/workbook.xml' };
  const rels = txt('xl/_rels/workbook.xml.rels') || '';
  const sst = (txt('xl/sharedStrings.xml') || '').match(/<si>[\s\S]*?<\/si>/g) || [];
  const strings = sst.map(si => decode((si.match(/<t\b[^>]*>[\s\S]*?<\/t>/g) || []).map(t => t.replace(/<[^>]+>/g, '')).join('')));
  const sheets = {}; const sheetNames = [];
  for (const m of wb.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
    const a = attrsOf(m[1]); const rel = (rels.match(new RegExp(`<Relationship\\b[^>]*Id="${a['r:id']}"[^>]*>`)) || [''])[0]; const target = attrsOf(rel).Target;
    const path = target ? `xl/${String(target).replace(/^\/?(xl\/)?/, '')}` : null; const sx = path ? txt(path) : null; sheetNames.push(a.name);
    const cells = {};
    if (sx !== null) for (const c of sx.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const ca = attrsOf(c[1]); const v = (c[2] || '').match(/<v>([\s\S]*?)<\/v>/); const is = (c[2] || '').match(/<is>[\s\S]*?<t\b[^>]*>([\s\S]*?)<\/t>/);
      if (ca.t === 's' && v) cells[ca.r] = strings[Number(v[1])]; else if (ca.t === 'inlineStr' && is) cells[ca.r] = decode(is[1]); else if (v) cells[ca.r] = ca.t === 'str' || ca.t === 'b' || ca.t === 'e' ? decode(v[1]) : numOrNull(v[1]);
    }
    sheets[a.name] = cells;
  }
  return { ok: true, sheetNames, sheets };
}

/** one formula's workbook cells vs the cache -> { status: MATCH | MISMATCH | NOT-RESOLVABLE | NO-FORMULA, ... } (never throws) */
function compareRef(formula, cache, asNumber, wb) {
  if (!formula) return { status: 'NO-FORMULA' };
  const ref = cellsOfFormula(formula); if (!ref) return { status: 'NOT-RESOLVABLE', reason: 'formula-not-a-plain-range' };
  if (!wb || wb.ok !== true) return { status: 'NOT-RESOLVABLE', reason: (wb && wb.reason) || 'workbook-unreadable' };
  if (!wb.sheets[ref.sheet]) return { status: 'NOT-RESOLVABLE', reason: 'no-such-sheet' };
  const cells = ref.cells.map(c => { const v = wb.sheets[ref.sheet][c]; return v === undefined ? null : (asNumber ? numOrNull(v) : String(v)); });
  const norm = a => JSON.stringify(a.map(v => (v === null ? null : (asNumber ? Number(v) : String(v)))));
  return { status: norm(cells) === norm(cache) ? 'MATCH' : 'MISMATCH' };
}
const aggregate = parts => (parts.some(p => p.status === 'MISMATCH') ? 'MISMATCH' : (parts.some(p => p.status === 'NOT-RESOLVABLE') ? 'NOT-RESOLVABLE' : (parts.every(p => p.status === 'MATCH' || p.status === 'NO-FORMULA') && parts.some(p => p.status === 'MATCH') ? 'MATCH' : 'NOT-RESOLVABLE')));

/** the chart parts of word/document.xml IN BODY ORDER, resolved through the document rels -> ['word/charts/chart1.xml' | null, ...] */
function chartPartsInOrder(documentXml, relsXml) {
  const ids = (String(documentXml || '').match(/<c:chart\b[^>]*r:id="[^"]*"/g) || []).map(t => (t.match(/r:id="([^"]*)"/) || [])[1]);
  return ids.map(id => { const rel = (String(relsXml || '').match(new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`)) || [''])[0]; const t = attrsOf(rel).Target; return t ? `word/${String(t).replace(/^\/?(word\/)?/, '')}` : null; });
}

/**
 * GH #453 "B" (a LIVE finding): `{afterParagraph, ordinal}` -> the 0-based
 * document-order chart index -- the SAME index `storedChartFormats.charts[i]` and the LIVE
 * `chainFinderSource('chart')` walk both use, re-derived here on RAW `document.xml` alone (no
 * live session), the SAME chain-walk algorithm storedTextboxAutofitByAnchor (textbox-stored-
 * xml.cjs) already uses for shapes: the anchor paragraph's text must be UNIQUE in the body (never
 * guessed when ambiguous), then `ordinal` (1-based) counts the CONSECUTIVE empty-text paragraphs
 * immediately after it, each required to carry EXACTLY ONE `<c:chart>`-bearing drawing -- a chain
 * that breaks (wrong text, no chart, more than one chart) returns null, never a guess. The 0-based
 * index itself is a RUNNING COUNT of every `<c:chart>` occurrence strictly BEFORE the resolved
 * paragraph, over the WHOLE document (matching chartPartsInOrder's own whole-document scan
 * order, not just paragraphs after the anchor). Pure (no I/O).
 *
 * FIXED (a follow-up question on a sibling LIVE acceptance run): the SAME nested-`<w:p>` blind spot
 * storedTextboxAutofitByAnchor had -- a text box's OWN internal content (wps:txbx >
 * w:txbxContent > w:p) is a NESTED paragraph inside a drawing, and the naive non-greedy
 * `<w:p>...<\/w:p>` split either truncated at that nested closing tag (silently DROPPING any
 * `<c:chart>` reference sitting in the discarded remainder of the outer paragraph -- a chart the
 * WHOLE-DOCUMENT `chartPartsInOrder` scan still counts, so the running total under-counted and
 * the returned index pointed at the WRONG chart part) or promoted the box's own inner paragraphs
 * into spurious extra top-level rows. Every top-level `<mc:AlternateContent>`/`<w:drawing>` span
 * is now swallowed as an opaque placeholder BEFORE the paragraph split (swallowSpans(),
 * textbox-stored-xml.cjs), the SAME fix applied there.
 */
function storedChartIndexByAnchor(documentXml, anchorText, ordinal) {
  const spans = [];
  let flattened = swallowSpans(String(documentXml || ''), 'mc:AlternateContent', 'SPAN', spans);
  flattened = swallowSpans(flattened, 'w:drawing', 'SPAN', spans);
  const paras = flattened.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) || [];
  const rows = paras.map(p => {
    const text = (p.match(/<w:t\b[^>]*>([^<]*)<\/w:t>/g) || []).map(t => t.replace(/<\/?w:t[^>]*>/g, '')).join('');
    const charts = (p.match(/\u0000SPAN(\d+)\u0000/g) || [])
      .map(tok => spans[Number(tok.replace(/\u0000/g, '').slice('SPAN'.length))])
      .filter(d => /<c:chart\b/.test(d));
    return { text: decode(text), chartCount: charts.length };
  });
  let anchorIndex = -1;
  for (let i = 0; i < rows.length; i += 1) {
    if (rows[i].text !== anchorText) continue;
    if (anchorIndex >= 0) return null; // ambiguous anchor -- never guessed
    anchorIndex = i;
  }
  if (anchorIndex < 0) return null;
  let idx = -1;
  for (let slot = 1; slot <= ordinal; slot += 1) {
    const row = rows[anchorIndex + slot];
    if (!row || row.text !== '' || row.chartCount !== 1) return null;
    idx = anchorIndex + slot;
  }
  if (idx < 0) return null;
  let chartIndex = 0;
  for (let i = 0; i < idx; i += 1) chartIndex += rows[i].chartCount;
  return chartIndex;
}

/** the format object of ONE chart (the facts + its workbook agreement), or a NAMED gap string when its part / workbook could not be read */
function chartFormatOf(part, all) {
  if (!part) return 'UNOBSERVABLE:chart-format-chart-part-unresolved';
  const buf = all.get(part); if (!buf) return `UNOBSERVABLE:chart-format-chart-part-missing:${part}`;
  const f = storedChartFacts(buf.toString('utf8'));
  let workbook = null;
  if (f.hasExternalData) {
    const relsName = part.replace('word/charts/', 'word/charts/_rels/') + '.rels'; const rels = all.get(relsName) ? all.get(relsName).toString('utf8') : null;
    const target = rels && f.externalDataRid ? attrsOf((rels.match(new RegExp(`<Relationship\\b[^>]*Id="${f.externalDataRid}"[^>]*>`)) || [''])[0]).Target : null;
    const wbName = target ? `word/${String(target).replace(/^\.\.\//, '').replace(/^\/?(word\/)?/, '')}` : null;
    let wbFacts = null; let reason = null;
    if (!wbName) reason = 'workbook-relationship-unresolved'; else if (!all.get(wbName)) reason = 'workbook-part-missing'; else { const inner = readZipEntries(all.get(wbName)); if (!inner) reason = 'workbook-not-a-zip'; else wbFacts = workbookFacts(inner); }
    const perSeries = f.series.map((s, i) => { const name = compareRef(s.ref.name, s.name === null ? [] : [s.name], false, wbFacts); const categories = compareRef(s.ref.cat, s.categories, false, wbFacts); const values = compareRef(s.ref.val, s.values, true, wbFacts); return { index: i, matchesCache: aggregate([name, categories, values]), name: name.status, categories: categories.status, values: values.status }; });
    workbook = { part: wbName, readable: !!(wbFacts && wbFacts.ok), reason: reason || (wbFacts && wbFacts.ok !== true ? wbFacts.reason : null), sheets: wbFacts && wbFacts.ok ? wbFacts.sheetNames : null, series: perSeries };
  }
  return {
    part, plot: f.plot, axes: f.axes, legend: f.legend, title: f.title, autoTitleDeleted: f.autoTitleDeleted, workbook,
    series: f.series.map((s, i) => ({ index: i, name: s.name, fill: s.fill, line: s.line, marker: s.marker, dataLabels: s.dataLabels, dataPointCount: s.dataPointCount, pointCount: s.pointCount, ref: s.ref, matchesCache: workbook ? workbook.series[i].matchesCache : null })),
    // the cache + the live join keys (NOT part of the public format row: stripped by attachChartFormat)
    // GH #453 D U2: `data` = the stored CACHE of every series (values / categories) -- set_chart_data judges a request against it (the public format row carries only the cache-vs-workbook AGREEMENT, never the cache itself). Internal like the rest of `join`.
    join: { seriesNames: f.series.map(s => s.name), categories: f.series.length ? f.series[0].categories : [], titleText: f.title ? f.title.text : null, data: f.series.map(s => ({ values: s.values, categories: s.categories })) },
  };
}

/** the package bytes -> { charts: [format | gap string ...] } | { gap } (document.xml / rels unreadable, no zip) */
function storedChartFormats(packageBytes) {
  const all = readZipEntries(packageBytes); if (!all) return { gap: 'UNOBSERVABLE:chart-format-stored-package-not-a-zip' };
  const doc = all.get('word/document.xml'); if (!doc) return { gap: 'UNOBSERVABLE:chart-format-stored-document-xml-missing' };
  const rels = all.get('word/_rels/document.xml.rels');
  const parts = chartPartsInOrder(doc.toString('utf8'), rels ? rels.toString('utf8') : '');
  return { charts: parts.map(p => { try { return chartFormatOf(p, all); } catch (err) { return `UNOBSERVABLE:chart-format-parse-threw:${String(err.message).slice(0, 60)}`; } }) };
}

const sameJson = (a, b) => JSON.stringify(a) === JSON.stringify(b);
/**
 * liveRows (document.charts rows: series [{ name, values }], categories, title) + the stored formats -> { formats: [format | null ...], reconciled, reason }.
 * RECONCILED by count, then per position: the series count, every series name, the categories and the title (when the live title is readable). Any disagreement -> reconciled false + ONE named reason; a chart whose
 * own stored format is a gap string keeps that gap on its row (the join itself held).
 * GH #453 U3 LIVE finding: a `scatter` plot carries no `c:cat` for the live reader to see (docx-charts-read.cjs's own project() only reads `s.cat.strRef.strCache` -- a
 * scatter series' x-values live under `c:xVal`, which that reader never looks at), so `live.categories` is STRUCTURALLY `[]` on every scatter chart, while the stored side's `categories` already falls back to
 * `c:xVal`'s cache (storedChartFacts above). The two sides therefore NEVER agree on a scatter chart, by construction, not because anything actually changed -- the categories check is skipped for `scatter`
 * (by the STORED plot type, the reliable signal: it comes straight off the `<c:scatterChart>` tag, not off a fallback-ambiguous field); every OTHER chart kind keeps today's strictness unchanged.
 */
function attachChartFormat(liveRows, stored) {
  if (!Array.isArray(liveRows)) return { formats: null, reconciled: false, reason: 'live-charts-unreadable' };
  if (!stored || !Array.isArray(stored.charts)) return { formats: null, reconciled: false, reason: (stored && stored.gap) || 'stored-charts-unread' };
  if (stored.charts.length !== liveRows.length) return { formats: null, reconciled: false, reason: `chart-count-differs:live=${liveRows.length}:stored=${stored.charts.length}` };
  const formats = []; const data = []; // `data`: the stored cache per chart (join.data), kept OUT of the public format row
  for (let i = 0; i < liveRows.length; i += 1) {
    const live = liveRows[i]; const st = stored.charts[i];
    if (typeof st === 'string') { formats.push(st); data.push(null); continue; }
    const liveSeries = Array.isArray(live.series) ? live.series : null;
    if (!liveSeries) { formats.push(null); data.push(null); continue; } // the live series are themselves a named gap: nothing to reconcile against, the stored format still stands
    if (liveSeries.length !== st.join.seriesNames.length) return { formats: null, reconciled: false, reason: `chart-${i}-series-count-differs:live=${liveSeries.length}:stored=${st.join.seriesNames.length}` };
    if (!sameJson(liveSeries.map(s => (s && s.name === undefined ? null : (s ? s.name : null))), st.join.seriesNames)) return { formats: null, reconciled: false, reason: `chart-${i}-series-names-differ` };
    const isScatter = !!(st.plot && st.plot.type === 'scatter');
    if (!isScatter && Array.isArray(live.categories) && !sameJson(live.categories, st.join.categories)) return { formats: null, reconciled: false, reason: `chart-${i}-categories-differ` };
    if (typeof live.title === 'string' && live.title.indexOf('UNOBSERVABLE:') !== 0 && live.title !== (st.join.titleText === null ? '' : st.join.titleText)) return { formats: null, reconciled: false, reason: `chart-${i}-title-differs` };
    if (live.title === null && st.join.titleText) return { formats: null, reconciled: false, reason: `chart-${i}-title-differs` };
    const { join, ...row } = st; formats.push(row); data.push(join.data || null);
  }
  return { formats, data, reconciled: true, reason: null };
}

module.exports = { storedChartFacts, storedChartFormats, attachChartFormat, chartFormatOf, chartPartsInOrder, storedChartIndexByAnchor, cellsOfFormula, workbookFacts, compareRef, fillOf, lineOf, dataLabelsOf, effectiveLabels };
