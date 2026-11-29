'use strict';

/**
 * GH #456 U1 (design: docs/GH456-U0-DOCX-RENDERED-PAGE-INDEX-AND-OBJECT-BOXES-DESIGN-20261124.md sections 2, 3, 4): the PURE reader of the BODY of a saved DOCX -- the body children of `word/document.xml` in order (the `docx_read` top-level identity: paragraph / table / block SDT, `sectPr` is not an element),
 * the text of each as SEGMENTS (plain text | a FIELD with its stored result | a footnote reference | a tab), the numbering flag, the revision flag, the page break flag and the DRAWINGS (picture | shape | text box | line | group, with docPr, extent in EMU, their OWN text and a group's children). NO process is spawned and nothing is read from disk or the network:
 * a package buffer (or the xml text) comes in, plain objects go out. An unbalanced document.xml is `null` -- never a partial read.
 *
 * Shaped by the REAL Euro Office / DS capture of 2026-11-24 (U0d): the text of a text box / shape / group member is NOT part of the paragraph it is anchored in (the render weaves it in by position), so it belongs to the DRAWING; a field's stored result is NOT the rendered text (a PAGE field renders the real page
 * number), so a field is a segment of its own; a footnote reference renders a mark token; a tracked insertion AND deletion are BOTH in the render; a tab renders as leader characters glued to the neighbouring words.
 * NOT read (named limits): a table inside a content control / text box, `mc:Fallback` content (skipped), nested fields (one level), the revision AUTHOR / date.
 */

const { extractZipEntry } = require('../adapters/docx/core-xml.cjs');
const { zipPartNames } = require('./document-create-tool.cjs');

const norm = s => String(s).normalize('NFC').replace(/[ ­]/g, ' ').replace(/\s+/g, ' ').trim();
const { unescapeXmlString: unescapeXml } = require('../shared/xml-entities.cjs');
const attr = (attrs, name) => { const m = new RegExp(`${name}="([^"]*)"`).exec(attrs); return m ? m[1] : null; };
const num = v => (v === null ? null : Number(v));
const TAGS = 'w:p|w:tbl|w:sdt|w:t|w:delText|w:tabs|w:tab|w:br|w:numId|w:fldSimple|w:fldChar|w:instrText|w:footnoteReference|w:ins|w:del|w:txbxContent|w:sectPr|mc:Fallback|wp:inline|wp:anchor|wp:positionH|wp:posOffset|wp:extent|wp:docPr|a:blip|a:ext|a:off|a:prstGeom|a:tailEnd|a:headEnd|a:spAutoFit|wps:wsp|wps:cNvSpPr|wpg:wgp';

/**
 * GH #457 U1c: RUNS concatenate -- two text segments with NO other segment between them are ONE text (a word split over runs, e.g. a bold part of a word or a soft hyphen between runs, is ONE word; the real DS render draws it as one word box). Any other segment (a field, a footnote
 * reference, a tab) still separates words, so does a `w:br` (it adds a space) and the edge of a tracked change (an inserted or deleted run never merges with its neighbour). -> the segments with adjacent text segments merged.
 */
const mergeAdjacentText = segments => segments.reduce((out, s) => { const last = out[out.length - 1]; if (s.k === 'text' && last && last.k === 'text' && !!s.rev === !!last.rev) last.s += s.s; else out.push(s.k === 'text' ? { ...s } : s); return out; }, []);
const textOfSegments = segments => norm(mergeAdjacentText(segments).map(s => (s.k === 'text' ? s.s : s.k === 'field' ? s.result : '')).join(' '));

/** a flow of paragraphs / tables -> [{ index, kind, segments, text, numbered, revisions, pageBreak, drawings }] | null (unbalanced) */
function readFlow(xml) {
  const re = new RegExp(`<(\\/?)(${TAGS})\\b([^>]*?)(\\/?)>`, 'g'); let m;
  const out = []; let cur = null; let depth = 0; let tabsOpen = false; let revDepth = 0; let txbx = 0;
  let drawing = null; let wsp = null; let group = null; let posHOpen = false; const flds = [];
  const target = () => (txbx > 0 && (wsp || drawing) ? (wsp || drawing) : null);
  const addText = s => {
    const tg = target(); if (tg) { tg.text += `${tg.text ? ' ' : ''}${s}`; return; }
    const f = flds.length ? flds[flds.length - 1] : null; if (f && f.phase === 'result') { f.result += s; return; } if (f) return;
    cur.segments.push({ k: 'text', s, ...(revDepth > 0 ? { rev: true } : {}) });
  };
  const closeField = () => { const f = flds.pop(); if (!f || !cur) return; cur.segments.push({ k: 'field', instr: norm(f.instr), result: f.result }); };
  while ((m = re.exec(xml))) {
    const [full, close, tag, attrs, self] = m;
    if (tag === 'w:sectPr') { if (!close && cur && depth === 1 && cur.kind === 'paragraph') cur.closesSection = true; /* GH #464 U1a: a paragraph that carries its own sectPr ENDS a section */ if (!close && !self) { const end = xml.indexOf('</w:sectPr>', m.index); if (end >= 0) re.lastIndex = end + 11; } continue; }
    if (tag === 'mc:Fallback') { if (!close && !self) { const end = xml.indexOf('</mc:Fallback>', m.index); if (end >= 0) re.lastIndex = end + 14; } continue; }
    if (tag === 'w:p' || tag === 'w:tbl' || tag === 'w:sdt') {
      if (close) { depth -= 1; if (depth < 0) return null; if (depth === 0 && cur) { out.push(cur); cur = null; } continue; }
      if (depth === 0) cur = { index: out.length, kind: tag === 'w:p' ? 'paragraph' : tag === 'w:tbl' ? 'table' : 'sdt', segments: [], text: '', numbered: false, revisions: false, pageBreak: false, drawings: [] };
      if (self) { if (depth === 0 && cur) { out.push(cur); cur = null; } } else depth += 1;
      continue;
    }
    if (!cur) continue;
    if (tag === 'w:t' || tag === 'w:delText') { if (!close && !self) { const end = xml.indexOf(`</${tag}>`, m.index + full.length); if (end >= 0) { addText(unescapeXml(xml.slice(m.index + full.length, end))); re.lastIndex = end + tag.length + 3; } } continue; }
    if (tag === 'w:tabs') { tabsOpen = !close && !self; continue; }
    if (tag === 'w:tab') { if (!close && !tabsOpen && !target() && !flds.length) cur.segments.push({ k: 'tab' }); continue; }
    if (tag === 'w:br') { if (/w:type="page"/.test(attrs)) cur.pageBreak = true; if (!close && !flds.length) addText(' '); continue; } // a break (line or page) separates words: the runs around it must not merge into one word
    if (tag === 'w:numId') { if (txbx === 0 && attr(attrs, 'w:val') !== '0') cur.numbered = true; continue; }
    if (tag === 'w:ins' || tag === 'w:del') { if (!close && !self) revDepth += 1; else if (close) revDepth -= 1; cur.revisions = true; continue; }
    if (tag === 'w:footnoteReference') { if (!close) cur.segments.push({ k: 'fnref', id: attr(attrs, 'w:id') }); continue; }
    if (tag === 'w:fldSimple') { if (close) closeField(); else if (!self) flds.push({ instr: unescapeXml(attr(attrs, 'w:instr') || ''), phase: 'result', result: '' }); continue; }
    if (tag === 'w:fldChar') { const type = attr(attrs, 'w:fldCharType'); if (type === 'begin') flds.push({ instr: '', phase: 'instr', result: '' }); else if (type === 'separate' && flds.length) flds[flds.length - 1].phase = 'result'; else if (type === 'end') closeField(); continue; }
    if (tag === 'w:instrText') { if (!close && !self) { const end = xml.indexOf('</w:instrText>', m.index + full.length); if (end >= 0) { const f = flds[flds.length - 1]; if (f && f.phase === 'instr') f.instr += unescapeXml(xml.slice(m.index + full.length, end)); re.lastIndex = end + 14; } } continue; }
    if (tag === 'w:txbxContent') { txbx += close ? -1 : 1; if (txbx < 0) return null; continue; }
    if (tag === 'wp:inline' || tag === 'wp:anchor') {
      if (close) { if (drawing) { drawing.kind = drawing.group ? 'group' : drawing.picture ? 'picture' : (drawing.prst === 'line' || drawing.prst === 'straightConnector1') ? 'line' : drawing.txBox ? 'textbox' : 'shape'; cur.drawings.push(drawing); drawing = null; wsp = null; group = null; } } else if (!self) drawing = { kind: 'shape', placement: tag === 'wp:inline' ? 'inline' : 'anchor', docPr: null, name: null, cx: null, cy: null, text: '', prst: null, arrow: false, txBox: false, picture: false, group: false, children: [], posH: null, relativeHeight: tag === 'wp:anchor' ? num(attr(attrs, 'relativeHeight')) : null, behindDoc: tag === 'wp:anchor' ? /^(1|true)$/i.test(attr(attrs, 'behindDoc') || '') : null };
      continue;
    }
    if (!drawing) continue;
    if (tag === 'wp:positionH' && close) { posHOpen = false; continue; }
    if (close && tag !== 'wps:wsp') continue; // a closing tag carries no attributes: it must not overwrite what the opening tag read
    if (tag === 'wp:positionH') { drawing.posH = { from: attr(attrs, 'relativeFrom'), offsetEmu: null }; posHOpen = true; continue; }
    if (tag === 'wp:posOffset') { if (posHOpen && drawing.posH) { const end = xml.indexOf('</wp:posOffset>', m.index + full.length); if (end >= 0) { drawing.posH.offsetEmu = num(xml.slice(m.index + full.length, end).trim()); re.lastIndex = end + 15; } } continue; }
    if (tag === 'wp:extent') { drawing.cx = num(attr(attrs, 'cx')); drawing.cy = num(attr(attrs, 'cy')); } else if (tag === 'wp:docPr') { drawing.docPr = num(attr(attrs, 'id')); drawing.name = attr(attrs, 'name'); } else if (tag === 'a:blip') drawing.picture = true;
    else if (tag === 'wpg:wgp') { if (!close) { drawing.group = true; group = drawing; } } else if (tag === 'wps:wsp') {
      if (close) { if (wsp && !group) { drawing.text = wsp.text; drawing.txBox = drawing.txBox || wsp.txBox; if (wsp.prst) drawing.prst = wsp.prst; if (wsp.autofit) drawing.autofit = true; } wsp = null; } else if (!self) { wsp = { cx: null, cy: null, ox: 0, oy: 0, prst: null, text: '', txBox: false }; if (group) group.children.push(wsp); }
    } else if (tag === 'a:spAutoFit') { if (!group) (wsp || drawing).autofit = true; } else if (tag === 'wps:cNvSpPr') { const tb = /txBox="1"/.test(attrs); if (tb) (wsp || drawing).txBox = true; } else if (tag === 'a:prstGeom') { const pr = attr(attrs, 'prst'); if (wsp) wsp.prst = pr; if (!group) drawing.prst = pr; } else if (tag === 'a:ext') { if (wsp) { wsp.cx = num(attr(attrs, 'cx')); wsp.cy = num(attr(attrs, 'cy')); } } else if (tag === 'a:off') { if (wsp) { wsp.ox = num(attr(attrs, 'x')) || 0; wsp.oy = num(attr(attrs, 'y')) || 0; } } else if ((tag === 'a:tailEnd' || tag === 'a:headEnd') && (attr(attrs, 'type') || 'none') !== 'none') drawing.arrow = true;
  }
  if (depth !== 0 || cur || txbx !== 0 || revDepth !== 0 || flds.length) return null;
  for (const e of out) e.text = textOfSegments(e.segments);
  return out;
}

/** document.xml text -> the body children (see readFlow) | null */
function readBody(xml) {
  if (typeof xml !== 'string') return null;
  const m = /<w:body>([\s\S]*)<\/w:body>/.exec(xml); if (!m) return null;
  return readFlow(m[1]);
}
const bodyOf = pkg => { const part = extractZipEntry(pkg, 'word/document.xml'); return part ? readBody(part.toString('utf8')) : null; };

/** the left page margin in points from the LAST `w:pgMar` of document.xml (the body's own section; a section break paragraph carries its own) -> { leftPt } | null (no margin declared: nothing is guessed) */
function readPageMargins(xml) {
  if (typeof xml !== 'string') return null; const all = [...xml.matchAll(/<w:pgMar\b([^>]*?)\/?>/g)]; if (!all.length) return null;
  const left = attr(all[all.length - 1][1], 'w:left'); return left !== null && Number.isFinite(Number(left)) ? { leftPt: Number(left) / 20 } : null;
}
const marginsOf = pkg => { const part = extractZipEntry(pkg, 'word/document.xml'); return part ? readPageMargins(part.toString('utf8')) : null; };

const NBSP = '\u00a0';
/** GH #457 U1b: the words of a text run WITHOUT splitting on a no-break space (the real DS render draws a run of no-break-spaced words as ONE word box: 23 words -> "abcdefghijklmnopqrstuvw"); a soft hyphen character still splits as `norm` always did */
const wordsOf = text => String(text).normalize('NFC').replace(/\u00ad/g, ' ').replace(/[ \t\r\n\f\v]+/g, ' ').trim().split(' ').filter(w => w.replace(/\u00a0/g, '') !== '');

/** segments -> the comparison items: { t:'word', v } | { t:'field', n, v, instr } | { t:'fnref', id } -- a tab has no width and is dropped */
function expectedItems(segments) {
  const items = [];
  for (const s of mergeAdjacentText(segments)) {
    if (s.k === 'text') for (const w of wordsOf(s.s)) items.push(w.indexOf(NBSP) < 0 ? { t: 'word', v: w } : { t: 'word', v: w.split(NBSP).join(''), parts: w.split(NBSP).filter(Boolean) });
    else if (s.k === 'field') { const v = norm(s.result); items.push({ t: 'field', n: Math.max(1, v.split(' ').filter(Boolean).length), v, instr: s.instr }); } else if (s.k === 'fnref') items.push({ t: 'fnref', id: s.id });
  }
  return items;
}

/** the page furniture of a package: headers / footers (the items of each part) and the footnotes (id -> items, the separators excluded) | null parts are never guessed */
function readFurniture(pkg) {
  const names = zipPartNames(pkg) || []; const flat = xml => { const f = readFlow(xml); return f ? f.flatMap(e => expectedItems(e.segments)) : null; };
  const part = n => { const b = extractZipEntry(pkg, n); return b ? b.toString('utf8') : null; };
  const kind = re => names.filter(n => re.test(n)).sort().map(n => ({ part: n, items: flat(part(n) || '') })).filter(x => x.items && x.items.length);
  const footnotes = {};
  for (const n of names.filter(x => x === 'word/footnotes.xml')) {
    const xml = part(n) || ''; for (const f of xml.matchAll(/<w:footnote\b([^>]*)>([\s\S]*?)<\/w:footnote>/g)) { if (/w:type="/.test(f[1])) continue; const id = attr(f[1], 'w:id'); const items = flat(f[2]); if (id !== null && items) footnotes[id] = items.filter(i => i.t !== 'fnref'); }
  }
  return { headers: kind(/^word\/header\d*\.xml$/), footers: kind(/^word\/footer\d*\.xml$/), footnotes };
}

module.exports = { norm, readFlow, readBody, bodyOf, expectedItems, readFurniture, readPageMargins, marginsOf };
