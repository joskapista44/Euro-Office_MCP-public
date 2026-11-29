'use strict';

/**
 * GH #461 + #435 U2 (design: docs/GH461-435-U0-READ-CONTRACT-DESIGN-20261123.md section 2.2): PURE parsers for the text output of the poppler tools the
 * pdf_page_geometry tool runs. No process is spawned here. Every parser answers `null` / an empty list for an unparseable input -- never a guessed value --
 * and the callers turn a mismatch (page count, word count) into a NAMED refusal.
 *
 * What is MEASURED (the U0c probe, poppler 26.01.0), and what each parser relies on:
 *   pdfinfo -box -f a -l b   one `Page   N size|rot|MediaBox|CropBox: ...` line per page and key (the page size line is the CROP box size)
 *   pdftotext -bbox-layout   <page width height><flow><block><line><word>; the word sequence IS poppler's reading order; the `page width/height` attributes are the
 *                            UNROTATED MediaBox size while the word coordinates of a /Rotate 90|270 page are in the ROTATED frame -> the frame is derived from the MediaBox + rotation
 *   pdffonts -f n -l n       a fixed-column table under a dashed ruler
 *   pdftohtml -xml -zoom 1   <page number width height> + <fontspec id size family color> + <text top left width height font>; positions are INTEGER points
 */

const { decodeXmlEntitiesAndCharRefs: decode } = require('../shared/xml-entities.cjs');
const attrs = tag => { const o = {}; for (const m of String(tag).matchAll(/([A-Za-z:]+)="([^"]*)"/g)) o[m[1]] = m[2]; return o; };
const num = v => { const n = Number(v); return v !== undefined && v !== null && v !== '' && Number.isFinite(n) ? n : null; };

/** `-bbox-layout` XML -> [{ blocks: [{ xMin, yMin, xMax, yMax, lines: [{ xMin, yMin, xMax, yMax, words: <count> }] }] }] -- the STRUCTURE only (the words come from parseBboxXml); null on no <page> */
function parseLayoutStructure(xml) {
  const pages = [];
  for (const pm of String(xml || '').matchAll(/<page\b[^>]*>([\s\S]*?)<\/page>/g)) {
    const blocks = [];
    for (const bm of pm[1].matchAll(/<block\b([^>]*)>([\s\S]*?)<\/block>/g)) {
      const b = attrs(bm[1]); const lines = [];
      for (const lm of bm[2].matchAll(/<line\b([^>]*)>([\s\S]*?)<\/line>/g)) { const l = attrs(lm[1]); lines.push({ xMin: num(l.xMin), yMin: num(l.yMin), xMax: num(l.xMax), yMax: num(l.yMax), words: (lm[2].match(/<word\b/g) || []).length }); }
      blocks.push({ xMin: num(b.xMin), yMin: num(b.yMin), xMax: num(b.xMax), yMax: num(b.yMax), lines });
    }
    pages.push({ blocks });
  }
  return pages.length ? pages : null;
}

/** `pdfinfo -box -f a -l b` -> { [page]: { rotation, mediaBox:[x0,y0,x1,y1], cropBox:[..] } } (a key that was not printed stays null) */
function parsePdfinfoPages(text) {
  const out = {};
  const box = s => { const n = String(s).trim().split(/\s+/).map(Number); return n.length === 4 && n.every(Number.isFinite) ? n : null; };
  for (const m of String(text || '').matchAll(/^Page\s+(\d+)\s+(size|rot|MediaBox|CropBox):\s*(.*)$/gm)) {
    const p = Number(m[1]); out[p] = out[p] || { rotation: null, mediaBox: null, cropBox: null };
    if (m[2] === 'rot') out[p].rotation = num(m[3].trim());
    else if (m[2] === 'MediaBox') out[p].mediaBox = box(m[3]);
    else if (m[2] === 'CropBox') out[p].cropBox = box(m[3]);
  }
  return out;
}

/** the text frame of a page: the MediaBox size, width and height SWAPPED for a 90 / 270 rotation (the measured frame of the pdftotext coordinates) -> { widthPt, heightPt } | null */
function frameOf(mediaBox, rotation) {
  if (!Array.isArray(mediaBox) || mediaBox.length !== 4 || ![0, 90, 180, 270].includes(rotation)) return null;
  const w = Math.abs(mediaBox[2] - mediaBox[0]); const h = Math.abs(mediaBox[3] - mediaBox[1]);
  return rotation === 90 || rotation === 270 ? { widthPt: h, heightPt: w } : { widthPt: w, heightPt: h };
}

/** `pdffonts` table -> [{ name, type, encoding, emb, sub, uni }] (columns cut at the dashed ruler's own offsets); [] when no table */
function parsePdffonts(text) {
  const lines = String(text || '').split('\n').filter(l => l.length);
  const ruler = lines.findIndex(l => /^-+(\s+-+)+\s*$/.test(l));
  if (ruler < 1) return [];
  const cols = []; for (const m of lines[ruler].matchAll(/-+/g)) cols.push([m.index, m.index + m[0].length]);
  if (cols.length < 6) return [];
  const cell = (l, i) => l.slice(cols[i][0], i + 1 < cols.length ? cols[i + 1][0] : undefined).trim();
  return lines.slice(ruler + 1).map(l => ({ name: cell(l, 0), type: cell(l, 1), encoding: cell(l, 2), emb: cell(l, 3) === 'yes', sub: cell(l, 4) === 'yes', uni: cell(l, 5) === 'yes' })).filter(f => f.name);
}

/** `pdftohtml -xml` -> [{ number, widthPt, heightPt, fonts: [{ id, family, size, color }], spans: [{ text, fontId, topPt, leftPt, widthPt, heightPt }] }]; null on no <page>. Positions are integer points as printed. */
function parsePdftohtmlXml(xml) {
  const pages = []; const s = String(xml || '');
  const heads = [...s.matchAll(/<page\b([^>]*)>/g)];
  for (const [i, h] of heads.entries()) {
    const a = attrs(h[1]); const end = i + 1 < heads.length ? heads[i + 1].index : s.length;
    const body = s.slice(h.index + h[0].length, end);
    const fonts = [...body.matchAll(/<fontspec\b([^>]*?)\/?>/g)].map(m => { const f = attrs(m[1]); return { id: num(f.id), family: decode(f.family || ''), size: num(f.size), color: f.color || null }; });
    const spans = [...body.matchAll(/<text\b([^>]*)>([\s\S]*?)<\/text>/g)].map(m => { const t = attrs(m[1]); return { text: decode(m[2].replace(/<[^>]*>/g, '')), fontId: num(t.font), topPt: num(t.top), leftPt: num(t.left), widthPt: num(t.width), heightPt: num(t.height) }; });
    pages.push({ number: num(a.number), widthPt: num(a.width), heightPt: num(a.height), fonts, spans });
  }
  return pages.length ? pages : null;
}

module.exports = { parseLayoutStructure, parsePdfinfoPages, frameOf, parsePdffonts, parsePdftohtmlXml };
