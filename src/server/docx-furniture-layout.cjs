'use strict';

/**
 * GH #464 U1a (design: docs/GH464-U0-PAGE-SPECIFIC-HEADER-FOOTER-DESIGN-20261124.md section 2, U1a): the PURE reader of the page-furniture LAYOUT of a saved DOCX -- which header / footer part each SECTION declares per variant (default | first | even), the flags that make a variant visible (`titlePg` per section,
 * `evenAndOddHeaders` document-wide) and the drawings (logos) each part holds -- and the RULE that says, for a rendered page, which section it belongs to and which variant the package says it shows. Everything is read from the SAVED package (the OOXML), never guessed:
 * an undecidable page says `null` and WHY (`reason`), it never gets a default.
 *
 * The rule (ECMA-376 17.10.5 / 17.15.1.37): a section's header of a TYPE is its own `w:headerReference` of that type, else the nearest EARLIER section's of the same type (inherited); the FIRST page of a section with `w:titlePg` shows `first`; with `w:evenAndOddHeaders` an even page NUMBER shows `even`; any other
 * page shows `default`. A `first` / `even` slot with no part anywhere shows NOTHING (no fallback to default). The page -> section map comes from the rendered pages of the paragraphs that END a section (`closesSection` of the body reader) and is only decided for `nextPage` section breaks.
 */

const { extractZipEntry } = require('../adapters/docx/core-xml.cjs');
const { storedSectionPageNumbers } = require('../adapters/docx/section-pgnum-xml.cjs'); // GH #424 U1b: the stored pgNumType start / fmt per section

const TYPE_TO_VARIANT = Object.freeze({ default: 'default', first: 'first', even: 'even' });
const attr = (a, name) => { const m = new RegExp(`${name}="([^"]*)"`).exec(a); return m ? m[1] : null; };

/** the saved package -> { sections: [{ index, header: { default, first, even }, footer: { ... }, titlePg, type, pgNumStart }], evenAndOdd, partDrawings: { part -> [{ cx, cy }] } } | null (document.xml missing) */
function layoutOf(pkg) {
  const read = n => { const b = extractZipEntry(pkg, n); return b ? b.toString('utf8') : null; };
  const doc = read('word/document.xml'); if (doc === null) return null;
  const rels = read('word/_rels/document.xml.rels') || '';
  const target = {}; for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) { const id = attr(m[0], 'Id'); const t = attr(m[0], 'Target'); if (id && t) target[id] = t.startsWith('/') ? t.slice(1) : `word/${t}`; }
  const settings = read('word/settings.xml');
  const sections = [...doc.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)].map((m, index) => {
    const x = m[0]; const slot = tag => { const o = { default: null, first: null, even: null }; for (const r of x.matchAll(new RegExp(`<w:${tag}\\b([^>]*)\\/?>`, 'g'))) { const v = TYPE_TO_VARIANT[attr(r[1], 'w:type')]; const t = target[attr(r[1], 'r:id')]; if (v && t) o[v] = t; } return o; };
    return { index, header: slot('headerReference'), footer: slot('footerReference'), titlePg: /<w:titlePg\b(?![^>]*w:val="(?:0|false|off)")/.test(x), type: attr((/<w:type\b[^>]*>/.exec(x) || [''])[0], 'w:val'), pgNumStart: /<w:pgNumType\b[^>]*w:start=/.test(x) };
  });
  // GH #424 U1b: the stored pgNumType start (number | null) and fmt (string | null) of each section; only when the stored reader lines up with the sections found here (never a guess)
  const pn = storedSectionPageNumbers(doc).sections;
  if (Array.isArray(pn) && pn.length === sections.length) sections.forEach((s, i) => { s.pgNumStartValue = pn[i].start; s.pgNumFmt = pn[i].format; });
  const partDrawings = {};
  for (const s of sections) for (const part of [...Object.values(s.header), ...Object.values(s.footer)]) {
    if (!part || partDrawings[part]) continue; const xml = read(part); if (xml === null) continue;
    partDrawings[part] = [...xml.matchAll(/<wp:extent\b([^>]*)\/?>/g)].map(e => ({ cx: Number(attr(e[1], 'cx')), cy: Number(attr(e[1], 'cy')) })).filter(d => d.cx > 0 && d.cy > 0);
  }
  return { sections, evenAndOdd: settings !== null && /<w:evenAndOddHeaders\b(?![^>]*w:val="(?:0|false|off)")/.test(settings), partDrawings };
}

/**
 * the page -> section map from the RENDERED start pages of sections 1..n-1 (`starts[k - 1]`: the first page of the first rendered element after the paragraph that ends section k - 1; null = nothing rendered there).
 * -> { ok: true, startPage: [..] } | { ok: false, reason }. Only `nextPage` (the default) breaks decide a page; a continuous / evenPage / oddPage break shares or skips pages, which this rule does not model.
 */
function sectionStarts(layout, starts, pageCount) {
  const n = layout.sections.length; if (n === 1) return { ok: true, startPage: [1] };
  if (starts.length !== n - 1) return { ok: false, reason: 'SECTION_END_COUNT_MISMATCH' };
  const start = [1];
  for (let k = 1; k < n; k += 1) {
    const t = layout.sections[k].type; if (t && t !== 'nextPage') return { ok: false, reason: `SECTION_BREAK_TYPE_${String(t).toUpperCase()}` };
    if (!Number.isInteger(starts[k - 1])) return { ok: false, reason: 'SECTION_START_NOT_RENDERED' };
    start.push(starts[k - 1]);
  }
  if (start.some((v, i) => i > 0 && v <= start[i - 1]) || start[n - 1] > pageCount) return { ok: false, reason: 'SECTION_PAGES_NOT_INCREASING' };
  return { ok: true, startPage: start };
}

/** the part a section shows for a kind ('header' | 'footer') and a variant: its own reference, else the nearest earlier section's of the same type (inherited) -> { part, inherited } | { part: null } */
function slotOf(layout, sectionIndex, kind, variant) {
  for (let k = sectionIndex; k >= 0; k -= 1) { const p = layout.sections[k][kind][variant]; if (p) return { part: p, inherited: k !== sectionIndex }; }
  return { part: null, inherited: false };
}

/**
 * the page's section and the variant the package says it shows: { section, variant } | { section: null, variant: null, reason }.
 * GH #424 U1c: the even / odd variant is decided by the PRINTED page NUMBER, not the physical page: when a section restarts the numbering (a stored pgNumType start), `numbers` (= pageNumbers(layout, starts, pageCount)) gives the number of each page; without `numbers` a restarting package stays
 * undecided (PAGE_NUMBER_START) and a `numbers` answer that is not ok names ITS reason (the page -> section map's, or PGNUM_NOT_READ). A package with no stated start has physical page == printed number, so the physical page decides as before.
 */
function pageRule(layout, starts, page, numbers = null) {
  if (!starts.ok) return { section: null, variant: null, reason: starts.reason };
  const restarts = layout.sections.some(s => s.pgNumStart);
  if (restarts && !numbers) return { section: null, variant: null, reason: 'PAGE_NUMBER_START' };
  if (restarts && !numbers.ok) return { section: null, variant: null, reason: numbers.reason };
  let section = 0; for (let k = 0; k < starts.startPage.length; k += 1) if (starts.startPage[k] <= page) section = k;
  const first = starts.startPage[section] === page && layout.sections[section].titlePg;
  const printed = restarts ? numbers.pages[page - 1].number : page;
  const variant = first ? 'first' : (layout.evenAndOdd && printed % 2 === 0 ? 'even' : 'default');
  return { section, variant };
}

const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
const roman = n => { let r = ''; let v = n; for (const [k, t] of ROMAN) while (v >= k) { r += t; v -= k; } return r; };
const letters = n => { let r = ''; let v = n; while (v > 0) { v -= 1; r = String.fromCharCode(97 + (v % 26)) + r; v = Math.floor(v / 26); } return r; };
/** GH #424 U1b: a page number in a stored `w:fmt`: decimal (also when no format is stated) | lowerRoman | upperRoman | lowerLetter | upperLetter; any other format, or a number below 1 -> null (a NAMED unknown, never a guess) */
function formatPageNumber(n, fmt) {
  if (!Number.isInteger(n) || n < 1) return null;
  if (fmt === null || fmt === undefined || fmt === 'decimal') return String(n);
  if (fmt === 'lowerRoman') return roman(n); if (fmt === 'upperRoman') return roman(n).toUpperCase();
  if (fmt === 'lowerLetter') return letters(n); if (fmt === 'upperLetter') return letters(n).toUpperCase();
  return null;
}

/**
 * GH #424 U1b: the number the SAVED package predicts for each page 1..pageCount (PURE): the first page of a section takes the section's stored `pgNumType start` (none stated: it CONTINUES the previous page's number), every other page is the previous number + 1, the first page of the document starts at 1;
 * the section's stored `fmt` formats it. -> { ok: true, pages: [{ section, number, formatted, fmt }] } | { ok: false, reason } -- the page -> section map is `sectionStarts`' (a continuous / even / odd break or an unrendered section start is a NAMED reason, never a guess), a layout without the stored values is `PGNUM_NOT_READ`.
 */
function pageNumbers(layout, starts, pageCount) {
  if (!layout || !starts) return { ok: false, reason: 'NO_LAYOUT' };
  if (!starts.ok) return { ok: false, reason: starts.reason };
  if (layout.sections.some(s => s.pgNumStartValue === undefined)) return { ok: false, reason: 'PGNUM_NOT_READ' };
  const pages = []; let prev = 0;
  for (let page = 1; page <= pageCount; page += 1) {
    let section = 0; for (let k = 0; k < starts.startPage.length; k += 1) if (starts.startPage[k] <= page) section = k;
    const sec = layout.sections[section]; const first = starts.startPage[section] === page;
    const number = first && sec.pgNumStartValue !== null ? sec.pgNumStartValue : prev + 1;
    pages.push({ section, number, formatted: formatPageNumber(number, sec.pgNumFmt), fmt: sec.pgNumFmt }); prev = number;
  }
  return { ok: true, pages };
}

module.exports = { layoutOf, sectionStarts, slotOf, pageRule, pageNumbers, formatPageNumber };
