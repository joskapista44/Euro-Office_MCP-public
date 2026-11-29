'use strict';

/**
 * GH #463 U1a (design: docs/GH463-U0-EDITABLE-OBJECT-AUDIT-DESIGN-20261124.md sections 4, 7): the PURE core of `docx_editable_objects` -- the object census of the STORED package and the per-page raster / text indicators of the RENDER. NO process, nothing read from disk,
 * nothing registered: plain inputs (the body xml, the relationships xml, the part names, the pdftocairo SVG of a page, the word count, the #456 pairing entry of the page) come in, plain objects go out. FACTS ONLY: counts, measured coverage fractions, NAMED indicators and
 * NAMED NOT_MEASURED cases; no score, no verdict, no advice. The one categorical field is `flattening` of a page, a STRICT conjunction of two measured facts (section 4.3).
 *
 * What the REAL DS render of the U0b capture (2026-11-24, `test/fixtures/gh463-editable-objects/`) forced, and the design note did not foresee:
 *   - the DS draws a picture into the PDF as a JPEG IMAGE painted through a PATTERN: pdftocairo -svg gives `<image>` in `<defs>`, a `<g clip-path>` / `<use transform>` around it, a `<pattern patternTransform>` over that, and the painted `<rect>` / `<path fill="url(#pattern-N)">`
 *     (a page-sized picture is a rect LARGER than the page, -61.2 -79.2 734.4 950.4 on a 612 x 792 page). A small picture with a clip but no pattern is a plain `<use>` of the image.
 *   - `pdfimages -list` lists NOTHING for any of these pages (rows: 0 in all nine documents) and the landed `pdf_graphics_inventory` shows images: 0 for a page-sized picture (paths: 0, elements: []) -- the raster is invisible to both. The placement is therefore resolved HERE from the SVG:
 *     the image rectangle under (patternTransform . use transform . every `<g transform>`), intersected with the painted shape and the page frame (`rasterPaintsOfSvg`).
 *   - the body reader gives a chart as a `shape` drawing (the chart is a `c:chart` graphicData inside `wp:inline`); it is counted separately from the raw xml.
 *   - the landed #456 pairing leaves a page-sized picture UNPAIRED (`NOT_RENDERED`, its page has `elements: []`) -- the DOCX-side page fact is therefore "no element with text on this page", never "this picture is on this page".
 */

const { readBody } = require('./docx-body-structure.cjs');
const { rasterPaintsOfSvg } = require('./pdf-graphics-svg.cjs'); // GH #456 follow-up: the SVG raster-placement resolver lives with the other pdftocairo-SVG readers, shared with the #436 inventory

const DEFAULT_THRESHOLDS = Object.freeze({ fullPageCoverage: 0.9 }); // START value, chosen from the U0b capture: full-page pictures measured 1.000 (four pages), the largest non-full picture 0.602 (see the test)
const EMU_PER_TWIP = 635;
const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
const r3 = v => Math.round(v * 1000) / 1000;
const area = b => (b ? Math.max(0, b[2] - b[0]) * Math.max(0, b[3] - b[1]) : 0);
const count = (s, re) => (String(s).match(re) || []).length;
const attr = (tag, name) => { const m = new RegExp(`(?:^|[\\s<])${name}="([^"]*)"`).exec(tag); return m ? m[1] : null; };

// ---- the STORED package side: the census ---------------------------------------------------------------------------------------------------------------------------------------------------------
/** the page sizes of the sections: every `w:pgSz` of the body (twips) -> [{ wTwips, hTwips, wEmu, hEmu }]; nothing declared -> [] (never guessed). NEW: no `w:pgSz` read existed in `src/` before this unit. */
function pageSizesOf(documentXml) {
  return [...String(documentXml || '').matchAll(/<w:pgSz\b[^>]*>/g)].map(m => ({ wTwips: Number(attr(m[0], 'w:w')), hTwips: Number(attr(m[0], 'w:h')) })).filter(s => s.wTwips > 0 && s.hTwips > 0).map(s => ({ ...s, wEmu: s.wTwips * EMU_PER_TWIP, hEmu: s.hTwips * EMU_PER_TWIP }));
}

/**
 * censusOf({ documentXml, relsXml, partNames }, th) -> the stored-package census, or { ok: false, reason }.
 * Counts only; the chart is taken from the raw xml (the body reader files it under `shape`), `behindText` from the raw `behindDoc` of the anchors that hold a picture, `linkedPictures` from the `r:link` blips.
 * `pictureExtents`: per picture its extent / page-size fraction when ALL sections share one page size, else null with `PAGE_SIZE_VARIES_BY_SECTION` (named, not averaged).
 */
function censusOf({ documentXml, relsXml = '', partNames = [] } = {}, th = DEFAULT_THRESHOLDS) {
  if (typeof documentXml !== 'string') return { ok: false, reason: 'DOCUMENT_XML_MISSING' };
  const body = readBody(documentXml); if (!body) return { ok: false, reason: 'BODY_UNREADABLE' };
  const sizes = pageSizesOf(documentXml); const one = sizes.length > 0 && sizes.every(s => s.wTwips === sizes[0].wTwips && s.hTwips === sizes[0].hTwips) ? sizes[0] : null;
  const drawings = body.flatMap(e => (e.drawings || []).map(d => ({ bodyIndex: e.index, ...d })));
  const charts = count(documentXml, /uri="[^"]*drawingml\/2006\/chart"/g);
  const anchors = [...documentXml.matchAll(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/g)].map(m => m[0]);
  const pictures = drawings.filter(d => d.kind === 'picture');
  const extents = pictures.map(p => ({ bodyIndex: p.bodyIndex, placement: p.placement, cxEmu: p.cx, cyEmu: p.cy, coverageOfPage: one && p.cx > 0 && p.cy > 0 ? r3((p.cx * p.cy) / (one.wEmu * one.hEmu)) : null }));
  const paragraphs = body.filter(e => e.kind === 'paragraph');
  const names = Array.isArray(partNames) ? partNames : [];
  return {
    ok: true, bodyElementCount: body.length,
    paragraphs: { total: paragraphs.length, withText: paragraphs.filter(e => String(e.text || '').trim()).length, empty: paragraphs.filter(e => !String(e.text || '').trim()).length },
    tables: { total: body.filter(e => e.kind === 'table').length }, contentControls: { total: body.filter(e => e.kind === 'sdt').length },
    pictures: { total: pictures.length, inline: pictures.filter(p => p.placement === 'inline').length, anchored: pictures.filter(p => p.placement === 'anchor').length, behindText: anchors.filter(a => /\bbehindDoc="1"/.test(a) && /<pic:pic\b/.test(a)).length, linked: count(documentXml, /<a:blip\b[^>]*\br:link="/g) },
    shapes: { total: drawings.filter(d => d.kind === 'shape').length - charts, textBoxes: drawings.filter(d => d.kind === 'textbox').length, lines: drawings.filter(d => d.kind === 'line').length, groups: drawings.filter(d => d.kind === 'group').length },
    charts: { total: charts, parts: names.filter(n => /^word\/charts\/chart\d*\.xml$/.test(n)).length, embeddedWorkbooks: names.filter(n => /^word\/embeddings\/[^/]+\.xlsx$/.test(n)).length },
    media: { parts: names.filter(n => /^word\/media\//.test(n)).length, imageRelationships: count(relsXml, /relationships\/image"/g), externalRelationships: count(relsXml, /TargetMode="External"/g) },
    tabCharacters: count(documentXml, /<w:tab\s*\/>/g), pageBreaks: count(documentXml, /<w:br\b[^>]*w:type="page"/g),
    pageSizes: sizes, pictureExtents: one ? extents : extents.map(e => ({ ...e, coverageOfPage: null, reason: sizes.length ? 'PAGE_SIZE_VARIES_BY_SECTION' : 'PAGE_SIZE_NOT_DECLARED' })),
    picturesCoveringPage: extents.filter(e => e.coverageOfPage !== null && e.coverageOfPage >= th.fullPageCoverage).map(e => e.bodyIndex), bodyTextByIndex: Object.fromEntries(body.map(e => [e.index, !!String(e.text || '').trim()])),
  };
}

// ---- the RENDER side: the page indicators ---------------------------------------------------------------------------------------------------------------------------------------------------------
/**
 * pageIndicators({ page, frame, wordCount, svg, docxPage, unpairedRenderImages }, census, th) -> one page of the answer.
 *   NO_TEXT_LAYER                     the render has 0 words on the page (pdftotext -bbox)
 *   FULL_PAGE_RASTER                  an image is painted over >= th.fullPageCoverage of the page frame (resolved from the SVG, `rasterPaintsOfSvg`)
 *   TEXT_LAYER_PRESENT_UNDER_RASTER   FULL_PAGE_RASTER and words > 0   (the NEGATIVE control: a background picture with real text on top)
 *   PICTURE_ONLY_PAGE_IN_DOCX         NO_TEXT_LAYER, the #456 pairing places no element WITH TEXT on the page, and the stored census holds a picture whose extent covers the page
 *   RENDER_IMAGE_UNEXPLAINED          the page paints more images than the #456 pairing placed pictures on it (the pairing of a page-sized picture fails: `NOT_RENDERED`)
 * `flattening`: INDICATED iff NO_TEXT_LAYER and FULL_PAGE_RASTER; NOT_INDICATED iff the page has words, or the raster was read and none covers the page; UNOBSERVABLE:<reason> when the SVG / frame could not be read or a pattern-filled shape of page size holds no readable image.
 */
function pageIndicators({ page, frame, wordCount, svg, docxPage = null, unpairedRenderImages = 0 }, census, th = DEFAULT_THRESHOLDS) {
  const raster = rasterPaintsOfSvg(svg, frame);
  const out = { page, frame: isObj(frame) ? { widthPt: frame.widthPt, heightPt: frame.heightPt } : null, text: { wordCount: Number.isInteger(wordCount) ? wordCount : null, status: !Number.isInteger(wordCount) ? 'UNOBSERVABLE:WORD_COUNT_MISSING' : wordCount > 0 ? 'PRESENT' : 'ABSENT' }, rasters: [], indicators: [] };
  if (!raster.ok) return { ...out, flattening: `UNOBSERVABLE:${raster.reason}`, basis: [`raster: ${raster.reason}`] };
  out.rasters = raster.paints.map(p => ({ via: p.via, imagePx: p.imagePx, visibleBboxPt: p.visibleBboxPt, coverageOfPage: p.coverageOfPage }));
  if (raster.unresolved.length) out.unresolvedPaints = raster.unresolved;
  const maxCov = raster.paints.reduce((m, p) => Math.max(m, p.coverageOfPage), 0); out.maxRasterCoverage = r3(maxCov);
  const noText = out.text.status === 'ABSENT'; const full = maxCov >= th.fullPageCoverage;
  const ind = [];
  if (noText) ind.push('NO_TEXT_LAYER');
  if (full) ind.push('FULL_PAGE_RASTER');
  if (full && out.text.status === 'PRESENT') ind.push('TEXT_LAYER_PRESENT_UNDER_RASTER');
  const idx = docxPage && Array.isArray(docxPage.elements) ? docxPage.elements : null;
  // without the #456 pairing (`docxPage` null) a page with NO words holds no text element by construction (the pairing is text-based), so the count is 0 there and unknown (null) on a page with words
  const textElementsOnPage = idx ? idx.filter(i => census && census.ok && census.bodyTextByIndex[i] === true).length : (noText ? 0 : null);
  if (noText && textElementsOnPage === 0 && census && census.ok && census.picturesCoveringPage.length > 0) ind.push('PICTURE_ONLY_PAGE_IN_DOCX');
  const paired = docxPage && Array.isArray(docxPage.pictures) ? docxPage.pictures.length : 0;
  const pairingKnown = isObj(docxPage); out.docxPairing = pairingKnown ? 'USED' : 'NOT_USED';
  if ((pairingKnown && raster.paints.length > paired) || (Number.isInteger(unpairedRenderImages) && unpairedRenderImages > 0)) ind.push('RENDER_IMAGE_UNEXPLAINED');
  out.indicators = ind; out.docxElementsOnPage = idx ? idx.length : null; out.docxTextElementsOnPage = textElementsOnPage;
  const unresolvedBig = (raster.unresolved || []).some(u => u.paintedBboxPt && area(u.paintedBboxPt) >= th.fullPageCoverage * frame.widthPt * frame.heightPt);
  if (noText && full) { out.flattening = 'INDICATED'; out.basis = ['NO_TEXT_LAYER', 'FULL_PAGE_RASTER']; }
  else if (out.text.status === 'PRESENT') { out.flattening = 'NOT_INDICATED'; out.basis = ['the render has a text layer on the page']; }
  else if (unresolvedBig) { out.flattening = 'UNOBSERVABLE:PAINT_NOT_RESOLVED'; out.basis = ['a pattern-filled shape of page size holds no readable image']; }
  else if (out.text.status === 'ABSENT') { out.flattening = 'NOT_INDICATED'; out.basis = ['no text layer, but no image covers the page']; }
  else { out.flattening = `UNOBSERVABLE:${out.text.status.slice('UNOBSERVABLE:'.length)}`; out.basis = ['the word count of the page is missing']; }
  return out;
}

/** the named NOT_MEASURED cases that hold for the whole answer: stated whenever they CAN apply, never as a finding */
function notMeasuredOf(census, pages) {
  const out = [];
  const anyRaster = (pages || []).some(p => Array.isArray(p.rasters) && p.rasters.length > 0) || (census && census.ok && census.pictures.total > 0);
  if (anyRaster) out.push({ what: 'TEXT_IN_RASTER', reason: 'text drawn inside a picture is not read (no OCR); a page with a text layer AND a picture can carry more text inside the picture' });
  out.push({ what: 'FAKED_TABLE', reason: 'only a w:tbl is counted as a table; a table built with tab stops, spaces or drawn rules is not recognised', ...(census && census.ok ? { tabCharacters: census.tabCharacters } : {}) });
  if (census && census.ok && census.shapes.total + census.shapes.textBoxes > 0) out.push({ what: 'PICTURE_FILL_SHAPE', reason: 'a shape whose fill is a picture is counted as a shape; the editability of its fill is not read' });
  out.push({ what: 'UNSAVED_EDITOR_STATE', reason: 'the census and the render are of the SAVED bytes' });
  return out;
}

/** assemble({ census, pages: [pageIndicators input], th }) -> { ok, census, pages, notMeasured, thresholds, limits } -- the pure result the handler (U1b) wraps */
function assemble({ census, pages, th = DEFAULT_THRESHOLDS }) {
  const rendered = (pages || []).map(p => pageIndicators(p, census, th));
  return { ok: true, census, pages: rendered, notMeasured: notMeasuredOf(census, rendered), thresholds: { ...th },
    limits: ['A_COVERAGE_IS_THE_VISIBLE_AREA_OF_THE_IMAGE_RECTANGLE_OVER_THE_PAGE_FRAME_RESOLVED_FROM_THE_RENDER_SVG', 'FLATTENING_IS_A_STRICT_CONJUNCTION_OF_NO_TEXT_LAYER_AND_FULL_PAGE_RASTER_NOT_A_VERDICT', 'THE_THRESHOLD_IS_A_START_VALUE_THE_MEASURED_COVERAGE_IS_ALWAYS_REPORTED_NEXT_TO_IT', 'TEXT_IN_A_PICTURE_AND_A_TABLE_BUILT_WITHOUT_W_TBL_ARE_NOT_MEASURED', ...(rendered.some(p => p.docxPairing === 'USED') ? [] : ['RENDER_IMAGE_UNEXPLAINED_NEEDS_THE_456_PAIRING_AND_IS_NOT_REPORTED_WITHOUT_IT'])] };
}

module.exports = { DEFAULT_THRESHOLDS, rasterPaintsOfSvg, pageSizesOf, censusOf, pageIndicators, notMeasuredOf, assemble };
