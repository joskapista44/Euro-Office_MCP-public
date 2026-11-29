'use strict';

// GH #463 U1a: the pure core of `docx_editable_objects`, tested on the REAL DS render of the U0b capture (test/fixtures/gh463-editable-objects/): the census of the stored package, the raster placements resolved from the render SVG, the page indicators and the strict
// `flattening` conjunction. The negatives are fixtures too (a page with text, a document with no picture, a picture the DS did not draw).

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const E = require('../../src/server/docx-editable-objects.cjs');

const FIX = path.join(__dirname, '..', 'fixtures', 'gh463-editable-objects');
const KEYS = ['native', 'flat1', 'flat_anchor', 'bg_text', 'mixed', 'partial', 'text_in_raster', 'fake_table', 'linked'];
const read = (k, f) => fs.readFileSync(path.join(FIX, k, f), 'utf8');
const load = k => {
  const r = JSON.parse(read(k, 'render.json'));
  const census = E.censusOf({ documentXml: read(k, 'document.xml'), relsXml: read(k, 'document.xml.rels'), partNames: read(k, 'parts.txt').split('\n').filter(Boolean) });
  const pages = r.pages.map(p => ({ page: p.page, frame: p.frame, wordCount: p.wordCount, svg: read(k, `p${p.page}.svg`), docxPage: r.pageIndex.find(x => x.page === p.page), unpairedRenderImages: r.unpairedRenderImages.length }));
  return { census, pages, answer: E.assemble({ census, pages }), r };
};
const D = Object.fromEntries(KEYS.map(k => [k, load(k)]));
const flat = (k, page = 1) => D[k].answer.pages.find(p => p.page === page);

test('the census of the SAVED package: native (the engine\'s own shape and chart after the product writes), counts only', () => {
  const c = D.native.census;
  assert.equal(c.ok, true); assert.equal(c.tables.total, 1); assert.equal(c.pictures.total, 1); assert.equal(c.pictures.inline, 1); assert.equal(c.pictures.anchored, 0);
  assert.equal(c.shapes.total, 1, 'the chart is NOT counted as a shape (the body reader files it under `shape`; the raw chart graphicData is counted apart)'); assert.equal(c.charts.total, 1); assert.equal(c.charts.parts, 1); assert.equal(c.charts.embeddedWorkbooks, 1);
  assert.equal(c.paragraphs.total, c.paragraphs.withText + c.paragraphs.empty); assert.ok(c.paragraphs.withText >= 4);
  assert.deepEqual(c.pageSizes.map(s => [s.wTwips, s.hTwips]), [[12240, 15840]]);
});

test('the census of the picture documents: flat1 (inline, page-sized), bg_text (behindDoc), mixed (two page breaks), partial (extent 0.60), linked (external relationship)', () => {
  assert.deepEqual(D.flat1.census.picturesCoveringPage, [0]); assert.equal(D.flat1.census.pictureExtents[0].coverageOfPage, 1); assert.equal(D.flat1.census.paragraphs.withText, 0);
  assert.equal(D.flat_anchor.census.pictures.anchored, 1); assert.equal(D.flat_anchor.census.pictures.behindText, 0);
  assert.equal(D.bg_text.census.pictures.anchored, 1); assert.equal(D.bg_text.census.pictures.behindText, 1); assert.equal(D.bg_text.census.paragraphs.withText, 4);
  assert.equal(D.mixed.census.pageBreaks, 2); assert.deepEqual(D.mixed.census.picturesCoveringPage, [2]);
  assert.ok(Math.abs(D.partial.census.pictureExtents[0].coverageOfPage - 0.601) < 0.002); assert.deepEqual(D.partial.census.picturesCoveringPage, []);
  assert.equal(D.linked.census.pictures.linked, 1); assert.equal(D.linked.census.media.externalRelationships, 1); assert.equal(D.linked.census.pictures.total, 1);
});

test('NEGATIVE controls of the census: a document with no picture counts none; a pure-text document has no w:tbl, and the tab-stop "table" is reported only as tab characters', () => {
  assert.equal(D.fake_table.census.pictures.total, 0); assert.equal(D.fake_table.census.tables.total, 0); assert.ok(D.fake_table.census.tabCharacters >= 6);
  assert.equal(D.fake_table.census.picturesCoveringPage.length, 0); assert.equal(D.native.census.pictures.behindText, 0);
});

test('the census names what it cannot say: no body -> not ok; two section sizes -> no coverage, named; no w:pgSz -> PAGE_SIZE_NOT_DECLARED', () => {
  assert.deepEqual(E.censusOf({}), { ok: false, reason: 'DOCUMENT_XML_MISSING' }); assert.equal(E.censusOf({ documentXml: '<w:document/>' }).ok, false);
  const pic = '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="7772400" cy="10058400"/><wp:docPr id="1" name="x"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  const two = E.censusOf({ documentXml: `<w:document><w:body>${pic}<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>` });
  assert.equal(two.ok, true); assert.equal(two.pictureExtents[0].coverageOfPage, null); assert.equal(two.pictureExtents[0].reason, 'PAGE_SIZE_VARIES_BY_SECTION'); assert.deepEqual(two.picturesCoveringPage, []);
  const none = E.censusOf({ documentXml: `<w:document><w:body>${pic}</w:body></w:document>` }); assert.equal(none.pictureExtents[0].reason, 'PAGE_SIZE_NOT_DECLARED'); assert.deepEqual(E.pageSizesOf('<w:body/>'), []);
});

test('the raster placement resolved from the REAL render SVG: the page-sized picture the DS paints through a PATTERN is a full-page paint; the small clipped picture is a direct image; a text page has none', () => {
  const cov = (k, page = 1) => { const p = D[k].pages.find(x => x.page === page); return E.rasterPaintsOfSvg(p.svg, p.frame).paints.map(x => [x.via, x.coverageOfPage]); };
  assert.deepEqual(cov('flat1'), [['pattern', 1]]); assert.deepEqual(cov('flat_anchor'), [['pattern', 1]]); assert.deepEqual(cov('bg_text'), [['pattern', 1]]); assert.deepEqual(cov('mixed', 2), [['pattern', 1]]);
  assert.deepEqual(cov('partial'), [['pattern', 0.602]]);
  assert.deepEqual(cov('text_in_raster'), [['image', 0.051]]);
  assert.deepEqual(cov('native'), [['pattern', 0.011]], 'the 1 in picture is a 144 x 144 pattern TILE: the copy that lies on the page is found, not the base tile');
  for (const [k, p] of [['mixed', 1], ['mixed', 3], ['fake_table', 1], ['linked', 1]]) assert.deepEqual(cov(k, p), [], `${k} page ${p} has no raster`);
  const g = E.rasterPaintsOfSvg(D.flat1.pages[0].svg, D.flat1.pages[0].frame); assert.deepEqual(g.paints[0].visibleBboxPt, [0, 0, 612, 792]); assert.equal(g.imageCount, 1);
});

test('the placement is exact to the document: the partial picture lands on the 540 x 540 pt square the document asks for (7.5 in) at the page offset (36, 108)', () => {
  const p = D.partial.pages[0]; const r = E.rasterPaintsOfSvg(p.svg, p.frame); assert.deepEqual(r.paints[0].visibleBboxPt, [36, 108, 576, 648]); assert.deepEqual(r.paints[0].imagePx, [612, 792]);
});

test('rasterPaintsOfSvg names its failures: no svg, no frame; a pattern with no image is UNRESOLVED (never dropped, never a raster)', () => {
  assert.deepEqual(E.rasterPaintsOfSvg(null, { widthPt: 1, heightPt: 1 }), { ok: false, reason: 'SVG_MISSING' }); assert.deepEqual(E.rasterPaintsOfSvg('<svg/>', null), { ok: false, reason: 'FRAME_MISSING' });
  const vec = '<svg><defs><pattern id="pattern-0" patternUnits="userSpaceOnUse" x="0" y="0" width="10" height="10" patternTransform="matrix(1, 0, 0, 1, 0, 0)"><path d="M 0 0 L 5 5"/></pattern></defs><rect x="0" y="0" width="612" height="792" fill="url(#pattern-0)"/></svg>';
  const r = E.rasterPaintsOfSvg(vec, { widthPt: 612, heightPt: 792 }); assert.equal(r.ok, true); assert.deepEqual(r.paints, []); assert.equal(r.unresolved[0].reason, 'PATTERN_HAS_NO_IMAGE');
});

test('a group transform around the painted shape is composed (a rect inside <g transform> lands where the group puts it)', () => {
  const svg = '<svg><defs><image id="source-1" x="0" y="0" width="100" height="100" xlink:href="data:image/jpeg;base64,X"/><g id="source-2"><use xlink:href="#source-1" transform="matrix(1, 0, 0, 1, 0, 0)"/></g><pattern id="pattern-0" patternUnits="userSpaceOnUse" x="0" y="0" width="1000" height="1000" patternTransform="matrix(1, 0, 0, 1, 0, 0)"><use xlink:href="#source-2"/></pattern></defs><g transform="matrix(2, 0, 0, 2, 50, 60)"><rect x="0" y="0" width="100" height="100" fill="url(#pattern-0)"/></g></svg>';
  const r = E.rasterPaintsOfSvg(svg, { widthPt: 612, heightPt: 792 }); assert.deepEqual(r.paints[0].paintedBboxPt, [50, 60, 250, 260]); assert.deepEqual(r.paints[0].imageBboxPt, [50, 60, 250, 260], 'a userSpaceOnUse pattern lives in the user space of the element that uses it: the group transform applies to the image too'); assert.deepEqual(r.paints[0].visibleBboxPt, [50, 60, 250, 260]);
});

test('FLATTENING on the real capture: flat1 / flat_anchor / mixed page 2 INDICATED; every other page NOT_INDICATED -- the negative controls are fixtures, not synthetic', () => {
  assert.equal(flat('flat1').flattening, 'INDICATED'); assert.equal(flat('flat_anchor').flattening, 'INDICATED'); assert.equal(flat('mixed', 2).flattening, 'INDICATED');
  for (const [k, p] of [['bg_text', 1], ['native', 1], ['partial', 1], ['mixed', 1], ['mixed', 3], ['text_in_raster', 1], ['fake_table', 1], ['linked', 1]]) assert.equal(flat(k, p).flattening, 'NOT_INDICATED', `${k} p${p}`);
  assert.deepEqual(flat('flat1').basis, ['NO_TEXT_LAYER', 'FULL_PAGE_RASTER']);
});

test('the indicators page by page: TEXT_LAYER_PRESENT_UNDER_RASTER only on the background-picture page; PICTURE_ONLY_PAGE_IN_DOCX only on the three flat pages; NO_TEXT_LAYER only where the render has 0 words', () => {
  const has = (k, p, i) => flat(k, p).indicators.includes(i);
  const all = KEYS.flatMap(k => D[k].answer.pages.map(p => [k, p.page]));
  assert.deepEqual(all.filter(([k, p]) => has(k, p, 'TEXT_LAYER_PRESENT_UNDER_RASTER')), [['bg_text', 1]]);
  assert.deepEqual(all.filter(([k, p]) => has(k, p, 'PICTURE_ONLY_PAGE_IN_DOCX')), [['flat1', 1], ['flat_anchor', 1], ['mixed', 2]]);
  assert.deepEqual(all.filter(([k, p]) => has(k, p, 'NO_TEXT_LAYER')), [['flat1', 1], ['flat_anchor', 1], ['mixed', 2]]);
  assert.deepEqual(all.filter(([k, p]) => has(k, p, 'FULL_PAGE_RASTER')), [['flat1', 1], ['flat_anchor', 1], ['bg_text', 1], ['mixed', 2]]);
});

test('RENDER_IMAGE_UNEXPLAINED is the measured gap of the landed pairing: it fires on every page whose raster is PATTERN-painted (the #456 pairing places none of them) and NOT on the directly drawn picture', () => {
  const un = KEYS.flatMap(k => D[k].answer.pages.filter(p => p.indicators.includes('RENDER_IMAGE_UNEXPLAINED')).map(p => `${k}:${p.page}`));
  assert.deepEqual(un.sort(), ['bg_text:1', 'flat1:1', 'flat_anchor:1', 'mixed:2', 'native:1', 'partial:1']);
  assert.equal(flat('text_in_raster').indicators.includes('RENDER_IMAGE_UNEXPLAINED'), false, 'the directly drawn picture IS paired by the landed tools');
});

test('the threshold is evidenced by the capture: the full-page paints measure 1.000, the largest non-full paint 0.602 -- 0.90 separates them; the measured coverage is ALWAYS reported next to the boolean', () => {
  const covs = KEYS.flatMap(k => D[k].answer.pages.map(p => [`${k}:${p.page}`, p.maxRasterCoverage]));
  assert.deepEqual(covs.filter(([, c]) => c >= E.DEFAULT_THRESHOLDS.fullPageCoverage).map(([n]) => n).sort(), ['bg_text:1', 'flat1:1', 'flat_anchor:1', 'mixed:2']);
  assert.equal(Math.max(...covs.filter(([, c]) => c < E.DEFAULT_THRESHOLDS.fullPageCoverage).map(([, c]) => c)), 0.602);
  for (const p of D.partial.answer.pages) assert.equal(p.maxRasterCoverage, 0.602);
  assert.equal(E.DEFAULT_THRESHOLDS.fullPageCoverage, 0.9);
});

test('the threshold is a bounded caller value and the comparison is >= : 0.5 makes the 0.602 paint FULL_PAGE_RASTER, an exact equal counts', () => {
  const p = D.partial.pages[0];
  assert.equal(E.pageIndicators(p, D.partial.census, { fullPageCoverage: 0.5 }).indicators.includes('FULL_PAGE_RASTER'), true);
  assert.equal(E.pageIndicators(p, D.partial.census, { fullPageCoverage: 0.602 }).indicators.includes('FULL_PAGE_RASTER'), true, 'equal counts');
  assert.equal(E.pageIndicators(p, D.partial.census, { fullPageCoverage: 0.603 }).indicators.includes('FULL_PAGE_RASTER'), false);
  assert.equal(E.pageIndicators(p, D.partial.census, { fullPageCoverage: 0.5 }).flattening, 'NOT_INDICATED', 'a page WITH words is never flattened, whatever the threshold');
});

test('UNOBSERVABLE is named, not guessed: no svg, no frame, no word count, a page-sized pattern with no image', () => {
  const base = D.flat1.pages[0];
  assert.equal(E.pageIndicators({ ...base, svg: null }, D.flat1.census).flattening, 'UNOBSERVABLE:SVG_MISSING');
  assert.equal(E.pageIndicators({ ...base, frame: null }, D.flat1.census).flattening, 'UNOBSERVABLE:FRAME_MISSING');
  const nw = E.pageIndicators({ ...base, wordCount: null, svg: D.text_in_raster.pages[0].svg, frame: D.text_in_raster.pages[0].frame }, D.flat1.census); assert.equal(nw.flattening, 'UNOBSERVABLE:WORD_COUNT_MISSING'); assert.equal(nw.text.status, 'UNOBSERVABLE:WORD_COUNT_MISSING');
  const vec = '<svg><defs><pattern id="pattern-0" patternUnits="userSpaceOnUse" x="0" y="0" width="10" height="10" patternTransform="matrix(1, 0, 0, 1, 0, 0)"><path d="M 0 0 L 5 5"/></pattern></defs><rect x="0" y="0" width="612" height="792" fill="url(#pattern-0)"/></svg>';
  const u = E.pageIndicators({ page: 1, frame: { widthPt: 612, heightPt: 792 }, wordCount: 0, svg: vec }, D.flat1.census); assert.equal(u.flattening, 'UNOBSERVABLE:PAINT_NOT_RESOLVED'); assert.equal(u.unresolvedPaints[0].reason, 'PATTERN_HAS_NO_IMAGE');
  const blank = E.pageIndicators({ page: 1, frame: { widthPt: 612, heightPt: 792 }, wordCount: 0, svg: '<svg><defs/></svg>' }, D.flat1.census); assert.equal(blank.flattening, 'NOT_INDICATED'); assert.deepEqual(blank.basis, ['no text layer, but no image covers the page']);
});

test('PICTURE_ONLY_PAGE_IN_DOCX needs the census: no picture covering the page in the stored package -> the indicator never fires, even on a render with no text and a full raster', () => {
  const base = D.flat1.pages[0];
  assert.equal(E.pageIndicators(base, D.flat1.census).indicators.includes('PICTURE_ONLY_PAGE_IN_DOCX'), true);
  assert.equal(E.pageIndicators(base, D.partial.census).indicators.includes('PICTURE_ONLY_PAGE_IN_DOCX'), false);
  assert.equal(E.pageIndicators(base, null).indicators.includes('PICTURE_ONLY_PAGE_IN_DOCX'), false);
  assert.equal(E.pageIndicators({ ...base, docxPage: { page: 1, elements: [0], pictures: [], drawings: [] } }, { ...D.flat1.census, bodyTextByIndex: { 0: true } }).indicators.includes('PICTURE_ONLY_PAGE_IN_DOCX'), false, 'a text element on the page');
});

test('the NAMED NOT_MEASURED cases: TEXT_IN_RASTER wherever a picture or a raster can exist, FAKED_TABLE always (with the tab count as a FACT), UNSAVED_EDITOR_STATE always; none is a finding', () => {
  const nm = k => D[k].answer.notMeasured.map(x => x.what);
  assert.ok(nm('text_in_raster').includes('TEXT_IN_RASTER')); assert.ok(nm('flat1').includes('TEXT_IN_RASTER')); assert.equal(nm('fake_table').includes('TEXT_IN_RASTER'), false, 'NEGATIVE: no picture, no raster');
  for (const k of KEYS) { assert.ok(nm(k).includes('FAKED_TABLE')); assert.ok(nm(k).includes('UNSAVED_EDITOR_STATE')); }
  assert.ok(D.fake_table.answer.notMeasured.find(x => x.what === 'FAKED_TABLE').tabCharacters >= 6); assert.ok(nm('native').includes('PICTURE_FILL_SHAPE'));
});

test('FACTS ONLY: no key of the answer names a verdict, a score or advice; the limits are named; the module is pure (no fs, no process)', () => {
  const keys = new Set(); const walk = v => { if (Array.isArray(v)) v.forEach(walk); else if (v && typeof v === 'object') for (const [k, x] of Object.entries(v)) { keys.add(k); walk(x); } };
  for (const k of KEYS) walk({ ...D[k].answer, census: { ...D[k].answer.census, bodyTextByIndex: undefined } });
  assert.deepEqual([...keys].filter(k => /verdict|score|accept|recommend|advice|should|plan/i.test(k)), []);
  assert.ok(D.flat1.answer.limits.every(l => /^[A-Z0-9_]+$/.test(l)));
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-editable-objects.cjs'), 'utf8');
  assert.equal(/require\('(node:)?(fs|child_process|net|http|https)'\)|process\./.test(src), false);
});

test('without the #456 pairing (docxPage null): PICTURE_ONLY_PAGE_IN_DOCX still rests on no words + a stored covering picture; a page WITH words never gets it; RENDER_IMAGE_UNEXPLAINED is not reported; docxPairing says NOT_USED', () => {
  const flat1 = { ...D.flat1.pages[0], docxPage: null }; const a = E.pageIndicators(flat1, D.flat1.census);
  assert.ok(a.indicators.includes('PICTURE_ONLY_PAGE_IN_DOCX')); assert.equal(a.indicators.includes('RENDER_IMAGE_UNEXPLAINED'), false); assert.equal(a.docxPairing, 'NOT_USED'); assert.equal(a.docxTextElementsOnPage, 0); assert.equal(a.flattening, 'INDICATED');
  const bg = E.pageIndicators({ ...D.bg_text.pages[0], docxPage: null }, D.bg_text.census); assert.equal(bg.indicators.includes('PICTURE_ONLY_PAGE_IN_DOCX'), false); assert.equal(bg.docxTextElementsOnPage, null);
  assert.equal(E.pageIndicators({ ...flat1, unpairedRenderImages: 2 }, D.flat1.census).indicators.includes('RENDER_IMAGE_UNEXPLAINED'), true, 'an explicit unpaired count is still reported');
  assert.equal(E.assemble({ census: D.flat1.census, pages: [flat1] }).limits.includes('RENDER_IMAGE_UNEXPLAINED_NEEDS_THE_456_PAIRING_AND_IS_NOT_REPORTED_WITHOUT_IT'), true);
  assert.equal(D.flat1.answer.limits.includes('RENDER_IMAGE_UNEXPLAINED_NEEDS_THE_456_PAIRING_AND_IS_NOT_REPORTED_WITHOUT_IT'), false, 'with the pairing the limit is absent');
});
