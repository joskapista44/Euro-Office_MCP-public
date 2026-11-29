'use strict';

/**
 * GH #456 U2 (design: docs/GH456-U0-DOCX-RENDERED-PAGE-INDEX-AND-OBJECT-BOXES-DESIGN-20261124.md sections 2, 4, 5): `docx_rendered_objects` -- the HANDLER. A SAVED docx (by Nextcloud fileId) is rendered through ROUTE_II ONCE (`acquirePdf`, which also returns the package bytes since #452 U2); the render is read IN-PROCESS on those PDF bytes by the landed
 * #435 word boxes (`pdftotext -bbox`), the #436 inventory handler (images and vector paths) and the #437 handler (the tables for the #452 pairing core); the package's own `word/document.xml` / headers / footers / footnotes -- the SAME bytes the render was made from -- are read by the U1 body reader; the U1 pairing core pairs
 * them. The TABLE elements take their pages and boxes from the #452 pairing (`docx_table_render_geometry` core), not from tokens. READ-ONLY: the document is never edited and no PDF is written; the only write is an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud). NOT registered (U3).
 *
 * The geometry is the RENDERED INK of THIS engine at THIS render, in PDF points, top-left origin, y down, the page-media frame -- not a property of the document, and not the engine's paragraph frame. A page the graphics core could not read (`NOT_EXTRACTED:*`) or a page with no text layer is NAMED in
 * `renderUnavailablePages`, and what it would have carried is `RENDER_UNAVAILABLE`, never a guess.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { parseBboxXml } = require('./pdf-word-bbox.cjs');
const { resolveThresholds: resolveGeoThresholds } = require('./pdf-table-geometry.cjs');
const { tableGeometry, INLINE_MAX_BYTES } = require('./pdf-table-geometry-tool.cjs');
const { graphicsInventory } = require('./pdf-graphics-inventory-tool.cjs');
const { bodyOf, readFurniture, marginsOf } = require('./docx-body-structure.cjs');
const { layoutOf } = require('./docx-furniture-layout.cjs');
const { docxTablesOf } = require('./docx-table-structure.cjs');
const { pairDocxTables, BOUNDS: TABLE_BOUNDS, resolveThresholds: resolveTableThresholds } = require('./docx-table-render-geometry.cjs');
const { pairRendered, BOUNDS: OBJECT_BOUNDS, resolveThresholds: resolveObjectThresholds } = require('./docx-rendered-objects.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, createPdfReadCtx, brokerProblem, engineOf, pathProblem, listArg, popplerUnreadableOr: malformedOr } = require('./pdf-read-common.cjs');

const MAX_ELEMENT_SELECTION = 1000; // (start) the `elements` list; a document with more body children is read whole
const UNPAIRED_WORDS_INLINE = 40;   // (start) how many unpaired render words stay in an inline answer (the count is always whole)
const KINDS = Object.freeze(['paragraph', 'table', 'sdt', 'picture', 'drawing']);
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');
const r2 = v => Math.round(v * 100) / 100;

/** `thresholds` -> three layers, each bounded by ITS owner: the object pairing, the #452 table pairing, the landed #437 table detection (an unknown key is named by the last) */
function thresholdsArg(overrides) {
  if (overrides === undefined || overrides === null) overrides = {};
  if (!isObject(overrides)) return bad('thresholds must be an object');
  const obj = {}; const tab = {}; const geo = {};
  for (const [k, val] of Object.entries(overrides)) (Object.prototype.hasOwnProperty.call(OBJECT_BOUNDS, k) ? obj : Object.prototype.hasOwnProperty.call(TABLE_BOUNDS, k) ? tab : geo)[k] = val;
  const o = resolveObjectThresholds(obj); if (!o.ok) return bad(o.reason);
  const t = resolveTableThresholds(tab); if (!t.ok) return bad(t.reason);
  const g = resolveGeoThresholds(geo); if (!g.ok) return bad(g.reason);
  return { ok: true, objectThresholds: o.thresholds, tableThresholds: t.thresholds, geoThresholds: g.thresholds, geoOverrides: geo };
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'kinds', 'elements', 'thresholds', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const kinds = listArg(args.kinds, 'kinds', KINDS.length, (k, i, a) => (!KINDS.includes(k) ? `kinds must be among ${KINDS.join(', ')}` : a.indexOf(k) !== i ? 'kinds must be unique' : null)); if (!kinds.ok) return kinds;
  const elements = listArg(args.elements, 'elements', MAX_ELEMENT_SELECTION, (n, i, a) => (!Number.isInteger(n) || n < 0 ? 'elements must be integers >= 0' : i > 0 && n <= a[i - 1] ? 'elements must be ascending and unique' : null)); if (!elements.ok) return elements;
  const th = thresholdsArg(args.thresholds); if (!th.ok) return th;
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, kinds: kinds.list, elements: elements.list, objectThresholds: th.objectThresholds, tableThresholds: th.tableThresholds, geoThresholds: th.geoThresholds, geoOverrides: th.geoOverrides, target };
}

/** the #435 word boxes of every page of the render, through the ctx poppler (a scripted poppler can stand in) -> { ok, pages:[{ words }] } | a refusal */
async function readWordPages(ctx, bytes, pageCount) {
  const built = await ctx.poppler.withTempPdf(bytes, async file => { const r = await ctx.poppler.run('pdftotext', ['-bbox', file, '-']); return r.ok ? { ok: true, stdout: r.stdout } : malformedOr(r, 'pdftotext'); });
  if (built.ok === false) return built;
  const pages = parseBboxXml(built.stdout).pages;
  return pages.length === pageCount ? { ok: true, pages } : refuse('VALIDATE', 'PDF_MALFORMED', `pdftotext answered ${pages.length} pages for ${pageCount}`);
}

/** the table element's pages and boxes from the #452 pairing (a PAIRED / PAIRED_SPILLS / PARTIAL table has cell fragments; an UNPAIRED one keeps its status and flags and NO box) */
function delegateTable(el, tab) {
  const byPage = new Map();
  for (const c of tab.cells || []) for (const f of c.fragments || []) { if (!byPage.has(f.page)) byPage.set(f.page, []); byPage.get(f.page).push(f.bboxPt); }
  const fragments = [...byPage.entries()].sort((a, b) => a[0] - b[0]).map(([page, boxes]) => ({ page, bboxPt: [Math.min(...boxes.map(b => b[0])), Math.min(...boxes.map(b => b[1])), Math.max(...boxes.map(b => b[2])), Math.max(...boxes.map(b => b[3]))].map(r2), lines: null }));
  return { ...el, status: tab.status, fragments, lines: null, flags: [...new Set([...el.flags.filter(f => f !== 'TEXT_MISMATCH'), ...tab.flags])], confidence: { level: tab.confidence, basis: tab.confidenceBasis || [] }, table: { tableIndex: tab.index, key: tab.key, via: 'docx_table_render_geometry core' } };
}

/** the render pages in the pairing shape + the pages the read could not cover (a page the graphics core refused, a page with no text layer) -- shared with docx_rendered_lines */
function renderPagesOf(words, inv) {
  const unavailable = [];
  const pages = words.map((w, i) => {
    const ip = inv[i] || { status: 'MISSING', elements: [] }; const els = ip.status === 'EXTRACTED' ? ip.elements || [] : [];
    if (ip.status !== 'EXTRACTED') unavailable.push({ page: i + 1, status: ip.status });
    else if (!w.words.length) unavailable.push({ page: i + 1, status: 'NO_TEXT_LAYER' });
    // GH #456 follow-up: the DS paints a picture as a JPEG through a PATTERN (a pattern-filled <path> / <rect>, NOT an <image>/<use>); the inventory resolves it (`patternImages`, internal option) and the picture is an IMAGE here, at the size of the IMAGE (what the DOCX extent is compared with). The pattern-filled path that IS that picture is not a shape.
    const pat = ip.status === 'EXTRACTED' && Array.isArray(ip.patternImages) ? ip.patternImages : [];
    const near = (a, b) => Array.isArray(a) && Array.isArray(b) && a.length === 4 && a.every((v, k) => Math.abs(v - b[k]) <= 0.05);
    const isPictureOnly = e => pat.some(q => e.type === 'path' && e.fill && e.fill.paint === 'pattern' && near(e.bboxPt, q.paintedBboxPt));
    return { page: i + 1, ...(ip.status === 'EXTRACTED' && ip.frame && ip.frame.heightPt > 0 ? { heightPt: ip.frame.heightPt } : {}), words: w.words, images: [...els.filter(e => e.type === 'image').map(e => ({ bboxPt: e.bboxPt, order: e.order })), ...pat.map(q => ({ bboxPt: q.imageBboxPt, order: q.order }))].sort((a, b) => a.order - b.order), paths: els.filter(e => e.type !== 'image' && !isPictureOnly(e)).map(e => ({ bboxPt: e.bboxPt, shape: e.shape, closed: e.closed, order: e.order })) };
  });
  return { pages, unavailable };
}

/**
 * assemble({ v, src, body, furniture, docxTables, words, inv, tgPages, engine }) -> the contract result | a refusal. PURE: the validated request, the acquirePdf answer, the package structure, the word pages, the #436 inventory pages and the #437 pages come in, plain objects go out.
 * The pairing runs on EVERY element; the selection (`kinds` / `elements`) only narrows what is reported.
 */
function assemble({ v, src, body, furniture, docxTables, words, inv, tgPages, engine, margins = null, layout = null }) {
  if (v.elements && v.elements[v.elements.length - 1] >= body.length) return bad(`the document has ${body.length} body element(s) (indexes 0..${Math.max(0, body.length - 1)}); elements names ${v.elements[v.elements.length - 1]}`);
  const { pages, unavailable } = renderPagesOf(words, inv);
  const core = pairRendered({ elements: body, furniture, pages, thresholds: v.objectThresholds, margins, layout });
  const t452 = pairDocxTables({ docxTables, renderPages: tgPages.map(p => ({ page: p.page, tables: p.tables || [], textColumns: p.textColumns || [] })), thresholds: v.tableThresholds });
  const tableEls = body.filter(e => e.kind === 'table'); let ord = 0;
  const flagUnavailable = x => (unavailable.length && (x.status === 'UNPAIRED' || x.status === 'PARTIAL' || x.status === 'AMBIGUOUS') ? { ...x, flags: [...new Set([...(x.flags || []), 'RENDER_UNAVAILABLE'])] } : x);
  const elements = core.elements.map(el => { if (el.kind !== 'table') return flagUnavailable(el); const tab = tableEls.length === docxTables.length ? t452.tables[ord] : null; ord += 1; return tab ? flagUnavailable(delegateTable(el, tab)) : flagUnavailable({ ...el, status: 'UNPAIRED', fragments: [], lines: null, flags: [...new Set([...el.flags.filter(f => f !== 'CELLS_DELEGATED_TO_452'), 'TABLE_INDEX_UNRESOLVED'])], confidence: { level: 'LOW', basis: ['the body reader and the table reader count a different number of top-level tables: the table cannot be tied to its #452 pairing'] } }); });
  const keepEl = e => !v.elements || v.elements.includes(e); const keepKind = k => !v.kinds || v.kinds.includes(k);
  return {
    ok: true, fileId: v.fileId, sourceKind: 'docx', sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, ...(src.engine ? { renderEngine: src.engine } : {}), pageCount: src.pageCount, unit: 'pt', frame: 'media',
    thresholdsEffective: { ...v.geoThresholds, ...v.tableThresholds, ...v.objectThresholds }, engine, bodyElementCount: body.length, renderUnavailablePages: unavailable,
    pageIndex: core.pageIndex, elements: elements.filter(e => keepEl(e.index) && keepKind(e.kind)),
    pictures: keepKind('picture') ? core.pictures.filter(p => keepEl(p.element)).map(flagUnavailable) : [], drawings: keepKind('drawing') ? core.drawings.filter(d => keepEl(d.element)).map(flagUnavailable) : [],
    // GH #448 U1b: the rendered overlap map -- narrowed by `kinds` (a selection without picture / drawing reports none) and by `elements` (a pair is kept when EITHER member is a selected element); the left-out objects are NAMED
    overlaps: (v.kinds && !v.kinds.includes('picture') && !v.kinds.includes('drawing') ? [] : core.overlaps.filter(o => !v.elements || v.elements.includes(o.a.element) || v.elements.includes(o.b.element))), overlapsNotCompared: core.overlapsNotCompared, overlapsTruncated: core.overlapsTruncated,
    furniture: core.furniture, unpairedRenderWords: { count: core.unpairedRenderWords.length, words: core.unpairedRenderWords }, unpairedRenderImages: core.unpairedRenderImages,
    limits: ['ELEMENT_KEYS_STABLE_ONLY_FOR_THESE_BYTES_AND_ENGINE', 'POSITIONS_ARE_THE_RENDERED_INK_OF_THIS_ENGINE_NOT_THE_PARAGRAPH_FRAME', 'EVIDENCE_IS_NAMED_PER_ITEM_NEVER_A_GUESSED_BOX', 'OVERLAP_IS_THE_RENDERED_BOX_INTERSECTION_NOT_THE_INK', 'TEXT_COVER_NOT_MEASURED'],
  };
}

/** the answer that stays inline when the full result went to `target.path` */
const reducedEl = e => ({ index: e.index, kind: e.kind, status: e.status, confidence: e.confidence, flags: e.flags, pages: e.fragments.map(f => f.page), ...(e.table ? { table: e.table } : {}) });
const inlineOf = r => ({ ...r, elements: r.elements.map(reducedEl), unpairedRenderWords: { count: r.unpairedRenderWords.count, words: r.unpairedRenderWords.words.slice(0, UNPAIRED_WORDS_INLINE) } });

async function docxRenderedObjects(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  if (src.sourceKind !== 'docx') return refuse('VALIDATE', 'SOURCE_NOT_DOCX', 'the fileId points at a PDF: there is no DOCX body to pair; pdf_page_geometry / pdf_table_geometry read a PDF');
  const body = bodyOf(src.sourceBytes); const docxTables = docxTablesOf(src.sourceBytes);
  if (!body || !docxTables) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', 'word/document.xml is missing or not a balanced body structure; nothing is read partially');
  const limit = checkPageLimit(src.pageCount, null, ctx.limits.maxPages); if (limit) return limit;
  const furniture = readFurniture(src.sourceBytes);

  // the landed handlers read the render IN-PROCESS: their source is the PDF bytes acquirePdf already produced (no second source read, no second render), and their inline cap is lifted -- THIS handler owns the cap
  const renderCtx = { ...ctx, ncSource: { readPackage: async () => ({ ok: true, bytes: src.bytes }) }, limits: { ...ctx.limits, inlineMaxBytes: Number.MAX_SAFE_INTEGER, includePatternImages: true } };
  const ww = await readWordPages(ctx, src.bytes, src.pageCount); if (!ww.ok) return ww;
  const inv = await graphicsInventory(renderCtx, { fileId: v.fileId, box: 'media' }); if (!inv.ok) return inv;
  const tg = await tableGeometry(renderCtx, { fileId: v.fileId, box: 'media', ...(Object.keys(v.geoOverrides).length ? { thresholds: v.geoOverrides } : {}) }); if (!tg.ok) return tg;
  const engine = { ...tg.engine, pdftotext: await engineOf(ctx.poppler, 'pdftotext'), ...(inv.engine && inv.engine.pdfimages ? { pdfimages: inv.engine.pdfimages } : {}) };

  const result = assemble({ v, src, body, furniture, docxTables, words: ww.pages, inv: inv.pages, tgPages: tg.pages, engine, margins: marginsOf(src.sourceBytes), layout: layoutOf(src.sourceBytes) });
  if (!result.ok) return result;
  const inlineCap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) {
    const shown = { ...result, unpairedRenderWords: { count: result.unpairedRenderWords.count, words: result.unpairedRenderWords.words.slice(0, UNPAIRED_WORDS_INLINE) } };
    const size = Buffer.byteLength(JSON.stringify(shown));
    return size > inlineCap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${inlineCap}; pass target.path (a new local .json file) to receive the full result`, { size }) : shown;
  }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...inlineOf(result), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a SAVED docx (a PDF is refused: there is no DOCX body to pair)' },
    kinds: { type: 'array', minItems: 1, maxItems: KINDS.length, items: { enum: [...KINDS] }, description: 'Optional filter of what is REPORTED (paragraph | table | sdt | picture | drawing); default all. The pairing always runs on the whole body' },
    elements: { type: 'array', minItems: 1, maxItems: MAX_ELEMENT_SELECTION, items: { type: 'integer', minimum: 0 }, description: 'Optional 0-based body-child indexes (the docx_read order), ascending and unique; default all' },
    thresholds: { type: 'object', description: 'Optional bounded overrides: the object pairing (sizePt, containPt, arrowPt), the table pairing (columnTolPt, regionTolPt) and the #437 table-detection thresholds; the effective values are always echoed' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createDocxRenderedObjectsTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createDocxRenderedObjectsTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'READ-ONLY: for a SAVED docx (by Nextcloud fileId) report the page and the bounding box (PDF points) of each BODY ELEMENT -- paragraphs (with spill fragments), tables (through the docx_table_render_geometry pairing), pictures and drawings (shapes, lines, text boxes, groups) -- as the RENDER of the same bytes draws them, '
      + 'with a page index, a categorical confidence with its basis, and named flags (identical text paired by order only, a list label / a field / a footnote mark / a tab leader the render draws differently, a drawing paired by size only or by its text anchor, a picture paired among equal sizes). '
      + 'The geometry is the RENDERED INK of THIS engine at THIS render, not the paragraph frame and not a property of the document; an unsaved editor state is invisible; an element that cannot be paired gets its status and evidence, never a guessed box, and a page the render read could not cover is named (RENDER_UNAVAILABLE). '
      + 'Per page the page index also carries `pageNumber` (GH #424): the number the render PRINTED in the footer / header PAGE field next to the number the saved package PREDICTS (section start + stored pgNumType start / format), with `equal` -- two readings compared, never a verdict. '
      + 'GH #448: `overlaps` lists the paired pictures / drawings whose rendered boxes overlap (area pt^2, the share of each, the one the render paints later, the one the stored stacking -- behindDoc layer, then relativeHeight -- puts on top, and whether they agree); an ambiguous object is named in `overlapsNotCompared`, never guessed; text cover is not measured. '
      + 'The document is never edited; writes only an optional NEW local .json.',
    inputSchema: INPUT_SCHEMA,
    handler: args => docxRenderedObjects(ctx, args),
  };
}

module.exports = { createDocxRenderedObjectsTool, docxRenderedObjects, validateRequest, assemble, delegateTable, renderPagesOf, readWordPages, MAX_ELEMENT_SELECTION, UNPAIRED_WORDS_INLINE };
