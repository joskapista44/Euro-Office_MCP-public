'use strict';

/**
 * GH #463 U1b (design: docs/GH463-U0-EDITABLE-OBJECT-AUDIT-DESIGN-20261124.md sections 4, 7, 9): `docx_editable_objects` -- the HANDLER. A SAVED docx (by Nextcloud fileId) is rendered through ROUTE_II ONCE (`acquirePdf`, the #459 pattern); from the stored package the object CENSUS is read,
 * on the render's PDF bytes poppler reads the page frames (`pdfinfo`), the word count per page (`pdftotext -bbox`) and the SVG of every page (`pdftocairo -svg`); the pure core of U1a (src/server/docx-editable-objects.cjs) resolves the raster placements from the SVG and names the page indicators.
 * READ-ONLY: the document is never edited and no PDF is written; the only write is an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud). NOT registered (U1d). FACTS ONLY (the issue's agent / tool boundary): counts, measured coverage, named indicators, named NOT_MEASURED -- no verdict.
 * The ONLY path that reaches the filesystem is `target.path` (a new local .json); the document comes from `fileId` through the requester's own-token source, never from a caller-given path.
 *
 * It does NOT use `pdf_graphics_inventory` images or `pdfimages` (the capture of 2026-11-24 measured both blind to the pictures the DS paints through a pattern) and does NOT run the #456 pairing (the answer is one render + one SVG read per page, no second pipeline): `docxPage` is null,
 * so `RENDER_IMAGE_UNEXPLAINED` is not reported (named in `limits`) and `PICTURE_ONLY_PAGE_IN_DOCX` rests on the page having no words (a page with no text layer holds no text element) plus the stored picture that covers the page.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { parsePdfinfoPages, frameOf } = require('./pdf-layout.cjs');
const { writeLocal, zipPartNames } = require('./document-create-tool.cjs');
const { parseBboxXml } = require('./pdf-word-bbox.cjs');
const { extractZipEntry } = require('../adapters/docx/core-xml.cjs');
const Core = require('./docx-editable-objects.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, pagesArg, selectedPages, createPdfReadCtx, brokerProblem, engineOf, pathProblem } = require('./pdf-read-common.cjs');

const MAX_BODY_ELEMENTS = 3000; // (start) a body larger than this is DOCUMENT_TOO_LARGE, named, never a partial read (the #459 bound)
const SVG_MAX_BYTES = 16 * 1024 * 1024; // (start) one page's SVG, the #436 bound
const INLINE_MAX_BYTES = 256 * 1024;
const COVERAGE_BOUNDS = Object.freeze([0.5, 1]);
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'pages', 'thresholds', 'target']); if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const pages = pagesArg(args.pages); if (!pages.ok) return pages;
  let th = { ...Core.DEFAULT_THRESHOLDS };
  if (args.thresholds !== undefined) {
    const t = objectProblem(args.thresholds, 'thresholds', ['fullPageCoverage']); if (t) return bad(t);
    const c = args.thresholds.fullPageCoverage;
    if (c !== undefined) { if (typeof c !== 'number' || !Number.isFinite(c) || c < COVERAGE_BOUNDS[0] || c > COVERAGE_BOUNDS[1]) return bad(`thresholds.fullPageCoverage must be a number in ${COVERAGE_BOUNDS[0]}..${COVERAGE_BOUNDS[1]}`); th = { ...th, fullPageCoverage: c }; }
  }
  let target = null;
  if (args.target !== undefined) { const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t); const p = pathProblem(args.target.path); if (p) return bad(p); target = { path: args.target.path }; }
  return { ok: true, fileId: args.fileId, pages: pages.pages || null, th, target };
}

/**
 * the poppler reads of the acquired PDF bytes (no second render, no second source read): { ok, pages: [{ page, frame, wordCount, svg }] }. A page whose SVG is over the cap (or unreadable) gets `svg: null` and a NAMED `svgStatus`, never a guessed raster;
 * a missing pdftocairo / pdftotext is a NAMED refusal of the whole read (SVG_UNAVAILABLE / RENDER_UNAVAILABLE), because every page would be unobservable.
 */
async function readRender(ctx, src, wanted, svgMax) {
  return ctx.poppler.withTempPdf(src.bytes, async file => {
    const info = await ctx.poppler.run('pdfinfo', ['-box', '-f', String(wanted[0]), '-l', String(wanted[wanted.length - 1]), file]);
    if (!info.ok) return info.code === 'POPPLER_UNAVAILABLE' ? refuse('VALIDATE', 'RENDER_UNAVAILABLE', 'pdfinfo is not available on this host; no page frame is guessed') : refuse('VALIDATE', 'PDF_MALFORMED', `pdfinfo failed: ${info.stderr || info.reason}`.slice(0, 300));
    const boxes = parsePdfinfoPages(info.stdout);
    const words = await ctx.poppler.run('pdftotext', ['-bbox', file, '-']);
    if (!words.ok) return words.code === 'POPPLER_UNAVAILABLE' ? refuse('VALIDATE', 'RENDER_UNAVAILABLE', 'pdftotext is not available on this host; the word count of a page is not guessed') : refuse('VALIDATE', 'PDF_MALFORMED', `pdftotext failed: ${words.stderr || words.reason}`.slice(0, 300));
    const wordPages = parseBboxXml(words.stdout).pages;
    const pages = [];
    for (const p of wanted) {
      const b = boxes[p]; const frame = b ? frameOf(b.mediaBox, b.rotation) : null;
      if (!frame) return refuse('VALIDATE', 'PDF_MALFORMED', `the media box / rotation of page ${p} is unreadable`);
      const out = `${file}.p${p}.svg`;
      const r = await ctx.poppler.run('pdftocairo', ['-svg', '-nocrop', '-f', String(p), '-l', String(p), file, out]);
      if (!r.ok) return r.code === 'POPPLER_UNAVAILABLE' ? refuse('VALIDATE', 'SVG_UNAVAILABLE', 'pdftocairo is not available on this host; the raster placement of a page is not guessed') : refuse('VALIDATE', 'PDF_MALFORMED', `pdftocairo failed on page ${p}: ${r.stderr || r.reason}`.slice(0, 300));
      let svg = null; try { svg = ctx.fs.readFileSync(out, 'utf8'); } catch { svg = null; } try { ctx.fs.rmSync(out, { force: true }); } catch { /* scratch inside the private temp directory */ }
      const wp = wordPages[p - 1];
      pages.push({ page: p, frame, wordCount: wp ? wp.words.length : null, svg: svg !== null && svg.length <= svgMax ? svg : null, svgStatus: svg === null ? 'SVG_NOT_WRITTEN' : svg.length > svgMax ? 'SVG_TOO_LARGE' : 'OK' });
    }
    return { ok: true, pages };
  });
}

async function docxEditableObjects(ctx, args) {
  const v = validateRequest(args); if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId); if (!src.ok) return src;
  if (src.sourceKind !== 'docx') return refuse('VALIDATE', 'SOURCE_NOT_DOCX', 'the fileId points at a PDF: there is no DOCX package to inventory; pdf_page_geometry / pdf_graphics_inventory read a PDF');
  const limit = checkPageLimit(src.pageCount, v.pages, ctx.limits.maxPages); if (limit) return limit;
  const documentPart = extractZipEntry(src.sourceBytes, 'word/document.xml'); const relsPart = extractZipEntry(src.sourceBytes, 'word/_rels/document.xml.rels');
  const census = Core.censusOf({ documentXml: documentPart ? documentPart.toString('utf8') : null, relsXml: relsPart ? relsPart.toString('utf8') : '', partNames: zipPartNames(src.sourceBytes) || [] }, v.th);
  if (!census.ok) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', `${census.reason}: word/document.xml is missing or not a readable body; nothing is read partially`);
  if (census.bodyElementCount > MAX_BODY_ELEMENTS) return refuse('VALIDATE', 'DOCUMENT_TOO_LARGE', `the body has ${census.bodyElementCount} elements, the limit is ${MAX_BODY_ELEMENTS}; nothing is read partially`);
  const wanted = selectedPages(src.pageCount, v.pages);
  const rd = await readRender(ctx, src, wanted, ctx.limits.maxSvgBytes || SVG_MAX_BYTES); if (!rd.ok) return rd;
  const core = Core.assemble({ census, pages: rd.pages.map(p => ({ page: p.page, frame: p.frame, wordCount: p.wordCount, svg: p.svg, docxPage: null, unpairedRenderImages: 0 })), th: v.th });
  const pages = core.pages.map((p, i) => (rd.pages[i].svgStatus !== 'OK' ? { ...p, svgStatus: rd.pages[i].svgStatus } : p));
  const { bodyTextByIndex, ...censusOut } = census; void bodyTextByIndex; // the per-index text flags are the core's working data, not part of the answer
  const result = { ok: true, fileId: v.fileId, sourceKind: 'docx', sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, ...(src.engine ? { renderEngine: src.engine } : {}), pageCount: src.pageCount, unit: 'pt',
    engine: { pdftotext: await engineOf(ctx.poppler, 'pdftotext'), pdftocairo: await engineOf(ctx.poppler, 'pdftocairo'), pdfinfo: await engineOf(ctx.poppler, 'pdfinfo') },
    census: censusOut, pages, notMeasured: core.notMeasured, thresholds: core.thresholds, limits: core.limits };
  const cap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) { const size = Buffer.byteLength(JSON.stringify(result)); return size > cap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${cap}; pass target.path (a new local .json file) to receive the full result`, { size }) : result; }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8'); const written = writeLocal(ctx.fs, v.target.path, bytes); if (!written.ok) return written;
  return { ...result, pages: result.pages.map(p => ({ page: p.page, text: p.text, maxRasterCoverage: p.maxRasterCoverage, indicators: p.indicators, flattening: p.flattening })), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a SAVED docx (a PDF is refused: there is no DOCX package to inventory)' },
    pages: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'integer', minimum: 1 }, description: 'Optional 1-based page numbers of the RENDER, ascending and unique; default all pages (refused over the page limit). The census always covers the whole package.' },
    thresholds: { type: 'object', properties: { fullPageCoverage: { type: 'number', minimum: COVERAGE_BOUNDS[0], maximum: COVERAGE_BOUNDS[1], description: 'Start 0.9: the visible fraction of the page frame a painted image must reach to be FULL_PAGE_RASTER; the measured coverage is always reported next to it' } }, additionalProperties: false },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createDocxEditableObjectsTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createDocxEditableObjectsTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'READ-ONLY: for a SAVED docx (by Nextcloud fileId) report the OBJECT CENSUS of the stored package (paragraphs with / without text, tables, pictures inline / anchored / behind text / linked, shapes, text boxes, groups, lines, charts with their parts and embedded workbooks, content controls, the page sizes, tab characters) '
      + 'and, per page of the RENDER of the same bytes, the word count, every raster the render paints with its measured coverage of the page, and the NAMED indicators NO_TEXT_LAYER, FULL_PAGE_RASTER, TEXT_LAYER_PRESENT_UNDER_RASTER, PICTURE_ONLY_PAGE_IN_DOCX and the strict `flattening` (INDICATED = no text layer AND a full-page raster; NOT_INDICATED; UNOBSERVABLE:<reason>). '
      + 'FACTS ONLY: the tool reports counts, measured coverage and named NOT_MEASURED cases (text inside a picture, a table built without w:tbl, a picture-filled shape, an unsaved editor state); it never judges whether the document is acceptable or suggests what to do. '
      + 'The raster placement is resolved from the render SVG (the DS paints a picture through a pattern; pdfimages and the graphics inventory do not see it). The document is never edited; writes only an optional NEW local .json.',
    inputSchema: INPUT_SCHEMA,
    handler: args => docxEditableObjects(ctx, args),
  };
}

module.exports = { createDocxEditableObjectsTool, docxEditableObjects, validateRequest, readRender, MAX_BODY_ELEMENTS, SVG_MAX_BYTES };
