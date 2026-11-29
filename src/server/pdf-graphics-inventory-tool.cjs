'use strict';

/**
 * GH #436 U2 (design: docs/GH436-U0-PDF-GRAPHICS-INVENTORY-DESIGN-20261124.md sections 2, 3, 5): `pdf_graphics_inventory` -- the HANDLER. Per page of a reference PDF (or of a SAVED docx, rendered through ROUTE_II inside
 * acquirePdf) the vector paths and raster images in PAINT order, as the U1 core reads them from `pdftocairo -svg` and `pdfimages -list`. READ-ONLY: the PDF is never edited; the only write is an optional NEW local `.json`
 * (exclusive create, never replaced, never Nextcloud). NOT registered (U3).
 *
 * The box: `pdftocairo -svg` draws the CropBox by default (MEASURED U0c P5, the OPPOSITE of pdftoppm), so box:'media' passes `-nocrop` and box:'crop' does not; the SVG frame is then checked against the pdfinfo frame of the
 * same box (a mismatch is a NAMED page status, never a silently shifted inventory). The SVG goes to a scratch file in the private temp directory of `withTempPdf` and is read back; nothing else is written.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { parsePdfinfoPages, frameOf } = require('./pdf-layout.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { inventoryPage, DEFAULT_CAPS } = require('./pdf-graphics-svg.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, pagesArg, selectedPages, createPdfReadCtx, brokerProblem, engineOf, pathProblem, popplerUnreadableOr: malformedOr } = require('./pdf-read-common.cjs');

const INLINE_MAX_BYTES = 256 * 1024;   // (start) the inline answer cap; over it a `target.path` is required (never a silent truncation)
const SVG_MAX_BYTES = 16 * 1024 * 1024; // (start) one page's SVG
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'pages', 'box', 'detail', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const pages = pagesArg(args.pages); if (!pages.ok) return pages;
  const box = args.box === undefined ? 'media' : args.box;
  if (box !== 'media' && box !== 'crop') return bad('box must be "media" or "crop"');
  const detail = args.detail === undefined ? 'summary' : args.detail;
  if (detail !== 'summary' && detail !== 'geometry') return bad('detail must be "summary" or "geometry"');
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, pages: pages.pages, box, detail, target };
}

async function graphicsInventory(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  const limit = checkPageLimit(src.pageCount, v.pages, ctx.limits.maxPages);
  if (limit) return limit;
  const wanted = selectedPages(src.pageCount, v.pages);
  const caps = { ...DEFAULT_CAPS, ...(ctx.limits.graphicsCaps || {}) };
  const svgMax = ctx.limits.maxSvgBytes || SVG_MAX_BYTES;

  const built = await ctx.poppler.withTempPdf(src.bytes, async file => {
    const info = await ctx.poppler.run('pdfinfo', ['-box', '-f', String(wanted[0]), '-l', String(wanted[wanted.length - 1]), file]); if (!info.ok) return malformedOr(info, 'pdfinfo');
    const boxes = parsePdfinfoPages(info.stdout);
    const pages = [];
    for (const p of wanted) {
      const b = boxes[p]; const frame = b ? frameOf(v.box === 'crop' ? b.cropBox : b.mediaBox, b.rotation) : null;
      if (!frame) return refuse('VALIDATE', 'PDF_MALFORMED', `the ${v.box} box / rotation of page ${p} is unreadable`);
      const out = `${file}.p${p}.svg`;
      const r = await ctx.poppler.run('pdftocairo', ['-svg', ...(v.box === 'media' ? ['-nocrop'] : []), '-f', String(p), '-l', String(p), file, out]); if (!r.ok) return malformedOr(r, 'pdftocairo');
      let svg = null; try { svg = ctx.fs.readFileSync(out, 'utf8'); } catch { svg = null; } try { ctx.fs.rmSync(out, { force: true }); } catch { /* scratch inside the private temp directory */ }
      if (svg === null) return refuse('VALIDATE', 'PDF_MALFORMED', `pdftocairo wrote no SVG for page ${p}`);
      const lst = await ctx.poppler.run('pdfimages', ['-list', '-f', String(p), '-l', String(p), file]); if (!lst.ok) return malformedOr(lst, 'pdfimages');
      if (svg.length > svgMax) { pages.push({ page: p, status: 'NOT_EXTRACTED:SVG_TOO_LARGE', frame: { widthPt: frame.widthPt, heightPt: frame.heightPt, box: v.box }, counts: { paths: null, images: null, textGlyphRuns: null }, elements: [], unsupported: [{ flag: 'SVG_TOO_LARGE', detail: `${svg.length} bytes, the cap is ${svgMax}` }], truncated: false }); continue; }
      pages.push(inventoryPage({ page: p, svg, imagesText: lst.stdout, pdfFrame: frame, box: v.box, detail: v.detail, caps, patternImages: ctx.limits.includePatternImages === true }));
    }
    return { pages, engine: { pdftocairo: await engineOf(ctx.poppler, 'pdftocairo'), pdfimages: await engineOf(ctx.poppler, 'pdfimages'), pdfinfo: await engineOf(ctx.poppler, 'pdfinfo') } };
  });
  if (built.ok === false) return built;

  const result = {
    ok: true, fileId: v.fileId, sourceKind: src.sourceKind, sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, pageCount: src.pageCount,
    unit: 'pt', box: v.box, detail: v.detail, ...(src.encryption ? { encryption: src.encryption } : {}), ...(src.engine ? { renderEngine: src.engine } : {}),
    engine: built.engine, pages: built.pages,
    limits: ['TEXT_AS_PATH_UNDETECTABLE', 'ELEMENT_KEY_STABLE_ONLY_FOR_THESE_BYTES_AND_ENGINE'],
  };
  const inlineCap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) {
    const size = Buffer.byteLength(JSON.stringify(result));
    return size > inlineCap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${inlineCap}; pass target.path (a new local .json file) to receive the full result`, { size }) : result;
  }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...result, pages: result.pages.map(p => ({ page: p.page, status: p.status, frame: p.frame, counts: p.counts, unsupported: p.unsupported })), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a PDF or a saved docx' },
    pages: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'integer', minimum: 1 }, description: 'Optional 1-based page numbers, ascending and unique; default all pages (refused over the page limit)' },
    box: { enum: ['media', 'crop'], description: 'Which page box the coordinates are expressed in, default media' },
    detail: { enum: ['summary', 'geometry'], description: 'summary (default): frame, colours, widths, segment counts, shape; geometry: also the transformed segment list of every path (capped per path)' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createPdfGraphicsInventoryTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createPdfGraphicsInventoryTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'List the vector paths and raster images of each page of a reference PDF, or of a SAVED docx (by Nextcloud fileId), in PAINT order, for READ-ONLY inspection: bounding box (PDF points, top-left, y down), fill / stroke colour, opacity, width, dash, shape, '
      + 'image matrix / pixel size / colour space, and named flags for what cannot be read as a plain element (gradient, pattern, clip, soft mask, a blend-mode page). Text is only counted (see pdf_page_geometry). The PDF is never edited; writes only an optional NEW local .json. '
      + 'A PDF that needs a user password is refused (PDF_ENCRYPTED); an owner-password-only PDF is read and its encryption flags are reported.',
    inputSchema: INPUT_SCHEMA,
    handler: args => graphicsInventory(ctx, args),
  };
}

module.exports = { createPdfGraphicsInventoryTool, validateRequest, graphicsInventory, INLINE_MAX_BYTES, SVG_MAX_BYTES };
