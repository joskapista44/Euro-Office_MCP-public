'use strict';

/**
 * GH #461 U3 (design: docs/GH461-435-U0-READ-CONTRACT-DESIGN-20261123.md section 2.1) -- `pdf_render_pages`: raster page previews of a reference PDF or of a saved DOCX
 * (rendered through ROUTE_II first, like docx_render_pdf), READ-ONLY. The PNGs go to a NEW local directory the caller names (absolute, created exclusively, never reused, never
 * Nextcloud). The source PDF is only ever READ -- there is no PDF editing anywhere in this tool. NOT registered (U4).
 *
 * MEASURED (U0c, poppler 26.01.0): pdftoppm renders the MediaBox by default and the CropBox with `-cropbox`; a /Rotate 90 page rasterises in the ROTATED frame; the PNG is
 * 8-bit RGB with NO iCCP / sRGB chunk (colour profile is read FROM THE PNG, never assumed); the same host renders byte-identical PNGs twice (cross-host: NOT measured).
 * NOT claimed: byte identity across hosts or poppler versions; any colour conversion.
 */

const fsDefault = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { parsePdfinfoPages, frameOf } = require('./pdf-layout.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, pagesArg, selectedPages, createPdfReadCtx, brokerProblem, engineOf, dirProblem } = require('./pdf-read-common.cjs');

const DPI_MIN = 72; const DPI_MAX = 200; const DPI_DEFAULT = 80; // (start) -- the design's proposal; U0c measured 80 and 200 on one host
const MAX_SIDE_PX = 10000; // (start) a page that would rasterise wider/taller than this is refused by name, never attempted
const COLOR_TYPES = Object.freeze({ 0: 'grey', 2: 'rgb', 3: 'palette', 4: 'grey-alpha', 6: 'rgba' });
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

/** PNG bytes -> { widthPx, heightPx, bitDepth, colorType, chunks } | null (IHDR + the chunk-type list) */
function pngInfo(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 33 || buf.readUInt32BE(0) !== 0x89504e47 || buf.toString('ascii', 12, 16) !== 'IHDR') return null;
  const chunks = []; let off = 8;
  while (off + 8 <= buf.length) { const len = buf.readUInt32BE(off); const type = buf.toString('ascii', off + 4, off + 8); chunks.push(type); off += 12 + len; if (type === 'IEND') break; }
  return { widthPx: buf.readUInt32BE(16), heightPx: buf.readUInt32BE(20), bitDepth: buf[24], colorType: buf[25], chunks };
}
/** the colour profile the FILE itself declares: 'none-embedded' only when neither iCCP nor sRGB is present */
const colorProfileOf = chunks => (chunks.includes('iCCP') ? 'embedded:iCCP' : chunks.includes('sRGB') ? 'embedded:sRGB' : 'none-embedded');

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'pages', 'dpi', 'box', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const pages = pagesArg(args.pages); if (!pages.ok) return pages;
  const dpi = args.dpi === undefined ? DPI_DEFAULT : args.dpi;
  if (!Number.isInteger(dpi) || dpi < DPI_MIN || dpi > DPI_MAX) return bad(`dpi must be an integer ${DPI_MIN}..${DPI_MAX}`);
  const box = args.box === undefined ? 'media' : args.box;
  if (box !== 'media' && box !== 'crop') return bad('box must be "media" or "crop"');
  const t = objectProblem(args.target, 'target', ['dir']); if (t) return bad(t);
  const dir = typeof args.target.dir === 'string' ? args.target.dir.replace(/\/+$/, '') : args.target.dir; // a trailing slash is not a different directory
  const d = dirProblem(dir); if (d) return bad(d);
  return { ok: true, fileId: args.fileId, pages: pages.pages, dpi, box, dir };
}

async function renderPages(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (ctx.fs.existsSync(v.dir)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target directory already exists; it is never reused');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  const limit = checkPageLimit(src.pageCount, v.pages, ctx.limits.maxPages);
  if (limit) return limit;
  const wanted = selectedPages(src.pageCount, v.pages);

  return ctx.poppler.withTempPdf(src.bytes, async file => {
    // the page frames BEFORE anything is rasterised: a page that would exceed the pixel cap is refused by name (the box choice decides which box)
    const info = await ctx.poppler.run('pdfinfo', ['-box', '-f', String(wanted[0]), '-l', String(wanted[wanted.length - 1]), file]);
    if (!info.ok) return info.code === 'POPPLER_FAILED' ? refuse('VALIDATE', 'PDF_MALFORMED', `pdfinfo could not read the page boxes: ${info.stderr || info.reason}`.slice(0, 300)) : info;
    const boxes = parsePdfinfoPages(info.stdout);
    for (const p of wanted) {
      const b = boxes[p]; const frame = b ? frameOf(v.box === 'crop' ? b.cropBox : b.mediaBox, b.rotation) : null;
      if (!frame) return refuse('VALIDATE', 'PDF_MALFORMED', `the ${v.box} box / rotation of page ${p} is unreadable`);
      if (Math.max(frame.widthPt, frame.heightPt) / 72 * v.dpi > MAX_SIDE_PX) return refuse('VALIDATE', 'PAGE_TOO_LARGE', `page ${p} would rasterise beyond ${MAX_SIDE_PX} px on a side at ${v.dpi} dpi`);
    }
    try { ctx.fs.mkdirSync(v.dir, { mode: 0o700 }); } catch (e) {
      const c = e && e.code;
      return refuse('WRITE', c === 'EEXIST' ? 'TARGET_EXISTS' : c === 'ENOENT' ? 'TARGET_PARENT_MISSING' : (c === 'EACCES' || c === 'EROFS') ? 'ACCESS_DENIED' : 'TARGET_WRITE_FAILED', `the target directory could not be created (${c || 'ERR'}); its parent must exist`);
    }
    const fail = r => { try { ctx.fs.rmSync(v.dir, { recursive: true, force: true }); } catch { /* the directory is OUR OWN, just created; a leftover is named by the refusal */ } return r; };
    const pages = [];
    for (const p of wanted) {
      const prefix = path.join(v.dir, `page-${p}`);
      const r = await ctx.poppler.run('pdftoppm', ['-png', '-r', String(v.dpi), ...(v.box === 'crop' ? ['-cropbox'] : []), '-f', String(p), '-l', String(p), '-singlefile', file, prefix]);
      if (!r.ok) return fail(r.code === 'POPPLER_FAILED' ? refuse('RASTER', 'RASTER_FAILED', `pdftoppm failed on page ${p}: ${r.stderr || r.reason}`.slice(0, 300)) : r);
      let bytes = null; try { bytes = ctx.fs.readFileSync(`${prefix}.png`); } catch { bytes = null; }
      const png = pngInfo(bytes);
      if (!png) return fail(refuse('RASTER', 'RASTER_FAILED', `pdftoppm wrote no readable PNG for page ${p}`));
      pages.push({ page: p, file: `${prefix}.png`, widthPx: png.widthPx, heightPx: png.heightPx, bitDepth: png.bitDepth, colorType: COLOR_TYPES[png.colorType] || `unknown-${png.colorType}`, colorProfile: colorProfileOf(png.chunks), sha256: sha256Hex(bytes) });
    }
    return {
      ok: true, fileId: v.fileId, sourceKind: src.sourceKind, sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, pageCount: src.pageCount,
      dpi: v.dpi, box: v.box, target: { dir: v.dir }, ...(src.encryption ? { encryption: src.encryption } : {}), ...(src.engine ? { renderEngine: src.engine } : {}),
      engine: await engineOf(ctx.poppler, 'pdftoppm'), pages,
    };
  });
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a PDF or a saved docx' },
    pages: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'integer', minimum: 1 }, description: 'Optional 1-based page numbers, ascending and unique; default all pages (refused over the page limit)' },
    dpi: { type: 'integer', minimum: DPI_MIN, maximum: DPI_MAX, description: `Raster resolution, default ${DPI_DEFAULT}` },
    box: { enum: ['media', 'crop'], description: 'Which page box is rendered, default media' },
    target: { type: 'object', properties: { dir: { type: 'string', description: 'An absolute LOCAL directory that must NOT exist yet; it is created and receives page-<n>.png. Never Nextcloud.' } }, required: ['dir'], additionalProperties: false },
  },
  required: ['fileId', 'target'],
  additionalProperties: false,
});

/** createPdfRenderPagesTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createPdfRenderPagesTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'Render pages of a reference PDF, or of a SAVED docx (by Nextcloud fileId), to PNG previews for READ-ONLY visual inspection. Writes only into a NEW local directory you name; never Nextcloud, never an existing directory. '
      + 'The PDF is never edited. A PDF that needs a user password is refused (PDF_ENCRYPTED); an owner-password-only PDF is read and its encryption flags are reported.',
    inputSchema: INPUT_SCHEMA,
    handler: args => renderPages(ctx, args),
  };
}

module.exports = { createPdfRenderPagesTool, validateRequest, renderPages, pngInfo, colorProfileOf };
