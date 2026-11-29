'use strict';

/**
 * GH #438 U2 (design: docs/GH438-U0-PDF-CHART-DIAGRAM-DESIGN-20261124.md sections 2, 4, 5, 7): `pdf_chart_semantics` -- the HANDLER. Per page of a reference PDF (or of a SAVED docx, rendered through ROUTE_II inside acquirePdf) the charts (bars, lines, pies, areas,
 * dots, pyramid bands; the value axis scale, READ values, legend) and the flow diagrams (nodes, connectors, arrowheads) INFERRED by the U1 core from the vector elements WITH their path geometry (`pdftocairo -svg`, the landed #436 `scanPageSvg` with `detail: 'geometry'`)
 * and the word boxes (`pdftotext -bbox`, the landed #435 `parseBboxXml`). READ-ONLY: the PDF is never edited; the only write is an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud). NOT registered (U3).
 *
 * The box: `pdftocairo -svg` draws the CropBox by default (MEASURED #436 U0c P5, the OPPOSITE of pdftoppm), so box:'media' passes `-nocrop`; the SVG frame is checked against the pdfinfo frame of the same box (a mismatch is a NAMED page status). A page the graphics core refuses
 * (blend / composite, too many elements, ...) keeps its code and gets NO chart or diagram (no marks), marked GRAPHICS_UNAVAILABLE; the call stays ok:true. A `region` is validated here and applied by the core.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { parsePdfinfoPages, frameOf } = require('./pdf-layout.cjs');
const { parseBboxXml } = require('./pdf-word-bbox.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { scanPageSvg, frameProblem, DEFAULT_CAPS } = require('./pdf-graphics-svg.cjs');
const { resolveThresholds, analyzePage } = require('./pdf-chart-semantics.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, pagesArg, selectedPages, createPdfReadCtx, brokerProblem, engineOf, pathProblem, popplerUnreadableOr: malformedOr } = require('./pdf-read-common.cjs');

const INLINE_MAX_BYTES = 256 * 1024;    // (start) the inline answer cap; over it a `target.path` is required (never a silent truncation)
const SVG_MAX_BYTES = 16 * 1024 * 1024; // (start) one page's SVG
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

/** region: [x0, y0, x1, y1] in the frame of `box` (PDF points, top-left, y down), finite, x0 < x1 and y0 < y1; undefined -> no region */
function regionArg(r) {
  if (r === undefined) return { ok: true, region: null };
  if (!Array.isArray(r) || r.length !== 4 || !r.every(v => typeof v === 'number' && Number.isFinite(v))) return bad('region must be an array of 4 finite numbers [x0, y0, x1, y1]');
  return r[0] < r[2] && r[1] < r[3] ? { ok: true, region: r.slice() } : bad('region must have x0 < x1 and y0 < y1');
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'pages', 'box', 'region', 'thresholds', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const pages = pagesArg(args.pages); if (!pages.ok) return pages;
  const box = args.box === undefined ? 'media' : args.box;
  if (box !== 'media' && box !== 'crop') return bad('box must be "media" or "crop"');
  const reg = regionArg(args.region); if (!reg.ok) return reg;
  const th = resolveThresholds(args.thresholds); if (!th.ok) return bad(th.reason);
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, pages: pages.pages, box, region: reg.region, thresholds: th.thresholds, target };
}

const REDUCED = p => ({ page: p.page, status: p.status, frame: p.frame, counts: p.counts, unsupported: p.unsupported });

async function chartSemantics(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  const limit = checkPageLimit(src.pageCount, v.pages, ctx.limits.maxPages);
  if (limit) return limit;
  const wanted = selectedPages(src.pageCount, v.pages);
  const first = wanted[0]; const last = wanted[wanted.length - 1]; const range = ['-f', String(first), '-l', String(last)];
  const svgMax = ctx.limits.maxSvgBytes || SVG_MAX_BYTES; const caps = { ...DEFAULT_CAPS, ...(ctx.limits.graphicsCaps || {}) };

  const built = await ctx.poppler.withTempPdf(src.bytes, async file => {
    const info = await ctx.poppler.run('pdfinfo', ['-box', ...range, file]); if (!info.ok) return malformedOr(info, 'pdfinfo');
    const boxes = parsePdfinfoPages(info.stdout);
    const lay = await ctx.poppler.run('pdftotext', ['-bbox', ...range, file, '-']); if (!lay.ok) return malformedOr(lay, 'pdftotext');
    const wordPages = parseBboxXml(lay.stdout).pages;
    if (wordPages.length !== last - first + 1) return refuse('VALIDATE', 'PDF_MALFORMED', `pdftotext answered ${wordPages.length} pages for ${last - first + 1} requested`);
    const pages = [];
    for (const p of wanted) {
      const b = boxes[p]; const frame = b ? frameOf(v.box === 'crop' ? b.cropBox : b.mediaBox, b.rotation) : null;
      if (!frame) return refuse('VALIDATE', 'PDF_MALFORMED', `the ${v.box} box / rotation of page ${p} is unreadable`);
      const words = wordPages[p - first].words; const frameOut = { widthPt: frame.widthPt, heightPt: frame.heightPt, box: v.box };
      const out = `${file}.p${p}.svg`;
      const r = await ctx.poppler.run('pdftocairo', ['-svg', ...(v.box === 'media' ? ['-nocrop'] : []), '-f', String(p), '-l', String(p), file, out]); if (!r.ok) return malformedOr(r, 'pdftocairo');
      let svg = null; try { svg = ctx.fs.readFileSync(out, 'utf8'); } catch { svg = null; } try { ctx.fs.rmSync(out, { force: true }); } catch { /* scratch inside the private temp directory */ }
      if (svg === null) return refuse('VALIDATE', 'PDF_MALFORMED', `pdftocairo wrote no SVG for page ${p}`);
      let status = 'EXTRACTED'; let elements = []; const extra = [];
      if (svg.length > svgMax) { status = 'NOT_EXTRACTED:SVG_TOO_LARGE'; extra.push({ flag: 'SVG_TOO_LARGE', detail: `${svg.length} bytes, the cap is ${svgMax}` }); } else {
        const scan = scanPageSvg(svg, { detail: 'geometry', caps });
        if (scan.status !== 'EXTRACTED') { status = scan.status; extra.push(...scan.unsupported); } else {
          const fp = frameProblem(scan.frame, frame);
          if (fp) { status = `NOT_EXTRACTED:${fp}`; extra.push({ flag: fp, detail: 'the SVG frame differs from the pdfinfo frame' }); } else { elements = scan.elements; extra.push(...scan.unsupported.filter(u => u.flag === 'PATH_UNPARSEABLE')); }
        }
      }
      const a = analyzePage({ page: p, elements, words, thresholds: v.thresholds, region: v.region });
      const unsupported = [...extra, ...a.unsupported];
      if (status !== 'EXTRACTED') unsupported.push({ flag: 'GRAPHICS_UNAVAILABLE', detail: `no chart or diagram is read on this page (${status}); the words alone carry no marks` });
      if (words.length === 0 && !unsupported.some(u => u.flag === 'NO_TEXT_LAYER')) unsupported.push({ flag: 'NO_TEXT_LAYER', detail: 'the page has no text layer: scales, legends and labels cannot be read' });
      pages.push({ page: p, status, frame: frameOut, counts: a.counts, charts: a.charts, diagrams: a.diagrams, unsupported, truncated: false });
    }
    return { pages, engine: { pdftocairo: await engineOf(ctx.poppler, 'pdftocairo'), pdftotext: await engineOf(ctx.poppler, 'pdftotext'), pdfinfo: await engineOf(ctx.poppler, 'pdfinfo') } };
  });
  if (built.ok === false) return built;

  const result = {
    ok: true, fileId: v.fileId, sourceKind: src.sourceKind, sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, pageCount: src.pageCount,
    unit: 'pt', box: v.box, ...(v.region ? { region: v.region } : {}), thresholdsEffective: v.thresholds, ...(src.encryption ? { encryption: src.encryption } : {}), ...(src.engine ? { renderEngine: src.engine } : {}),
    engine: built.engine, pages: built.pages, limits: ['ELEMENT_KEYS_STABLE_ONLY_FOR_THESE_BYTES_AND_ENGINE', 'MARKS_ARE_INFERRED_NOT_READ', 'VALUES_ARE_READ_OFF_A_FITTED_SCALE_NOT_SOURCE_DATA'],
  };
  const inlineCap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) {
    const size = Buffer.byteLength(JSON.stringify(result));
    return size > inlineCap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${inlineCap}; pass target.path (a new local .json file) to receive the full result`, { size }) : result;
  }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...result, pages: result.pages.map(REDUCED), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a PDF or a saved docx' },
    pages: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'integer', minimum: 1 }, description: 'Optional 1-based page numbers, ascending and unique; default all pages (refused over the page limit)' },
    box: { enum: ['media', 'crop'], description: 'Which page box the coordinates are expressed in, default media' },
    region: { type: 'array', minItems: 4, maxItems: 4, items: { type: 'number' }, description: 'Optional [x0, y0, x1, y1] in PDF points of the chosen box (top-left origin, y down): only the marks and words inside are analysed (a page with two charts)' },
    thresholds: { type: 'object', description: 'Optional bounded overrides of the detection tolerances; the effective values are always echoed' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createPdfChartSemanticsTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createPdfChartSemanticsTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'INFER the charts and the flow diagrams of each page of a reference PDF, or of a SAVED docx (by Nextcloud fileId), for READ-ONLY inspection: bar / line / pie / area / scatter charts and pyramid bands (series by colour, legend names, category labels, the value axis scale fitted '
      + 'from the tick labels, and the values READ off it -- never exact source data), and diagrams (nodes, connectors, arrowheads, direction, unattached ends), each with a categorical confidence and named ambiguity flags. A mark is INFERRED, not read: an unreadable scale gives null values (SCALE_UNKNOWN), '
      + 'a donut gives NO_SHARED_VERTEX and no percent, an image chart is named RASTER_CHART_NOT_ANALYSABLE, nothing is guessed. The PDF is never edited; writes only an optional NEW local .json. '
      + 'A PDF that needs a user password is refused (PDF_ENCRYPTED); an owner-password-only PDF is read and its encryption flags are reported.',
    inputSchema: INPUT_SCHEMA,
    handler: args => chartSemantics(ctx, args),
  };
}

module.exports = { createPdfChartSemanticsTool, validateRequest, chartSemantics, INLINE_MAX_BYTES, SVG_MAX_BYTES };
