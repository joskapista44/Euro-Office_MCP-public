'use strict';

/**
 * GH #435 U2 (design: docs/GH461-435-U0-READ-CONTRACT-DESIGN-20261123.md section 2.2) -- `pdf_page_geometry`: per-page boxes, text bounding boxes (words or lines), poppler's reading
 * order and the font properties of a reference PDF or of a saved DOCX (rendered through ROUTE_II first), READ-ONLY. The source PDF is never edited. NOT registered (U4).
 *
 * Units and frames (MEASURED, U0c): every coordinate is PDF POINTS, origin top-left, y down, as `pdftotext -bbox-layout` prints it, in the MediaBox frame. For a /Rotate 90|270 page
 * the word coordinates are in the ROTATED frame while the `-bbox` page attributes are the unrotated size -> widthPt / heightPt come from the MediaBox + rotation (frameOf), NEVER from the
 * -bbox page attributes. mediaBox / cropBox are the PDF-native values pdfinfo prints. readingOrder is POPPLER's own sequence (it follows the geometry, not the content stream) -- labelled
 * as such, never claimed to be the correct order. Font properties: per PAGE from pdffonts; per SPAN from `pdftohtml -xml` (integer-point positions, NOT joined to the words).
 * px = pt / 72 * dpi joins this output with pdf_render_pages. The poppler word parser of GH #442 U3 (pdf-word-bbox.cjs parseBboxXml) is ADOPTED for the words, not forked.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { parseBboxXml } = require('./pdf-word-bbox.cjs');
const { parseLayoutStructure, parsePdfinfoPages, frameOf, parsePdffonts, parsePdftohtmlXml } = require('./pdf-layout.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, pagesArg, selectedPages, createPdfReadCtx, brokerProblem, engineOf, pathProblem, popplerFailedOr: malformedOr } = require('./pdf-read-common.cjs');

const INLINE_CAP = 5000; // (start) words + spans over this -> RESULT_TOO_LARGE naming target.path; never a silent truncation
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'pages', 'granularity', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const pages = pagesArg(args.pages); if (!pages.ok) return pages;
  const granularity = args.granularity === undefined ? 'words' : args.granularity;
  if (granularity !== 'words' && granularity !== 'lines') return bad('granularity must be "words" or "lines"');
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, pages: pages.pages, granularity, target };
}

async function pageGeometry(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  const limit = checkPageLimit(src.pageCount, v.pages, ctx.limits.maxPages);
  if (limit) return limit;
  const wanted = selectedPages(src.pageCount, v.pages);
  const first = wanted[0]; const last = wanted[wanted.length - 1];
  const range = ['-f', String(first), '-l', String(last)];

  const built = await ctx.poppler.withTempPdf(src.bytes, async file => {
    const info = await ctx.poppler.run('pdfinfo', ['-box', ...range, file]); if (!info.ok) return malformedOr(info, 'pdfinfo');
    const lay = await ctx.poppler.run('pdftotext', ['-bbox-layout', ...range, file, '-']); if (!lay.ok) return malformedOr(lay, 'pdftotext');
    const wordPages = parseBboxXml(lay.stdout).pages; const structure = parseLayoutStructure(lay.stdout);
    const n = last - first + 1;
    if (!structure || wordPages.length !== n || structure.length !== n) return refuse('VALIDATE', 'PDF_MALFORMED', `pdftotext answered ${structure ? structure.length : 0} pages for ${n} requested`);
    const boxes = parsePdfinfoPages(info.stdout);

    // font properties: per page (pdffonts) and per span (pdftohtml -xml); a tool that is absent is a NAMED status, never an empty list that reads as "no fonts"
    const pageFonts = {};
    let fontsStatus = 'AVAILABLE';
    for (const p of wanted) {
      const r = await ctx.poppler.run('pdffonts', ['-f', String(p), '-l', String(p), file]);
      if (!r.ok) { fontsStatus = `UNAVAILABLE:${r.code}`; break; }
      pageFonts[p] = parsePdffonts(r.stdout);
    }
    let fontsPerSpan = 'AVAILABLE'; let htmlPages = null;
    const html = await ctx.poppler.run('pdftohtml', ['-xml', '-stdout', '-i', '-zoom', '1', ...range, file]);
    if (!html.ok) fontsPerSpan = html.code === 'POPPLER_UNAVAILABLE' ? 'UNSUPPORTED' : `UNAVAILABLE:${html.code}`;
    else { htmlPages = parsePdftohtmlXml(html.stdout); if (!htmlPages) fontsPerSpan = 'UNAVAILABLE:pdftohtml-produced-no-pages'; }
    // pdftohtml defines a <fontspec> once and later pages reference it: resolve the ids over the WHOLE run
    const fontById = {}; for (const hp of htmlPages || []) for (const f of hp.fonts) fontById[f.id] = { family: f.family, size: f.size, color: f.color };

    const pages = [];
    for (const p of wanted) {
      const i = p - first; const b = boxes[p]; const frame = b ? frameOf(b.mediaBox, b.rotation) : null;
      if (!frame) return refuse('VALIDATE', 'PDF_MALFORMED', `the MediaBox / rotation of page ${p} is unreadable`);
      // the words come from the ADOPTED parser; the block / line structure is walked in the same document order and must account for EVERY word
      const words = wordPages[i].words; const blocks = structure[i].blocks;
      if (blocks.reduce((s, bl) => s + bl.lines.reduce((t, l) => t + l.words, 0), 0) !== words.length) return refuse('VALIDATE', 'PDF_MALFORMED', `the layout structure of page ${p} does not account for its words`);
      let order = 0; const wordRows = []; const lineRows = [];
      blocks.forEach((bl, bi) => bl.lines.forEach((l, li) => {
        const ws = words.slice(order, order + l.words);
        lineRows.push({ text: ws.map(w => w.text).join(' '), xMin: l.xMin, yMin: l.yMin, xMax: l.xMax, yMax: l.yMax, readingOrder: lineRows.length, block: bi, line: li });
        ws.forEach(w => wordRows.push({ text: w.text, xMin: w.xMin, yMin: w.yMin, xMax: w.xMax, yMax: w.yMax, readingOrder: wordRows.length, block: bi, line: li }));
        order += l.words;
      }));
      const hp = htmlPages ? htmlPages.find(x => x.number === p) : null;
      pages.push({
        page: p, rotation: b.rotation, mediaBox: b.mediaBox, cropBox: b.cropBox, widthPt: frame.widthPt, heightPt: frame.heightPt, frame: 'mediabox-rotated',
        textStatus: words.length > 0 ? 'PRESENT' : 'ABSENT', readingOrderBasis: 'poppler-sequence', wordCount: words.length, lineCount: lineRows.length,
        fonts: fontsStatus === 'AVAILABLE' ? pageFonts[p] : null,
        ...(fontsPerSpan === 'AVAILABLE' ? { spans: (hp ? hp.spans : []).map(s => ({ text: s.text, font: fontById[s.fontId] || null, topPt: s.topPt, leftPt: s.leftPt, widthPt: s.widthPt, heightPt: s.heightPt })) } : {}),
        ...(v.granularity === 'words' ? { words: wordRows } : { lines: lineRows }),
      });
    }
    return { pages, fontsStatus, fontsPerSpan };
  });
  if (built.ok === false) return built;

  if (built.pages.every(p => p.textStatus === 'ABSENT')) return refuse('VALIDATE', 'PDF_NO_TEXT_LAYER', 'no selected page has a text layer (an image-only PDF); an empty word list is NOT reported as "no text"');
  const result = {
    ok: true, fileId: v.fileId, sourceKind: src.sourceKind, sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, pageCount: src.pageCount,
    unit: 'pt', toPx: 'px = pt / 72 * dpi', granularity: v.granularity, fontsPerSpan: built.fontsPerSpan, fontsStatus: built.fontsStatus,
    ...(src.encryption ? { encryption: src.encryption } : {}), ...(src.engine ? { renderEngine: src.engine } : {}),
    engine: await engineOf(ctx.poppler, 'pdftotext'), pages: built.pages,
  };
  const size = built.pages.reduce((s, p) => s + p.wordCount + (p.spans ? p.spans.length : 0), 0);
  if (!v.target) return size > INLINE_CAP ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `${size} words + spans exceed the inline limit ${INLINE_CAP}; pass target.path (a new local .json file) to receive the full result`, { size }) : result;
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...result, pages: result.pages.map(p => ({ page: p.page, textStatus: p.textStatus, wordCount: p.wordCount, lineCount: p.lineCount })), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a PDF or a saved docx' },
    pages: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'integer', minimum: 1 }, description: 'Optional 1-based page numbers, ascending and unique; default all pages (refused over the page limit)' },
    granularity: { enum: ['words', 'lines'], description: 'Text boxes per word (default) or per line' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createPdfPageGeometryTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createPdfPageGeometryTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'Read the page geometry of a reference PDF, or of a SAVED docx (by Nextcloud fileId): media/crop boxes, rotation, text bounding boxes per word or line (PDF points, top-left origin), poppler reading order and font properties. '
      + 'READ-ONLY: the PDF is never edited. An image-only PDF is refused by name (PDF_NO_TEXT_LAYER); a PDF that needs a user password is refused (PDF_ENCRYPTED); an owner-password-only PDF is read and its encryption flags are reported.',
    inputSchema: INPUT_SCHEMA,
    handler: args => pageGeometry(ctx, args),
  };
}

module.exports = { createPdfPageGeometryTool, validateRequest, pageGeometry, INLINE_CAP };
