'use strict';

/**
 * GH #462 U2 (design: docs/GH462-U0-VISUAL-DIFF-DESIGN-20261123.md sections 2, 5, 7): `pdf_compare_pages` -- the HANDLER. A reference and a candidate (each a PDF or a SAVED docx, by Nextcloud
 * fileId; a docx is rendered through ROUTE_II inside acquirePdf) are rasterised by the SAME `pdftoppm` flags (default PPM output, no anti-alias flag is offered), paired by page, compared by the pure U1
 * core (pdf-visual-diff.cjs) and reported as regions in PDF points. READ-ONLY: neither source is ever written; the only writes are `diff-<n>.png` + `result.json` into a NEW local directory the caller
 * names (created exclusively, never reused, never Nextcloud). NOT registered (U3); no LIVE (U4).
 *
 * pdftoppm is run to a FILE (poppler.run answers utf8 text; a binary PPM would be corrupted by that decoding), read back, and the scratch raster is deleted again.
 */

const fsDefault = require('node:fs');
const path = require('node:path');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { parsePdfinfoPages, frameOf } = require('./pdf-layout.cjs');
const { parseBboxXml } = require('./pdf-word-bbox.cjs');
const { readPnm } = require('./pdf-ppm.cjs');
const { encodePng } = require('./png-write.cjs');
const { resolveThresholds, pairPages, comparePage, documentVerdict, renderDiffImage } = require('./pdf-visual-diff.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, createPdfReadCtx, brokerProblem, engineOf, dirProblem, popplerUnreadableOr: malformedOr } = require('./pdf-read-common.cjs');

const DPI_MIN = 72; const DPI_MAX = 150; const DPI_DEFAULT = 100; // (start) the design's proposal
const MAX_SIDE_PX = 10000;                                          // (start) as pdf_render_pages: a page that would rasterise beyond this is refused by name
const RESULT_MAX_BYTES = 256 * 1024;                                // (start) the inline result cap; beyond it the call is refused by name, never truncated

function sideProblem(side, what) {
  const p = objectProblem(side, what, ['fileId']); if (p) return p;
  return typeof side.fileId === 'string' && FILE_ID.test(side.fileId) ? null : `${what}.fileId must be a numeric string`;
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['reference', 'candidate', 'pages', 'pageMap', 'dpi', 'box', 'thresholds', 'target']);
  if (top) return bad(top);
  const rp = sideProblem(args.reference, 'reference'); if (rp) return bad(rp);
  const cp = sideProblem(args.candidate, 'candidate'); if (cp) return bad(cp);
  if (args.pages !== undefined && args.pageMap !== undefined) return bad('give pages OR pageMap, not both');
  const dpi = args.dpi === undefined ? DPI_DEFAULT : args.dpi;
  if (!Number.isInteger(dpi) || dpi < DPI_MIN || dpi > DPI_MAX) return bad(`dpi must be an integer ${DPI_MIN}..${DPI_MAX}`);
  const box = args.box === undefined ? 'media' : args.box;
  if (box !== 'media' && box !== 'crop') return bad('box must be "media" or "crop"');
  const th = resolveThresholds(args.thresholds); if (!th.ok) return bad(th.reason);
  const t = objectProblem(args.target, 'target', ['dir']); if (t) return bad(t);
  const dir = typeof args.target.dir === 'string' ? args.target.dir.replace(/\/+$/, '') : args.target.dir; // a trailing slash is not a different directory
  const d = dirProblem(dir); if (d) return bad(d);
  return { ok: true, reference: args.reference.fileId, candidate: args.candidate.fileId, pages: args.pages, pageMap: args.pageMap, dpi, box, thresholds: th.thresholds, dir };
}

/** one side of the comparison: per wanted page { frame, words } from pdfinfo -box + pdftotext -bbox, and the raster on demand. `file` is the temp PDF of withTempPdf. */
async function loadSide(ctx, file, wanted, v, label) {
  const first = Math.min(...wanted); const last = Math.max(...wanted); const range = ['-f', String(first), '-l', String(last)];
  const info = await ctx.poppler.run('pdfinfo', ['-box', ...range, file]); if (!info.ok) return malformedOr(info, 'pdfinfo');
  const boxes = parsePdfinfoPages(info.stdout);
  const frames = {};
  for (const p of wanted) {
    const b = boxes[p]; const f = b ? frameOf(v.box === 'crop' ? b.cropBox : b.mediaBox, b.rotation) : null;
    if (!f) return refuse('VALIDATE', 'PDF_MALFORMED', `the ${v.box} box / rotation of the ${label} page ${p} is unreadable`);
    if (Math.max(f.widthPt, f.heightPt) / 72 * v.dpi > MAX_SIDE_PX) return refuse('VALIDATE', 'PAGE_TOO_LARGE', `the ${label} page ${p} would rasterise beyond ${MAX_SIDE_PX} px on a side at ${v.dpi} dpi`);
    frames[p] = { ...f, rotation: b.rotation };
  }
  const lay = await ctx.poppler.run('pdftotext', ['-bbox', ...range, file, '-']); if (!lay.ok) return malformedOr(lay, 'pdftotext');
  const wordPages = parseBboxXml(lay.stdout).pages;
  if (wordPages.length !== last - first + 1) return refuse('VALIDATE', 'PDF_MALFORMED', `pdftotext answered ${wordPages.length} pages for ${last - first + 1} requested (${label})`);
  return { ok: true, frames, wordsOf: p => wordPages[p - first].words };
}

/** the raster of one page -> { img } | refusal; the scratch file is removed whether it parses or not */
async function rasterOf(ctx, file, page, v, scratch, label) {
  const prefix = path.join(scratch, `${label}-${page}`);
  const r = await ctx.poppler.run('pdftoppm', ['-r', String(v.dpi), ...(v.box === 'crop' ? ['-cropbox'] : []), '-f', String(page), '-l', String(page), '-singlefile', file, prefix]);
  if (!r.ok) return r.code === 'POPPLER_FAILED' ? refuse('RASTER', 'PPM_UNREADABLE', `pdftoppm failed on the ${label} page ${page}: ${r.stderr || r.reason}`.slice(0, 300)) : r;
  let bytes = null; try { bytes = ctx.fs.readFileSync(`${prefix}.ppm`); } catch { bytes = null; }
  try { ctx.fs.rmSync(`${prefix}.ppm`, { force: true }); } catch { /* scratch inside our own new directory */ }
  const img = bytes ? readPnm(bytes) : { error: 'no-file' };
  return img.error ? refuse('RASTER', 'PPM_UNREADABLE', `the ${label} page ${page} raster is unreadable (${img.error})`) : { ok: true, img };
}

async function comparePages(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (ctx.fs.existsSync(v.dir)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target directory already exists; it is never reused');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const ref = await acquirePdf(ctx, v.reference); if (!ref.ok) return ref;
  const cand = await acquirePdf(ctx, v.candidate); if (!cand.ok) return cand;
  const paired = pairPages({ referenceCount: ref.pageCount, candidateCount: cand.pageCount, pages: v.pages, pageMap: v.pageMap, allowUnpaired: v.thresholds.allowUnpaired });
  if (!paired.ok) return refuse('VALIDATE', paired.code, paired.reason);
  if (!paired.pairs.length) return refuse('VALIDATE', 'BAD_REQUEST', 'no page pair to compare');
  const limit = checkPageLimit(Math.max(ref.pageCount, cand.pageCount), paired.pairs.map(p => p[0]), ctx.limits.maxPages); if (limit) return limit;

  return ctx.poppler.withTempPdf(ref.bytes, refFile => ctx.poppler.withTempPdf(cand.bytes, async candFile => {
    const rs = await loadSide(ctx, refFile, paired.pairs.map(p => p[0]), v, 'reference'); if (!rs.ok) return rs;
    const cs = await loadSide(ctx, candFile, paired.pairs.map(p => p[1]), v, 'candidate'); if (!cs.ok) return cs;
    try { ctx.fs.mkdirSync(v.dir, { mode: 0o700 }); } catch (e) {
      const c = e && e.code;
      return refuse('WRITE', c === 'EEXIST' ? 'TARGET_EXISTS' : c === 'ENOENT' ? 'TARGET_PARENT_MISSING' : (c === 'EACCES' || c === 'EROFS') ? 'ACCESS_DENIED' : 'TARGET_WRITE_FAILED', `the target directory could not be created (${c || 'ERR'}); its parent must exist`);
    }
    const fail = r => { try { ctx.fs.rmSync(v.dir, { recursive: true, force: true }); } catch { /* the directory is OUR OWN, just created */ } return r; };
    const pages = [];
    for (const [rp, cp] of paired.pairs) {
      const a = await rasterOf(ctx, refFile, rp, v, v.dir, 'reference'); if (!a.ok) return fail(a);
      const b = await rasterOf(ctx, candFile, cp, v, v.dir, 'candidate'); if (!b.ok) return fail(b);
      const out = comparePage({ ref: { img: a.img, words: rs.wordsOf(rp), frame: rs.frames[rp] }, cand: { img: b.img, words: cs.wordsOf(cp), frame: cs.frames[cp] }, dpi: v.dpi, thresholds: v.thresholds });
      const { _mask: mask, ...entry } = out;
      let diffPng = null;
      if (out.verdict === 'DIFFERENT' && mask) {
        const regions = out.regions;
        try { const png = encodePng(renderDiffImage(b.img, mask, regions)); diffPng = path.join(v.dir, `diff-${rp}.png`); ctx.fs.writeFileSync(diffPng, png); } catch { return fail(refuse('WRITE', 'TARGET_WRITE_FAILED', `the diff image of page ${rp} could not be written`)); }
      }
      pages.push({ referencePage: rp, candidatePage: cp, ...entry, regions: entry.regions.map(({ px, ...r }) => { void px; return r; }), alignedRegions: entry.alignedRegions.map(({ px, ...r }) => { void px; return r; }), files: { diffPng } });
    }
    for (const rp of paired.unpaired.reference) pages.push({ referencePage: rp, candidatePage: null, verdict: 'NOT_COMPARABLE:PAGE_UNPAIRED', regions: [], alignedRegions: [], files: { diffPng: null } });
    for (const cp of paired.unpaired.candidate) pages.push({ referencePage: null, candidatePage: cp, verdict: 'NOT_COMPARABLE:PAGE_UNPAIRED', regions: [], alignedRegions: [], files: { diffPng: null } });
    const side = s => ({ fileId: s === ref ? v.reference : v.candidate, sourceKind: s.sourceKind, sourceSha256: s.sourceSha256, pdfSha256: s.pdfSha256, pageCount: s.pageCount, ...(s.encryption ? { encryption: s.encryption } : {}) });
    const result = {
      ok: true, reference: side(ref), candidate: side(cand), dpi: v.dpi, box: v.box, thresholdsEffective: v.thresholds,
      engine: { name: 'poppler', pdftoppm: await engineOf(ctx.poppler, 'pdftoppm'), pdftotext: await engineOf(ctx.poppler, 'pdftotext'), pdfinfo: await engineOf(ctx.poppler, 'pdfinfo') },
      verdict: documentVerdict(pages.map(p => p.verdict)), pages, unpaired: paired.unpaired, target: { dir: v.dir }, resultFile: path.join(v.dir, 'result.json'),
    };
    const json = JSON.stringify(result);
    const cap = ctx.limits.maxResultBytes || RESULT_MAX_BYTES; // (limits.maxResultBytes: a test seam)
    if (json.length > cap) return fail(refuse('RESULT', 'RESULT_TOO_LARGE', `the result is ${json.length} bytes, the cap is ${cap}; name fewer pages or lower thresholds.listCap`));
    try { ctx.fs.writeFileSync(result.resultFile, json); } catch { return fail(refuse('WRITE', 'TARGET_WRITE_FAILED', 'result.json could not be written')); }
    return result;
  }));
}

const SIDE_SCHEMA = { type: 'object', properties: { fileId: { type: 'string', pattern: FILE_ID.source } }, required: ['fileId'], additionalProperties: false };
const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    reference: { ...SIDE_SCHEMA, description: 'The reference: a PDF or a saved docx (Nextcloud fileId)' },
    candidate: { ...SIDE_SCHEMA, description: 'The candidate under test: a saved docx (rendered first) or a PDF' },
    pages: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'integer', minimum: 1 }, description: 'Optional reference page numbers (identity pairing), ascending and unique; default all' },
    pageMap: { type: 'array', minItems: 1, maxItems: 100, items: { type: 'array', minItems: 2, maxItems: 2, items: { type: 'integer', minimum: 1 } }, description: 'Optional explicit [referencePage, candidatePage] pairs; not together with pages' },
    dpi: { type: 'integer', minimum: DPI_MIN, maximum: DPI_MAX, description: `Raster resolution of BOTH sides, default ${DPI_DEFAULT}` },
    box: { enum: ['media', 'crop'], description: 'Which page box is rendered on both sides, default media' },
    thresholds: { type: 'object', description: 'Optional bounded overrides of the comparison thresholds; the effective values are always echoed' },
    target: { type: 'object', properties: { dir: { type: 'string', description: 'An absolute LOCAL directory that must NOT exist yet; it is created and receives diff-<n>.png and result.json. Never Nextcloud.' } }, required: ['dir'], additionalProperties: false },
  },
  required: ['reference', 'candidate', 'target'],
  additionalProperties: false,
});

/** createPdfComparePagesTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createPdfComparePagesTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'Compare a reference and a candidate document (each a PDF or a SAVED docx, by Nextcloud fileId) page by page: both are rasterised identically, differing regions are reported in PDF points with a kind and a confidence, '
      + 'and the text layers are compared. READ-ONLY; writes only diff-<n>.png and result.json into a NEW local directory you name. A verdict is MATCH_WITHIN_NOISE, DIFFERENT or NOT_COMPARABLE -- never a silent match.',
    inputSchema: INPUT_SCHEMA,
    handler: args => comparePages(ctx, args),
  };
}

module.exports = { createPdfComparePagesTool, validateRequest, comparePages, RESULT_MAX_BYTES };
