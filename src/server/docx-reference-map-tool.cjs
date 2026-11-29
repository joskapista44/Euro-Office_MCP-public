'use strict';

/**
 * GH #465 U2 (design: docs/GH465-U0-REFERENCE-REGION-TO-DOCX-OBJECT-MAP-DESIGN-20261124.md sections 1, 2, 5, 12): `docx_reference_map` -- the HANDLER. A SAVED docx (the TARGET, by Nextcloud fileId) is rendered through ROUTE_II ONCE (`acquirePdf`), the REFERENCE (a PDF of any producer, or a docx that is rendered) is read ONCE,
 * and BOTH renders are read IN-PROCESS on those PDF bytes by the landed #435 / #436 / #437 handlers and paired with the SAME DOCX body by the landed #456 / #452 assembly (`assemble`): the reference paired with the body gives the SOURCE coordinates, the target render the POST-RENDER coordinates, and
 * the pure core (src/server/docx-reference-map.cjs) JOINS the two by the body element. Optionally the regions of a visual diff -- ready regions, or the #462 comparison run IN-PROCESS on the same two renders -- are located on the objects.
 * READ-ONLY: neither source is edited, no PDF is written; the only writes are an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud) and, when the comparison is asked for, the diff images and result.json of #462 in a NEW local directory the caller names. NOT registered (U3).
 *
 * The geometry is the RENDERED INK of THIS engine at THIS render (target) and the reference PDF's own ink (reference), in PDF points, top-left origin, y down, the page-media frame. The WRITE half of the issue is GH #466, not this tool.
 */

const fsDefault = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { acquirePdf, checkPageLimit } = require('./pdf-source.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { resolveThresholds: resolveGeoThresholds } = require('./pdf-table-geometry.cjs');
const { tableGeometry, INLINE_MAX_BYTES } = require('./pdf-table-geometry-tool.cjs');
const { graphicsInventory } = require('./pdf-graphics-inventory-tool.cjs');
const { comparePages } = require('./pdf-compare-pages-tool.cjs');
const { resolveThresholds: resolveCompareThresholds } = require('./pdf-visual-diff.cjs');
const { bodyOf, readFurniture, marginsOf } = require('./docx-body-structure.cjs');
const { layoutOf } = require('./docx-furniture-layout.cjs');
const { docxTablesOf } = require('./docx-table-structure.cjs');
const { resolveThresholds: resolveTableThresholds } = require('./docx-table-render-geometry.cjs');
const { resolveThresholds: resolveObjectThresholds } = require('./docx-rendered-objects.cjs');
const { assemble: assembleObjects, validateRequest: validateObjects, readWordPages, MAX_ELEMENT_SELECTION } = require('./docx-rendered-objects-tool.cjs');
const RefMap = require('./docx-reference-map.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, createPdfReadCtx, brokerProblem, engineOf, pathProblem, listArg } = require('./pdf-read-common.cjs');

const KINDS = Object.freeze(['paragraph', 'table', 'sdt', 'picture', 'drawing']);
const LAYERS = Object.freeze(['pairing', 'tables', 'geometry', 'map', 'compare']);
const MAX_DIFF_REGIONS = 500;     // (start) ready regions per request
const LOCATED_INLINE = 40;        // (start) how many located diff regions stay in an inline answer when the full result went to `target.path` (the count is always whole)
const UNPAIRED_INLINE = 40;       // (start) how many unpaired reference words stay inline
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

function dirProblem(dir) {
  if (typeof dir !== 'string' || !dir || dir.includes('\0') || dir.includes('\\')) return 'diff.compare.dir must be a non-empty path';
  if (!path.isAbsolute(dir) || dir.split('/').includes('..') || path.normalize(dir) !== dir) return 'diff.compare.dir must be a normalised absolute directory path (no "..")';
  return null;
}
const numbers4 = b => Array.isArray(b) && b.length === 4 && b.every(n => typeof n === 'number' && Number.isFinite(n));

/** `thresholds` -> FIVE named layers, each bounded by ITS owner: pairing (#456), tables (#452), geometry (#437), map (this core), compare (#462, used only when the comparison is asked for) */
function thresholdsArg(t) {
  if (t === undefined || t === null) t = {};
  if (!isObject(t)) return bad('thresholds must be an object');
  const top = objectProblem(t, 'thresholds', [...LAYERS]); if (top) return bad(top);
  const out = {};
  for (const [name, resolve] of [['pairing', resolveObjectThresholds], ['tables', resolveTableThresholds], ['geometry', resolveGeoThresholds], ['map', RefMap.resolveThresholds], ['compare', resolveCompareThresholds]]) {
    const layer = t[name]; if (layer !== undefined && !isObject(layer)) return bad(`thresholds.${name} must be an object`);
    const r = resolve(layer); if (!r.ok) return bad(`thresholds.${name}: ${r.reason}`);
    out[name] = r.thresholds;
  }
  out.geometryOverrides = isObject(t.geometry) ? t.geometry : {}; out.compareOverrides = isObject(t.compare) ? t.compare : {};
  return { ok: true, th: out };
}

function diffArg(d) {
  if (d === undefined) return { ok: true, diff: null };
  const top = objectProblem(d, 'diff', ['regions', 'compare']); if (top) return bad(top);
  if ((d.regions === undefined) === (d.compare === undefined)) return bad('diff takes EXACTLY ONE of regions (ready visual-diff regions) or compare (run the #462 comparison)');
  if (d.regions !== undefined) {
    if (!Array.isArray(d.regions) || d.regions.length < 1 || d.regions.length > MAX_DIFF_REGIONS) return bad(`diff.regions must be an array of 1..${MAX_DIFF_REGIONS} regions`);
    for (const [i, r] of d.regions.entries()) {
      const p = objectProblem(r, `diff.regions[${i}]`, ['page', 'bboxPt']); if (p) return bad(p);
      if (!Number.isInteger(r.page) || r.page < 1) return bad(`diff.regions[${i}].page must be an integer >= 1 (a REFERENCE page)`);
      if (!numbers4(r.bboxPt) || r.bboxPt[2] <= r.bboxPt[0] || r.bboxPt[3] <= r.bboxPt[1]) return bad(`diff.regions[${i}].bboxPt must be [x0, y0, x1, y1] in PDF points with x1 > x0 and y1 > y0`);
    }
    return { ok: true, diff: { regions: d.regions.map(r => ({ page: r.page, bboxPt: r.bboxPt.slice() })) } };
  }
  const p = objectProblem(d.compare, 'diff.compare', ['dir', 'dpi', 'box', 'pageMap']); if (p) return bad(p);
  const dir = typeof d.compare.dir === 'string' ? d.compare.dir.replace(/\/+$/, '') : d.compare.dir; const dp = dirProblem(dir); if (dp) return bad(dp);
  return { ok: true, diff: { compare: { dir, ...(d.compare.dpi !== undefined ? { dpi: d.compare.dpi } : {}), ...(d.compare.box !== undefined ? { box: d.compare.box } : {}), ...(d.compare.pageMap !== undefined ? { pageMap: d.compare.pageMap } : {}) } } };
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'reference', 'diff', 'kinds', 'elements', 'thresholds', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const rp = objectProblem(args.reference, 'reference', ['fileId']); if (rp) return bad(rp);
  if (typeof args.reference.fileId !== 'string' || !FILE_ID.test(args.reference.fileId)) return bad('reference.fileId must be a numeric string');
  if (args.reference.fileId === args.fileId) return bad('reference.fileId must differ from fileId (a document mapped to itself has nothing to correspond to)');
  const diff = diffArg(args.diff); if (!diff.ok) return diff;
  const kinds = listArg(args.kinds, 'kinds', KINDS.length, (k, i, a) => (!KINDS.includes(k) ? `kinds must be among ${KINDS.join(', ')}` : a.indexOf(k) !== i ? 'kinds must be unique' : null)); if (!kinds.ok) return kinds;
  const elements = listArg(args.elements, 'elements', MAX_ELEMENT_SELECTION, (n, i, a) => (!Number.isInteger(n) || n < 0 ? 'elements must be integers >= 0' : i > 0 && n <= a[i - 1] ? 'elements must be ascending and unique' : null)); if (!elements.ok) return elements;
  const th = thresholdsArg(args.thresholds); if (!th.ok) return th;
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, reference: { fileId: args.reference.fileId }, diff: diff.diff, kinds: kinds.list, elements: elements.list, th: th.th, target };
}

/** the render read of ONE acquired source (the landed handlers read the PDF bytes acquirePdf already produced: no second source read, no second render; THIS handler owns the inline cap) */
async function readRender(ctx, th, fileId, src) {
  const renderCtx = { ...ctx, ncSource: { readPackage: async () => ({ ok: true, bytes: src.bytes }) }, limits: { ...ctx.limits, inlineMaxBytes: Number.MAX_SAFE_INTEGER, includePatternImages: true } };
  const ww = await readWordPages(ctx, src.bytes, src.pageCount); if (!ww.ok) return ww;
  const inv = await graphicsInventory(renderCtx, { fileId, box: 'media' }); if (!inv.ok) return inv;
  const tg = await tableGeometry(renderCtx, { fileId, box: 'media', ...(Object.keys(th.geometryOverrides).length ? { thresholds: th.geometryOverrides } : {}) }); if (!tg.ok) return tg;
  return { ok: true, words: ww.pages, inv: inv.pages, tgPages: tg.pages, engine: { ...tg.engine, pdftotext: await engineOf(ctx.poppler, 'pdftotext'), ...(inv.engine && inv.engine.pdfimages ? { pdfimages: inv.engine.pdfimages } : {}) } };
}

/** the #456 assembly of ONE render against the DOCX body: the object pairing + the #452 tables + furniture (PURE) */
function pairOf({ v, body, furniture, docxTables, margins, src, rd, layout = null }) {
  const ov = validateObjects({ fileId: v.fileId, thresholds: { ...v.th.pairing, ...v.th.tables, ...v.th.geometryOverrides } });
  return assembleObjects({ v: ov, src, body, furniture, docxTables, words: rd.words, inv: rd.inv, tgPages: rd.tgPages, engine: rd.engine, margins, layout });
}

/** the located diff regions (PURE): `regions` = [{ diffPass, referencePage, region?, regionKind?, bboxPt }] */
function locateAll(map, regions) {
  return regions.map(r => { const l = RefMap.locateDiff(map, { page: r.referencePage, bboxPt: r.bboxPt }); return { ...(r.diffPass ? { diffPass: r.diffPass } : {}), referencePage: r.referencePage, ...(r.region !== undefined ? { region: r.region, regionKind: r.regionKind } : {}), bboxPt: r.bboxPt, ...l }; });
}
const regionsOfCompare = cmp => (cmp.pages || []).flatMap(pg => (pg.referencePage ? ['regions', 'alignedRegions'].flatMap(k => (pg[k] || []).map(g => ({ diffPass: k === 'regions' ? 'identity' : 'aligned', referencePage: pg.referencePage, region: g.id, regionKind: g.kind, bboxPt: g.bboxPt }))) : []));

/** narrow what is REPORTED (the map ran on the whole body): `elements` by body index, `kinds` by element / object kind */
function selectOf(result, v) {
  const keepEl = i => !v.elements || v.elements.includes(i); const keepKind = k => !v.kinds || v.kinds.includes(k);
  return { ...result, elements: result.elements.filter(e => keepEl(e.index) && keepKind(e.kind)), pictures: keepKind('picture') ? result.pictures.filter(p => keepEl(p.element)) : [], drawings: keepKind('drawing') ? result.drawings.filter(d => keepEl(d.element)) : [] };
}

/** the answer that stays inline when the full result went to `target.path` */
const reducedEl = e => ({ index: e.index, kind: e.kind, id: e.id, status: e.status, ...(e.reason ? { reason: e.reason } : {}), flags: e.flags, pages: { reference: e.reference.fragments.map(f => f.page), target: e.target.fragments.map(f => f.page) } });
const inlineOf = r => ({ ...r, elements: r.elements.map(reducedEl), leftovers: { ...r.leftovers, regions: r.leftovers.regions.slice(0, UNPAIRED_INLINE) },
  ...(r.diff && r.diff.located ? { diff: { ...r.diff, located: r.diff.located.slice(0, LOCATED_INLINE) } } : {}) });

async function docxReferenceMap(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  if (v.diff && v.diff.compare && ctx.fs.existsSync(v.diff.compare.dir)) return refuse('VALIDATE', 'TARGET_EXISTS', 'diff.compare.dir already exists; it is never reused');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  if (src.sourceKind !== 'docx') return refuse('VALIDATE', 'SOURCE_NOT_DOCX', 'the fileId points at a PDF: there is no DOCX body to map the reference onto; the TARGET must be a saved docx (the reference may be a PDF or a docx)');
  const body = bodyOf(src.sourceBytes); const docxTables = docxTablesOf(src.sourceBytes);
  if (!body || !docxTables) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', 'word/document.xml is missing or not a balanced body structure; nothing is read partially');
  if (v.elements && v.elements[v.elements.length - 1] >= body.length) return bad(`the document has ${body.length} body element(s) (indexes 0..${Math.max(0, body.length - 1)}); elements names ${v.elements[v.elements.length - 1]}`);
  const limit = checkPageLimit(src.pageCount, null, ctx.limits.maxPages); if (limit) return limit;
  const ref = await acquirePdf(ctx, v.reference.fileId);
  if (!ref.ok) return { ...ref, reason: `reference: ${ref.reason || ref.code}` };
  const rlimit = checkPageLimit(ref.pageCount, null, ctx.limits.maxPages); if (rlimit) return { ...rlimit, reason: `reference: ${rlimit.reason}` };
  const furniture = readFurniture(src.sourceBytes); const margins = marginsOf(src.sourceBytes); const layout = layoutOf(src.sourceBytes);

  const tr = await readRender(ctx, v.th, v.fileId, src); if (!tr.ok) return tr;
  const rr = await readRender(ctx, v.th, v.reference.fileId, ref); if (!rr.ok) return { ...rr, reason: `reference: ${rr.reason || rr.code}` };
  const mk = s => ({ sourceKind: s.sourceKind, sourceSha256: s.sourceSha256, pdfSha256: s.pdfSha256, pageCount: s.pageCount, ...(s.engine ? { engine: s.engine } : {}) });
  const target = pairOf({ v: { fileId: v.fileId, th: v.th }, body, furniture, docxTables, margins, src: mk(src), rd: tr, layout });
  const reference = pairOf({ v: { fileId: v.reference.fileId, th: v.th }, body, furniture, docxTables, margins, src: mk(ref), rd: rr, layout });
  if (!target.ok) return target;
  if (!reference.ok) return { ...reference, reason: `reference: ${reference.reason || reference.code}` };
  const map = RefMap.mapReference({ body, docxTables, target, reference, thresholds: v.th.map });
  if (!map.ok) return map;

  let diff = null;
  if (v.diff && v.diff.regions) diff = { source: 'regions', count: v.diff.regions.length, located: locateAll(map, v.diff.regions.map(r => ({ diffPass: undefined, referencePage: r.page, bboxPt: r.bboxPt }))) };
  else if (v.diff && v.diff.compare) {
    // the #462 comparison runs IN-PROCESS on the two renders already read (reference = the reference PDF, candidate = the target render): its regions are on the REFERENCE pages, the frame the map's source coordinates use
    const bytesById = { [v.fileId]: src.bytes, [v.reference.fileId]: ref.bytes };
    const cctx = { ...ctx, ncSource: { readPackage: async id => (bytesById[id] ? { ok: true, bytes: bytesById[id] } : { ok: false, code: 'NOT_FOUND', detail: 'unknown side' }) } };
    const cmp = await comparePages(cctx, { reference: { fileId: v.reference.fileId }, candidate: { fileId: v.fileId }, target: { dir: v.diff.compare.dir }, ...(v.diff.compare.dpi !== undefined ? { dpi: v.diff.compare.dpi } : {}), ...(v.diff.compare.box !== undefined ? { box: v.diff.compare.box } : {}), ...(v.diff.compare.pageMap !== undefined ? { pageMap: v.diff.compare.pageMap } : {}), ...(Object.keys(v.th.compareOverrides).length ? { thresholds: v.th.compareOverrides } : {}) });
    if (!cmp.ok) diff = { source: 'compare', status: 'COMPARE_REFUSED', code: cmp.code, reason: cmp.reason, located: [] };
    else { const located = locateAll(map, regionsOfCompare(cmp)); diff = { source: 'compare', status: cmp.verdict, dir: v.diff.compare.dir, pageVerdicts: (cmp.pages || []).map(p => ({ referencePage: p.referencePage, candidatePage: p.candidatePage, verdict: p.verdict })), count: located.length, located }; }
  }

  const { ok, ...mapBody } = map; void ok;
  const full = { ok: true, fileId: v.fileId, reference: { fileId: v.reference.fileId, kind: ref.sourceKind },
    renders: { target: { sourceKind: 'docx', sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, pageCount: src.pageCount, ...(src.engine ? { engine: src.engine } : {}) }, reference: { kind: ref.sourceKind, sourceSha256: ref.sourceSha256, pdfSha256: ref.pdfSha256, pageCount: ref.pageCount, ...(ref.engine ? { engine: ref.engine } : {}) } },
    engine: { target: tr.engine, reference: rr.engine }, bodyElementCount: body.length, ...mapBody, thresholdsEffective: { pairing: v.th.pairing, tables: v.th.tables, geometry: v.th.geometry, map: mapBody.thresholdsEffective, compare: v.th.compare }, ...(diff ? { diff } : {}),
    limits: [...mapBody.limits, 'PDF_SHA256_OF_A_RENDER_IS_NOT_PART_OF_THE_MAP_DIGEST', 'THE_WRITE_HALF_OF_THE_ISSUE_IS_GH_466', ...(ref.sourceKind === 'docx' ? ['REFERENCE_IS_THE_RENDER_OF_A_DOCX_SAME_ENGINE_NO_FOREIGN_PRODUCER_NOISE'] : [])] };
  const result = selectOf(full, v);
  const inlineCap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) {
    const size = Buffer.byteLength(JSON.stringify(result));
    return size > inlineCap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${inlineCap}; pass target.path (a new local .json file) to receive the full result`, { size }) : result;
  }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...inlineOf(result), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of the TARGET: a SAVED docx (a PDF is refused: there is no DOCX body to map onto)' },
    reference: { type: 'object', properties: { fileId: { type: 'string', pattern: FILE_ID.source } }, required: ['fileId'], additionalProperties: false, description: 'The REFERENCE: a PDF (any producer) or a saved docx (rendered, then a same-engine reference). Must differ from fileId' },
    diff: { type: 'object', properties: { regions: { type: 'array', minItems: 1, maxItems: MAX_DIFF_REGIONS, items: { type: 'object', properties: { page: { type: 'integer', minimum: 1 }, bboxPt: { type: 'array', minItems: 4, maxItems: 4, items: { type: 'number' } } }, required: ['page', 'bboxPt'], additionalProperties: false }, description: 'Ready visual-diff regions (the #462 shape): a REFERENCE page and a box in PDF points' },
      compare: { type: 'object', properties: { dir: { type: 'string', description: 'An absolute LOCAL directory that must NOT exist yet; the #462 comparison (reference vs the target render) runs in-process and writes its diff images and result.json there' }, dpi: { type: 'integer' }, box: { enum: ['media', 'crop'] }, pageMap: { type: 'array', items: { type: 'array', items: { type: 'integer' } } } }, required: ['dir'], additionalProperties: false } }, additionalProperties: false, description: 'Optional: locate visual-diff regions on the objects -- EXACTLY ONE of regions (ready) or compare (run the #462 comparison)' },
    kinds: { type: 'array', minItems: 1, maxItems: KINDS.length, items: { enum: [...KINDS] }, description: 'Optional filter of what is REPORTED; default all. The map always runs on the whole body' },
    elements: { type: 'array', minItems: 1, maxItems: MAX_ELEMENT_SELECTION, items: { type: 'integer', minimum: 0 }, description: 'Optional 0-based body-child indexes (the docx_read order), ascending and unique; default all' },
    thresholds: { type: 'object', description: 'Optional bounded overrides in five layers: pairing (the #456 object pairing), tables (#452), geometry (#437 table detection), map (outlierPt, splitShare), compare (the #462 comparison); the effective values are always echoed' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId', 'reference'],
  additionalProperties: false,
});

/** createDocxReferenceMapTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createDocxReferenceMapTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'READ-ONLY: for a SAVED docx (the target, by Nextcloud fileId) and a REFERENCE (a PDF of any producer, or a docx), map every DOCX body element, picture, drawing and header / footer to where the REFERENCE draws it (SOURCE coordinates, PDF points) and where the DOCX render draws it (POST-RENDER coordinates), keyed by the body element -- '
      + 'its text anchor, type and geometry, never position alone. Every element has a NAMED status: MAPPED, NO_TEXT, AMBIGUOUS, PARTIAL or UNMAPPED with its reason (the reference text differs at a named token, the element is not in the reference, a picture neither side draws). The identity is the body index (volatile: an inserted paragraph shifts it) plus a token hash (stable while the text is); the map digest is the same for the same pair twice. '
      + 'Optionally locates visual-diff regions (ready, or the #462 comparison run in-process) on the objects: LOCATED, AMBIGUOUS_ACROSS (the objects named), UNMAPPED with the reason. A different page count is named, never an error. The geometry is the rendered INK, not a property of the document; an unsaved editor state is invisible; nothing is guessed. The documents are never edited; writes only an optional NEW local .json (and, for diff.compare, the #462 files in a NEW directory).',
    inputSchema: INPUT_SCHEMA,
    handler: args => docxReferenceMap(ctx, args),
  };
}

module.exports = { createDocxReferenceMapTool, docxReferenceMap, validateRequest, pairOf, locateAll, regionsOfCompare, selectOf, inlineOf, KINDS, LAYERS };
