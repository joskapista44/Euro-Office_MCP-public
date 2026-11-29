'use strict';

/**
 * GH #452 U2 (design: docs/GH452-U0-DOCX-TABLE-RENDER-GEOMETRY-DESIGN-20261124.md sections 1, 2, 4, 5): `docx_table_render_geometry` -- the HANDLER. A SAVED docx (by Nextcloud fileId) is rendered through ROUTE_II (`acquirePdf`), the render is read by the landed #437
 * `pdf_table_geometry` handler IN-PROCESS (no second render, no second source read), the package's `word/document.xml` -- the SAME bytes the render was made from -- is read by the U1 structure core, and the two are PAIRED by the U1 pairing core.
 * READ-ONLY: the document is never edited and no PDF is written; the only write is an optional NEW local `.json` (exclusive create, never replaced, never Nextcloud). NOT registered (U3).
 *
 * The render and the structure come from ONE byte sequence (`sourceSha256` is echoed next to `pdfSha256`), so they cannot describe two versions of the document. The geometry is the RENDERED layout of THIS engine at THIS render, in PDF points -- not a property of the document.
 */

const fsDefault = require('node:fs');
const crypto = require('node:crypto');
const { acquirePdf } = require('./pdf-source.cjs');
const { writeLocal } = require('./document-create-tool.cjs');
const { resolveThresholds: resolveGeoThresholds } = require('./pdf-table-geometry.cjs');
const { tableGeometry, INLINE_MAX_BYTES } = require('./pdf-table-geometry-tool.cjs');
const { docxTablesOf } = require('./docx-table-structure.cjs');
const { BOUNDS: PAIR_BOUNDS, resolveThresholds: resolvePairThresholds, pairDocxTables } = require('./docx-table-render-geometry.cjs');
const { FILE_ID, refuse, bad, isObject, objectProblem, createPdfReadCtx, brokerProblem, pathProblem } = require('./pdf-read-common.cjs');

const MAX_TABLE_SELECTION = 500; // (start) the selection list; a document with more top-level tables is read whole (no selection)
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

/** the `tables` selection -> null (all) | an ascending unique list of 0-based top-level indexes | a refusal */
function tablesArg(tables) {
  if (tables === undefined) return { ok: true, tables: null };
  if (!Array.isArray(tables) || tables.length < 1 || tables.length > MAX_TABLE_SELECTION) return bad(`tables must be an array of 1..${MAX_TABLE_SELECTION} table indexes`);
  for (let i = 0; i < tables.length; i += 1) {
    if (!Number.isInteger(tables[i]) || tables[i] < 0) return bad('tables must be integers >= 0');
    if (i > 0 && tables[i] <= tables[i - 1]) return bad('tables must be ascending and unique');
  }
  return { ok: true, tables: tables.slice() };
}

/** `thresholds` -> the keys of the pairing layer and of the landed #437 layer, each bounded by ITS layer; an unknown key is named by the #437 layer */
function thresholdsArg(overrides) {
  if (overrides === undefined || overrides === null) overrides = {};
  if (!isObject(overrides)) return bad('thresholds must be an object');
  const pair = {}; const geo = {};
  for (const [k, val] of Object.entries(overrides)) (Object.prototype.hasOwnProperty.call(PAIR_BOUNDS, k) ? pair : geo)[k] = val;
  const p = resolvePairThresholds(pair); if (!p.ok) return bad(p.reason);
  const g = resolveGeoThresholds(geo); if (!g.ok) return bad(g.reason);
  return { ok: true, pairThresholds: p.thresholds, geoThresholds: g.thresholds, geoOverrides: geo };
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const top = objectProblem(args, 'argument', ['fileId', 'tables', 'thresholds', 'target']);
  if (top) return bad(top);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const tables = tablesArg(args.tables); if (!tables.ok) return tables;
  const th = thresholdsArg(args.thresholds); if (!th.ok) return th;
  let target = null;
  if (args.target !== undefined) {
    const t = objectProblem(args.target, 'target', ['path']); if (t) return bad(t);
    const p = pathProblem(args.target.path); if (p) return bad(p);
    target = { path: args.target.path };
  }
  return { ok: true, fileId: args.fileId, tables: tables.tables, pairThresholds: th.pairThresholds, geoThresholds: th.geoThresholds, geoOverrides: th.geoOverrides, target };
}

/** the answer WITHOUT the per-cell detail -- what stays inline when the full result went to `target.path` */
const REDUCED = t => { const rest = { ...t }; for (const k of ['cells', 'rows', 'nested']) delete rest[k]; const { nested } = t; return { ...rest, nestedStatuses: (nested || []).map(n => ({ holder: n.holder, status: n.status, code: n.code })) }; };

/**
 * assemble({ v, src, docxTables, tgPages, engine }) -> the contract result | a refusal. PURE: the validated request, the acquirePdf answer, the structure of the package and the #437 pages come in, plain objects go out.
 * The pairing runs on EVERY table (a later table pairs through the pointer the earlier ones moved); the selection only narrows what is reported.
 */
function assemble({ v, src, docxTables, tgPages, engine }) {
  if (v.tables && v.tables[v.tables.length - 1] >= docxTables.length) return bad(`the document has ${docxTables.length} table(s) (indexes 0..${Math.max(0, docxTables.length - 1)}); tables names ${v.tables[v.tables.length - 1]}`);
  const unavailable = tgPages.filter(p => p.status !== 'EXTRACTED').map(p => ({ page: p.page, status: p.status }));
  const paired = pairDocxTables({ docxTables, renderPages: tgPages.map(p => ({ page: p.page, tables: p.tables || [], textColumns: p.textColumns || [] })), thresholds: v.pairThresholds });
  const tables = paired.tables.filter(t => !v.tables || v.tables.includes(t.index)).map(t => (unavailable.length && (t.status === 'UNPAIRED' || t.status === 'PARTIAL') ? { ...t, flags: [...new Set([...t.flags, 'RENDER_UNAVAILABLE'])] } : t));
  return {
    ok: true, fileId: v.fileId, sourceKind: 'docx', sourceSha256: src.sourceSha256, pdfSha256: src.pdfSha256, ...(src.engine ? { renderEngine: src.engine } : {}), pageCount: src.pageCount, unit: 'pt', frame: 'media',
    thresholdsEffective: { ...v.geoThresholds, ...v.pairThresholds }, engine, docxTableCount: docxTables.length, renderTableCount: paired.renderPieceCount, renderUnavailablePages: unavailable,
    tables, unpairedRenderTables: paired.unpairedRenderTables, limits: ['ELEMENT_KEYS_STABLE_ONLY_FOR_THESE_BYTES_AND_ENGINE', 'POSITIONS_ARE_THE_RENDERED_LAYOUT_OF_THIS_ENGINE_NOT_THE_DOCUMENT'],
  };
}

async function docxTableRenderGeometry(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', 'the target file already exists; it is never replaced');
  const bp = brokerProblem(ctx); if (bp) return bp;
  const src = await acquirePdf(ctx, v.fileId);
  if (!src.ok) return src;
  if (src.sourceKind !== 'docx') return refuse('VALIDATE', 'SOURCE_NOT_DOCX', 'the fileId points at a PDF: there is no DOCX table structure to pair; pdf_table_geometry reads a PDF');
  const docxTables = docxTablesOf(src.sourceBytes);
  if (!docxTables) return refuse('VALIDATE', 'DOCX_STRUCTURE_UNREADABLE', 'word/document.xml is missing or not a balanced table structure; nothing is read partially');

  // the #437 handler reads the render IN-PROCESS: its source is the PDF bytes acquirePdf already produced (no second source read, no second render), and its inline cap is lifted -- THIS handler owns the cap
  const renderCtx = { ...ctx, ncSource: { readPackage: async () => ({ ok: true, bytes: src.bytes }) }, limits: { ...ctx.limits, inlineMaxBytes: Number.MAX_SAFE_INTEGER } };
  const tg = await tableGeometry(renderCtx, { fileId: v.fileId, box: 'media', ...(Object.keys(v.geoOverrides).length ? { thresholds: v.geoOverrides } : {}) });
  if (!tg.ok) return tg;

  const result = assemble({ v, src, docxTables, tgPages: tg.pages, engine: tg.engine });
  if (!result.ok) return result;
  const inlineCap = ctx.limits.inlineMaxBytes || INLINE_MAX_BYTES;
  if (!v.target) {
    const size = Buffer.byteLength(JSON.stringify(result));
    return size > inlineCap ? refuse('VALIDATE', 'RESULT_TOO_LARGE', `the result is ${size} bytes, the inline limit is ${inlineCap}; pass target.path (a new local .json file) to receive the full result`, { size }) : result;
  }
  const bytes = Buffer.from(`${JSON.stringify(result)}\n`, 'utf8');
  const written = writeLocal(ctx.fs, v.target.path, bytes);
  if (!written.ok) return written;
  return { ...result, tables: result.tables.map(REDUCED), target: { path: v.target.path, bytes: bytes.length, sha256: sha256Hex(bytes) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of a SAVED docx (a PDF is refused: there is no DOCX table to pair)' },
    tables: { type: 'array', minItems: 1, maxItems: MAX_TABLE_SELECTION, items: { type: 'integer', minimum: 0 }, description: 'Optional 0-based top-level table indexes (the docx_read order), ascending and unique; default all. The pairing always runs on every table; this only narrows the answer' },
    thresholds: { type: 'object', description: 'Optional bounded overrides of the pairing tolerances (columnTolPt, regionTolPt) and of the #437 table-detection thresholds; the effective values are always echoed' },
    target: { type: 'object', properties: { path: { type: 'string', description: 'Optional absolute LOCAL path of a NEW .json file that receives the full result; without it the result is inline (capped)' } }, required: ['path'], additionalProperties: false },
  },
  required: ['fileId'],
  additionalProperties: false,
});

/** createDocxTableRenderGeometryTool(opts as createPdfReadCtx) -> { description, inputSchema, handler } */
function createDocxTableRenderGeometryTool(opts = {}) {
  const ctx = createPdfReadCtx({ ...opts, fs: opts.fs || fsDefault });
  return {
    description: 'READ-ONLY: for a SAVED docx (by Nextcloud fileId) PAIR each top-level table of the document with its place in the RENDER of the same bytes: per table the status (PAIRED | PAIRED_SPILLS | PARTIAL | UNPAIRED | AMBIGUOUS), a categorical confidence with its basis, named flags '
      + '(repeated header, a row split across pages, a cantSplit row the render split anyway, a nested table drawn as a refined grid, identical tables paired by order only), and per cell its (table, row, cell) position, grid span and the page boxes in PDF points. '
      + 'The geometry is the RENDERED layout of THIS engine at THIS render, not a property of the document; an unsaved editor state is invisible; a table that cannot be paired gets its status and evidence, never guessed boxes. The document is never edited; writes only an optional NEW local .json.',
    inputSchema: INPUT_SCHEMA,
    handler: args => docxTableRenderGeometry(ctx, args),
  };
}

module.exports = { createDocxTableRenderGeometryTool, docxTableRenderGeometry, validateRequest, assemble, MAX_TABLE_SELECTION };
