'use strict';

/**
 * GH #460 U2 (tracker #370) -- `docx_render_pdf`: a READ-ONLY render of a SAVED
 * docx (by fileId, the SAME identification pattern read-tools.cjs's own read_core_properties
 * uses -- nc-webdav-v2-source.cjs's createNcWebdavV2Source, the broker's own token, no editor
 * session) to a PDF, through ROUTE_II (the ds_job broker's DocBuilder, the EXACT shape
 * document-create-tool.cjs's own `build()` already uses to create files -- only the output
 * format changes to "pdf" and the input is an EXISTING document's bytes, not a seed). The PDF is
 * written to a LOCAL path the caller names, through the SAME local-target discipline
 * document-create-tool.cjs's own `pathProblem`/`writeLocal` already enforce (absolute path,
 * exclusive create -- an existing file is never replaced) -- reused directly, never Nextcloud.
 *
 * MI NEM (this unit's own stated boundary, GH #460 U1d LIVE review):
 *   - the PDF is an inspection/verification artifact ONLY -- there is no PDF Editor API and no
 *     PDF editing anywhere in this tool, and this tool NEVER claims the PDF is byte-identical to
 *     anything but itself (no "matches the original" claim of any kind).
 *   - no rasterization, no content comparison against the source -- that is a LATER unit's job
 *     (GH #461/#462), not this one's.
 *   - ROUTE_I (the editor's own asc_DownloadAs) is not used here -- the project's own priority
 *     call (GH #460 U1 LIVE review): ROUTE_II only, while it is reachable.
 *
 * `engine`: whatever the DS's own ds_job answer actually names as the rendering engine -- there
 * is no established field for this today (measured: no ds_job response in this codebase carries
 * one), so this is named 'unobservable' rather than guessed, and will start reporting a real
 * value the moment a future DS answer actually carries one, with NO code change needed here.
 */

const crypto = require('node:crypto');
const fsDefault = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { createNcWebdavV2Source } = require('./nc-webdav-v2-source.cjs');
const { zipPartNames, pathProblem, writeLocal, EXISTS, brokerCall, brokerRefusal } = require('./document-create-tool.cjs');
const { IDENTITY_KEYS } = require('./broker-config-source.cjs');
const { normalizedSha256, pdfHeaderConfirmed, countPdfPages } = require('./pdf-bytes.cjs');

const FILE_ID = /^[0-9]{1,15}$/;
const DOCX_MAIN_PART = 'word/document.xml';
const LOOPBACK_URL = /^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?\//;

const refuse = (stage, code, reason, extra = {}) => ({ ok: false, stage, code, reason, ...extra });
const bad = reason => refuse('VALIDATE', 'BAD_REQUEST', reason);
const isObject = v => typeof v === 'object' && v !== null && !Array.isArray(v);
const others = (obj, allowed) => Object.keys(obj).filter(k => !allowed.includes(k));
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

/** the `target` object -> a refusal reason, or null -- the SAME discipline document-create-
 * tool.cjs's own targetProblem uses, narrowed to local-only (this tool never writes to
 * Nextcloud, per the card's own MI NEM). */
function targetProblem(target) {
  if (!isObject(target)) return 'target must be an object';
  const identity = Object.keys(target).filter(k => IDENTITY_KEYS.test(k));
  if (identity.length) return `identity-bearing argument(s) refused: target.${identity.join(', target.')} -- the requester is the authenticated token owner`;
  const unknown = others(target, ['path']);
  if (unknown.length) return `unknown target field(s): ${unknown.join(', ')}`;
  return pathProblem('local', target.path, 'pdf');
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const extra = others(args, ['fileId', 'target']);
  if (extra.length) return bad(`unknown argument(s): ${extra.join(', ')}`);
  if (typeof args.fileId !== 'string' || !FILE_ID.test(args.fileId)) return bad('fileId must be a numeric string');
  const problem = targetProblem(args.target);
  if (problem) return bad(problem);
  return { ok: true, fileId: args.fileId, target: { path: args.target.path } };
}

/** everything decidable before any network call -> the validated request, or a refusal */
function precheck(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', EXISTS);
  if (typeof ctx.brokerUrl !== 'string' || !LOOPBACK_URL.test(ctx.brokerUrl)) return refuse('FETCH', 'BROKER_REQUEST_INVALID', 'no loopback broker configured');
  return v;
}

/** the saved docx's own bytes, by fileId -- ncSource.readPackage already validates the fileId
 * shape and the loopback broker URL on its own, but a readable DOCX package is this tool's own
 * requirement (a readable file that is not docx must be named here, not treated as success). */
async function fetchSource(ctx, fileId) {
  const pkg = await ctx.ncSource.readPackage(fileId);
  if (!pkg.ok) return refuse('FETCH', pkg.code, pkg.detail || 'the source document could not be read');
  const names = zipPartNames(pkg.bytes) || [];
  if (!names.includes('[Content_Types].xml') || !names.includes(DOCX_MAIN_PART)) return refuse('FETCH', 'SOURCE_NOT_DOCX', 'the fileId does not point at a readable docx package');
  return { ok: true, bytes: pkg.bytes };
}

/** ROUTE_II: ds_job DocBuilder OpenFile/SaveFile("pdf")/CloseFile on the fetched bytes -- the
 * SAME script shape document-create-tool.cjs's own build() uses, output format fixed to "pdf". */
async function convert(ctx, docxBytes) {
  const script = 'builder.OpenFile("__DOC_URL__");\nbuilder.SaveFile("pdf", "render.pdf");\nbuilder.CloseFile();\n';
  const traceId = `docx-render-pdf-${crypto.randomBytes(4).toString('hex')}`;
  const r = await brokerCall(ctx, { op: 'ds_job', script, documentBase64: docxBytes.toString('base64'), returnDoc: true, traceId });
  if (r.status !== 200) return brokerRefusal('CONVERT', r);
  // the job's own ok/outcome is NOT the verdict (GH #460 U1 LIVE review, the SAME discipline
  // document-create-tool.cjs's own build() already documents): the returned bytes are.
  const b64 = r.body.documentBase64;
  if (typeof b64 !== 'string' || !b64) return refuse('CONVERT', 'DS_NO_OUTPUT', `the DS returned no document (outcome ${String(r.body.outcome)})`);
  const bytes = Buffer.from(b64, 'base64');
  if (!pdfHeaderConfirmed(bytes)) return refuse('CONVERT', 'DS_OUTPUT_NOT_PDF', 'the returned bytes are not a PDF (missing %PDF- header)');
  // whatever the DS's own answer actually names as the engine -- never guessed (see module header)
  const engine = typeof r.body.engine === 'string' && r.body.engine ? r.body.engine : 'unobservable';
  return { ok: true, bytes, engine };
}

/**
 * GH #442 U3: fetchSource+convert, extracted so a SECOND caller (read_shapes'
 * own opt-in `renderOverflow`, read-tools.cjs) can get the rendered bytes without writing them
 * anywhere -- renderPdf()'s own local-target discipline (precheck/writeLocal) is specific to the
 * STANDALONE tool's own contract (a path the caller names, never overwritten) and has no meaning
 * for a transient, always-deleted-by-ITS-OWN-caller temp file. Behavior-preserving: renderPdf()
 * below now calls this instead of repeating fetchSource+convert inline.
 */
async function renderToBytes(ctx, fileId) {
  const source = await fetchSource(ctx, fileId);
  if (!source.ok) return source;
  const rendered = await convert(ctx, source.bytes);
  if (!rendered.ok) return rendered;
  return { ok: true, sourceBytes: source.bytes, pdfBytes: rendered.bytes, engine: rendered.engine };
}

async function renderPdf(ctx, args) {
  const v = precheck(ctx, args);
  if (!v.ok) return v;
  const rendered = await renderToBytes(ctx, v.fileId);
  if (!rendered.ok) return rendered;
  const written = writeLocal(ctx.fs, v.target.path, rendered.pdfBytes);
  if (!written.ok) return written;
  const pages = countPdfPages(rendered.pdfBytes);
  return {
    ok: true,
    fileId: v.fileId,
    target: v.target,
    pageCount: pages.count,
    ...(pages.count === null ? { pageCountUnavailable: pages.reason } : {}),
    sourceSha256: sha256Hex(rendered.sourceBytes),
    pdfSha256: sha256Hex(rendered.pdfBytes),
    normalizedSha256: normalizedSha256(rendered.pdfBytes),
    engine: rendered.engine,
  };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    fileId: { type: 'string', pattern: FILE_ID.source, description: 'Nextcloud fileId of the source docx' },
    target: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'An absolute local path to write the rendered PDF to. Must end in .pdf. Never overwrites an existing file.' },
      },
      required: ['path'],
      additionalProperties: false,
    },
  },
  required: ['fileId', 'target'],
  additionalProperties: false,
});

/**
 * createDocxRenderPdfTool({ brokerUrl, instance, timeoutMs, env, fetchImpl, readToken, fs, ncSource }) ->
 * { description, inputSchema, handler }. `fetchImpl` / `readToken` / `fs` / `ncSource`: test seams.
 */
/** GH #442 U3: the SAME token resolution createDocxRenderPdfTool already built inline -- named and
 * exported so a SECOND ctx (read-tools.cjs's own renderOverflow) can be built identically, not
 * re-derived. Behavior-preserving: createDocxRenderPdfTool below now calls this. */
function defaultTokenFn(env = process.env, fs = fsDefault, readToken = null) {
  const tokenPath = env.EURO_OFFICE_MCP_TOKEN_PATH || path.join(os.homedir(), '.agent-token');
  return readToken || (() => fs.readFileSync(tokenPath, 'utf8').trim());
}

function createDocxRenderPdfTool({ brokerUrl, instance = 'production', timeoutMs = 120000, env = process.env, fetchImpl = (...a) => globalThis.fetch(...a), readToken = null, fs = fsDefault, ncSource = null } = {}) {
  const token = defaultTokenFn(env, fs, readToken);
  const ctx = {
    brokerUrl, instance, timeoutMs, fetchImpl, fs, token,
    ncSource: ncSource || createNcWebdavV2Source({ brokerUrl, instance, timeoutMs, env, fetchImpl, readToken: token }),
  };
  return {
    description: 'Render a SAVED docx (by Nextcloud fileId) to a PDF for inspection, via DocBuilder (ROUTE_II). '
      + 'Writes to a LOCAL path you name; never overwrites an existing file, and never writes to Nextcloud. '
      + 'The PDF is a verification artifact only -- there is no editing of it, and this tool never claims the PDF matches the original exactly.',
    inputSchema: INPUT_SCHEMA,
    handler: args => renderPdf(ctx, args),
  };
}

module.exports = { createDocxRenderPdfTool, validateRequest, renderToBytes, defaultTokenFn, convert };
