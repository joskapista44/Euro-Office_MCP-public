'use strict';

/**
 * GH #305 -- `document_create`: a NEW docx | xlsx | pptx, produced by DocBuilder and written to a target the caller names.
 * Owner decisions (owner channel, 2026-10-29/30): "A: DocBuilder creates, then co-editing edits"; the MCP is target
 * independent and runs no authorization round of its own -- the user writes wherever the target lets them; this holds for
 * every format.
 *
 *   1. the format's minimal seed (document-create-seeds.cjs) -> DocBuilder through the broker's `ds_job` op
 *      (OpenFile / SaveFile, returnDoc) -> the returned bytes, checked to be a package of the asked format;
 *   2. the bytes -> ONE target adapter:
 *        local      an absolute path on this host; an existing file is never replaced (exclusive create)
 *        nextcloud  a path in the requester's own files, through the broker's create-only `nc_webdav` PUT (the broker
 *                   sends If-None-Match: *, so an existing file answers 412); the answer carries the new fileId, which
 *                   the co-editing tools take next.
 *
 * GH #490 U3: a docx request may carry `content.paragraphs` = [{ text, style? }] -- the new document then holds exactly those
 * paragraphs, in that order, in the named built-in paragraph style (the seed's empty paragraph is replaced, not kept in front).
 * The DocBuilder script writes them before SaveFile; everything else (target adapters, never-replace) is unchanged.
 *
 * What it does NOT do: overwrite, ask any authority whether the write is allowed (the target answers that), or accept a
 * requester identity (the requester is the token owner, as on every broker route). Never throws: every outcome is one
 * { ok, stage, code, ... } answer.
 */

const crypto = require('node:crypto');
const fsDefault = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { SEEDS } = require('./document-create-seeds.cjs');
const { IDENTITY_KEYS } = require('./broker-config-source.cjs');

const FORMATS = Object.freeze(['docx', 'xlsx', 'pptx']);
const TARGET_KINDS = Object.freeze(['local', 'nextcloud']);
const MAIN_PART = Object.freeze({ docx: 'word/document.xml', xlsx: 'xl/workbook.xml', pptx: 'ppt/presentation.xml' });
const PARAGRAPH_STYLES = Object.freeze(['Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'Title']);
const MAX_PARAGRAPHS = 200;
const LOOPBACK_URL = /^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?\//;

const refuse = (stage, code, reason, extra = {}) => ({ ok: false, stage, code, reason, ...extra });

/** The part names of a zip, from its central directory; null when the bytes are not a readable zip. */
function zipPartNames(buf) {
  const end = buf.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  if (buf.length < 22 || buf.readUInt32LE(0) !== 0x04034b50 || end < 0 || end + 22 > buf.length) return null;
  const names = [];
  let p = buf.readUInt32LE(end + 16);
  for (let i = buf.readUInt16LE(end + 10); i > 0; i -= 1) {
    if (p + 46 > buf.length || buf.readUInt32LE(p) !== 0x02014b50) return null;
    const n = buf.readUInt16LE(p + 28);
    names.push(buf.subarray(p + 46, p + 46 + n).toString('utf8'));
    p += 46 + n + buf.readUInt16LE(p + 30) + buf.readUInt16LE(p + 32);
  }
  return names;
}

const EXISTS = 'the target file already exists; it is never replaced';
const bad = reason => refuse('VALIDATE', 'BAD_REQUEST', reason);
const isObject = v => typeof v === 'object' && v !== null && !Array.isArray(v);
const others = (obj, allowed) => Object.keys(obj).filter(k => !allowed.includes(k));

/** the shape of `target.path` for its kind and format -> a refusal reason, or null */
function pathProblem(kind, p, format) {
  if (typeof p !== 'string' || !p || p.includes('\0') || p.includes('\\')) return 'target.path must be a non-empty path';
  if (path.extname(p).toLowerCase() !== `.${format}`) return `target.path must end in .${format}`;
  if (kind === 'local') return path.isAbsolute(p) ? null : 'a local target.path must be absolute';
  const relative = !p.startsWith('/') && p.split('/').every(seg => seg !== '' && seg !== '.' && seg !== '..');
  return relative ? null : 'a nextcloud target.path is relative to the requester\'s files root, without empty, "." or ".." segments';
}

/** the `target` object -> a refusal reason, or null */
function targetProblem(target, format) {
  if (!isObject(target)) return 'target must be an object';
  const identity = Object.keys(target).filter(k => IDENTITY_KEYS.test(k));
  if (identity.length) return `identity-bearing argument(s) refused: target.${identity.join(', target.')} -- the requester is the authenticated token owner`;
  const unknown = others(target, ['kind', 'path']);
  if (unknown.length) return `unknown target field(s): ${unknown.join(', ')}`;
  if (!TARGET_KINDS.includes(target.kind)) return `target.kind must be one of ${TARGET_KINDS.join(' | ')}`;
  return pathProblem(target.kind, target.path, format);
}

// GH #391 U1: the common first-attempt guess -- passing the body text straight to document_create.
// Named here, in the refusal itself, rather than left to the tool description alone (GH #307/#387):
// a new document is always EMPTY, and its first paragraph is written afterward.
const FIRST_PARAGRAPH_HINT = 'a new document is created EMPTY; write its first paragraph afterward with docx_execute_task '
  + '{ intent: "rewrite_paragraph", selector: { emptyDocument: true }, text: "..." }';

/** `content` (docx only) -> a refusal reason, or null */
function contentProblem(content, format) {
  if (format !== 'docx') return `content is only supported for docx, not ${format}`;
  if (!isObject(content)) return 'content must be an object';
  const unknown = others(content, ['paragraphs']);
  if (unknown.length) return `unknown content field(s): ${unknown.join(', ')}`;
  const list = content.paragraphs;
  if (!Array.isArray(list) || list.length === 0) return 'content.paragraphs must be a non-empty list';
  if (list.length > MAX_PARAGRAPHS) return `content.paragraphs holds at most ${MAX_PARAGRAPHS} paragraphs`;
  for (let i = 0; i < list.length; i += 1) {
    const item = list[i];
    if (!isObject(item)) return `content.paragraphs[${i}] must be an object`;
    const extra = others(item, ['text', 'style']);
    if (extra.length) return `content.paragraphs[${i}]: unknown field(s): ${extra.join(', ')}`;
    if (typeof item.text !== 'string') return `content.paragraphs[${i}].text must be a string`;
    if (item.style !== undefined && !PARAGRAPH_STYLES.includes(item.style)) return `content.paragraphs[${i}].style must be one of ${PARAGRAPH_STYLES.join(' | ')}`;
  }
  return null;
}

function validateRequest(args) {
  if (!isObject(args)) return bad('arguments must be an object');
  const extra = others(args, ['format', 'target', 'content']);
  if (extra.length) return bad(`unknown argument(s): ${extra.join(', ')}${extra.includes('paragraph') ? ` -- ${FIRST_PARAGRAPH_HINT}` : ''}`);
  if (!FORMATS.includes(args.format)) return bad(`format must be one of ${FORMATS.join(' | ')}`);
  const problem = targetProblem(args.target, args.format);
  if (problem) return bad(problem);
  if (args.content !== undefined) {
    const cp = contentProblem(args.content, args.format);
    if (cp) return bad(cp);
    return { ok: true, format: args.format, target: { kind: args.target.kind, path: args.target.path }, paragraphs: args.content.paragraphs.map(({ text, style }) => ({ text, style: style === undefined ? 'Normal' : style })) };
  }
  return { ok: true, format: args.format, target: { kind: args.target.kind, path: args.target.path } };
}

/** One broker call -> { status, body } | { denied } | { unavailable }. `ctx`: { brokerUrl, instance, timeoutMs, fetchImpl, token }. */
async function brokerCall(ctx, payload) {
  let bearer = '';
  try { bearer = ctx.token(); } catch { /* no own token: refused below */ }
  if (!bearer) return { denied: 'the agent identity (own token) is unavailable' };
  try {
    const r = await ctx.fetchImpl(ctx.brokerUrl, {
      method: 'POST',
      headers: { Authorization: `Bearer ${bearer}`, 'Content-Type': 'application/json' },
      body: JSON.stringify({ instance: ctx.instance, ...payload }),
      signal: AbortSignal.timeout(ctx.timeoutMs),
    });
    return { status: r.status, body: (await r.json().catch(() => null)) || {} };
  } catch (err) {
    const late = err && (err.name === 'TimeoutError' || err.name === 'AbortError');
    return { unavailable: late ? 'the broker did not answer in time' : 'the broker did not answer' };
  }
}

function brokerRefusal(stage, r) {
  if (r.denied) return refuse(stage, 'CONTROLLED_ACCESS_ERROR', r.denied);
  if (r.unavailable) return refuse(stage, 'BROKER_UNAVAILABLE', r.unavailable);
  const code = typeof r.body.code === 'string' ? ` ${r.body.code}` : '';
  let cls = 'BROKER_REQUEST_INVALID';
  if (r.status === 401 || r.status === 403) cls = 'CONTROLLED_ACCESS_ERROR';
  else if (r.status >= 500) cls = 'BROKER_UNAVAILABLE';
  return refuse(stage, cls, `broker HTTP ${r.status}${code}`);
}

/** DocBuilder (broker ds_job) on the format's seed -> { ok:true, bytes } | refusal */
/**
 * The DocBuilder script. Without content: open the seed, save. With `paragraphs` (docx): every requested style is resolved
 * BEFORE the first write (an unresolved one throws, nothing is saved), the paragraphs go in front of the seed's empty
 * paragraph, which is then removed. The data travels as one JSON literal (U+2028/2029 escaped), never spliced into code.
 */
function buildScript(format, paragraphs) {
  const save = `builder.SaveFile("${format}", "created.${format}");\nbuilder.CloseFile();\n`;
  if (!paragraphs) return `builder.OpenFile("__DOC_URL__");\n${save}`;
  const data = JSON.stringify(paragraphs).replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  return `builder.OpenFile("__DOC_URL__");
var doc = Api.GetDocument();
var items = ${data};
var styles = [];
for (var i = 0; i < items.length; i += 1) {
  var s = doc.GetStyle(items[i].style);
  if (!s || typeof s.GetName !== 'function' || s.GetName() !== items[i].style) throw new Error('style not found: ' + items[i].style);
  styles.push(s);
}
for (var k = 0; k < items.length; k += 1) {
  var p = Api.CreateParagraph();
  if (items[k].text) p.AddText(items[k].text);
  p.SetStyle(styles[k]);
  doc.AddElement(k, p);
}
doc.RemoveElement(items.length);
${save}`;
}

async function build(ctx, format, paragraphs) {
  const script = buildScript(format, paragraphs);
  const traceId = `document-create-${format}-${crypto.randomBytes(4).toString('hex')}`;
  const r = await brokerCall(ctx, { op: 'ds_job', script, documentBase64: SEEDS[format]().toString('base64'), returnDoc: true, traceId });
  if (r.status !== 200) return brokerRefusal('BUILD', r);
  // the job's ok/outcome is NOT the verdict (docx answers ok:false "unchanged" for a good save): the returned bytes are
  const b64 = r.body.documentBase64;
  if (typeof b64 !== 'string' || !b64) return refuse('BUILD', 'DOCBUILDER_NO_OUTPUT', `DocBuilder returned no document (outcome ${String(r.body.outcome)})`);
  const bytes = Buffer.from(b64, 'base64');
  const names = zipPartNames(bytes) || [];
  if (!names.includes('[Content_Types].xml') || !names.includes(MAIN_PART[format])) return refuse('BUILD', 'DOCBUILDER_OUTPUT_INVALID', `the returned bytes are not a ${format} package`);
  return { ok: true, bytes };
}

const LOCAL_ERRORS = Object.freeze({
  EEXIST: ['TARGET_EXISTS', EXISTS],
  ENOENT: ['TARGET_PARENT_MISSING', 'the target folder does not exist'],
  EACCES: ['ACCESS_DENIED', 'the target folder is not writable'],
  EPERM: ['ACCESS_DENIED', 'the target folder is not writable'],
  EROFS: ['ACCESS_DENIED', 'the target folder is not writable'],
});

/** exclusive create: an existing file -- even one that appeared since the pre-check -- is never replaced */
function writeLocal(fs, p, bytes) {
  try {
    fs.writeFileSync(p, bytes, { flag: 'wx' });
    return { ok: true, fields: {} };
  } catch (e) {
    const code = (e && e.code) || 'ERR';
    const [c, reason] = LOCAL_ERRORS[code] || ['TARGET_WRITE_FAILED', `local write failed (${code})`];
    return refuse('WRITE', c, reason);
  }
}

// the Nextcloud status the broker relays for a refused create-only PUT
const NC_ERRORS = Object.freeze({
  412: ['TARGET_EXISTS', EXISTS],
  409: ['TARGET_PARENT_MISSING', 'the target folder does not exist'],
  401: ['ACCESS_DENIED', 'Nextcloud refused the write'],
  403: ['ACCESS_DENIED', 'Nextcloud refused the write'],
});

/** the broker's create-only PUT, then the new fileId */
async function writeNextcloud(ctx, p, bytes) {
  const put = await brokerCall(ctx, { op: 'nc_webdav', root: 'files', method: 'PUT', path: p, dataBase64: bytes.toString('base64') });
  if (put.status !== 200) return brokerRefusal('WRITE', put);
  const s = put.body.status;
  if (s !== 201) {
    const [c, reason] = NC_ERRORS[s] || ['TARGET_WRITE_FAILED', `Nextcloud answered ${String(s)}`];
    return refuse('WRITE', c, reason);
  }
  const id = await brokerCall(ctx, { op: 'nc_webdav', root: 'files', method: 'PROPFIND', propfindKind: 'fileid', path: p });
  const raw = id.status === 200 ? id.body.fileid : undefined;
  // created, but without a fileId the caller cannot go on to co-editing: say so, do not hide it
  if (raw === undefined || raw === null) return { ok: true, fields: { fileId: null, fileIdUnavailable: 'created, but the fileId lookup did not answer' } };
  return { ok: true, fields: { fileId: String(raw) } };
}

const INPUT_SCHEMA = Object.freeze({
  type: 'object',
  properties: {
    format: { type: 'string', enum: [...FORMATS] },
    content: {
      type: 'object',
      description: 'OPTIONAL, docx only: the new document\'s initial body. The document then holds exactly these paragraphs, in this order.',
      properties: {
        paragraphs: {
          type: 'array',
          minItems: 1,
          maxItems: MAX_PARAGRAPHS,
          items: {
            type: 'object',
            properties: {
              text: { type: 'string' },
              style: { type: 'string', enum: [...PARAGRAPH_STYLES], description: 'a built-in paragraph style; default Normal' },
            },
            required: ['text'],
            additionalProperties: false,
          },
        },
      },
      required: ['paragraphs'],
      additionalProperties: false,
    },
    target: {
      type: 'object',
      properties: {
        kind: { type: 'string', enum: [...TARGET_KINDS] },
        path: { type: 'string', description: 'local: an absolute path; nextcloud: a path relative to your files root. Must end in .<format>.' },
      },
      required: ['kind', 'path'],
      additionalProperties: false,
    },
  },
  required: ['format', 'target'],
  additionalProperties: false,
});

/** everything decidable before DocBuilder runs -> the validated request, or a refusal */
function precheck(ctx, args) {
  const v = validateRequest(args);
  if (!v.ok) return v;
  if (v.target.kind === 'local' && ctx.fs.existsSync(v.target.path)) return refuse('VALIDATE', 'TARGET_EXISTS', EXISTS);
  if (typeof ctx.brokerUrl !== 'string' || !LOOPBACK_URL.test(ctx.brokerUrl)) return refuse('BUILD', 'BROKER_REQUEST_INVALID', 'no loopback broker configured');
  return v;
}

async function createDocument(ctx, args) {
  const v = precheck(ctx, args);
  if (!v.ok) return v;
  const built = await build(ctx, v.format, v.paragraphs);
  if (!built.ok) return built;
  const written = v.target.kind === 'local' ? writeLocal(ctx.fs, v.target.path, built.bytes) : await writeNextcloud(ctx, v.target.path, built.bytes);
  if (!written.ok) return written;
  const sha256 = crypto.createHash('sha256').update(built.bytes).digest('hex');
  return { ok: true, format: v.format, target: v.target, bytes: built.bytes.length, sha256, ...written.fields };
}

/**
 * createDocumentCreateTool({ brokerUrl, instance, timeoutMs, env, fetchImpl, readToken, fs }) -> { description, inputSchema, handler }.
 * `fetchImpl` / `readToken` / `fs`: test seams.
 */
function createDocumentCreateTool({ brokerUrl, instance = 'production', timeoutMs = 60000, env = process.env, fetchImpl = (...a) => globalThis.fetch(...a), readToken = null, fs = fsDefault } = {}) {
  const tokenPath = env.EURO_OFFICE_MCP_TOKEN_PATH || path.join(os.homedir(), '.agent-token');
  const ctx = { brokerUrl, instance, timeoutMs, fetchImpl, fs, token: readToken || (() => fs.readFileSync(tokenPath, 'utf8').trim()) };
  return {
    description: 'Create a NEW docx, xlsx or pptx with DocBuilder and write it to a local path or to a path in your Nextcloud files. '
      + 'Never replaces an existing file. A nextcloud target answers the new fileId, which the co-editing tools take for every further edit. '
      + 'A new docx is EMPTY by default: its body is a single paragraph with no text (GH #307/#387). For a docx you may pass content.paragraphs '
      + '[{ text, style? }] (1..200; style Normal | Heading 1 | Heading 2 | Heading 3 | Title) and the new document holds exactly those paragraphs. '
      + 'Without content, to write that first paragraph, use '
      + 'docx_execute_task with { intent: "rewrite_paragraph", selector: { emptyDocument: true }, text: "..." } -- NOT insert_paragraph_before/after, '
      + 'which anchor by searching for existing text and refuse against this empty paragraph by name.',
    inputSchema: INPUT_SCHEMA,
    handler: args => createDocument(ctx, args),
  };
}

// GH #460 U2: pathProblem/writeLocal/EXISTS exported for reuse by docx-render-pdf-tool.cjs, the
// SAME local-target discipline (absolute path, exclusive create, the SAME error-code mapping) --
// pathProblem's `format` argument already takes any extension string, not just FORMATS' three.
// R3c: brokerCall/brokerRefusal exported for the same reuse -- docx-render-pdf-tool.cjs carried a byte-identical copy of
// both (the SAME broker-call shape and refusal mapping), now this one.
module.exports = { createDocumentCreateTool, validateRequest, buildScript, PARAGRAPH_STYLES, zipPartNames, FORMATS, TARGET_KINDS, pathProblem, writeLocal, EXISTS, brokerCall, brokerRefusal };
