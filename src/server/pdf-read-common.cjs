'use strict';

/**
 * GH #461 + #435 U2/U3 (design section 3): what the two read-only PDF tools (pdf_render_pages, pdf_page_geometry) share -- the request validation helpers and the
 * source context (the requester's OWN-token Nextcloud read, the ROUTE_II render of a saved DOCX, poppler, the limits). NOT registered anywhere (that is U4).
 */

const fsDefault = require('node:fs');
const path = require('node:path');
const { createNcWebdavV2Source } = require('./nc-webdav-v2-source.cjs');
const { convert, defaultTokenFn } = require('./docx-render-pdf-tool.cjs');
const { IDENTITY_KEYS } = require('./broker-config-source.cjs');
const { createPoppler } = require('./pdf-poppler.cjs');
const { DEFAULT_LIMITS } = require('./pdf-source.cjs');

const FILE_ID = /^[0-9]{1,15}$/;
const LOOPBACK_URL = /^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?\//;

const refuse = (stage, code, reason, extra = {}) => ({ ok: false, stage, code, reason, ...extra });
const bad = reason => refuse('VALIDATE', 'BAD_REQUEST', reason);
const isObject = v => typeof v === 'object' && v !== null && !Array.isArray(v);
const others = (obj, allowed) => Object.keys(obj).filter(k => !allowed.includes(k));

/** the object -> a refusal reason or null: identity-bearing keys (the requester is the token owner) and unknown keys, named */
function objectProblem(obj, what, allowed) {
  if (!isObject(obj)) return `${what} must be an object`;
  const identity = Object.keys(obj).filter(k => IDENTITY_KEYS.test(k));
  if (identity.length) return `identity-bearing argument(s) refused: ${what}.${identity.join(`, ${what}.`)} -- the requester is the authenticated token owner`;
  const unknown = others(obj, allowed);
  return unknown.length ? `unknown ${what} field(s): ${unknown.join(', ')}` : null;
}

/** `pages` -> null (all) | a validated ascending unique list of 1-based integers | a refusal. The range against the real page count is checked later (checkPageLimit). */
function pagesArg(pages, maxList = DEFAULT_LIMITS.maxPages) {
  if (pages === undefined) return { ok: true, pages: null };
  if (!Array.isArray(pages) || pages.length < 1 || pages.length > maxList) return bad(`pages must be an array of 1..${maxList} page numbers`);
  for (let i = 0; i < pages.length; i += 1) {
    if (!Number.isInteger(pages[i]) || pages[i] < 1) return bad('pages must be integers >= 1');
    if (i > 0 && pages[i] <= pages[i - 1]) return bad('pages must be ascending and unique');
  }
  return { ok: true, pages: pages.slice() };
}

/** the page numbers a request names: the explicit list, or 1..pageCount */
const selectedPages = (pageCount, pages) => (pages || Array.from({ length: pageCount }, (_v, i) => i + 1));

/**
 * createPdfReadCtx({ brokerUrl, instance, timeoutMs, env, fetchImpl, readToken, fs, ncSource, poppler, limits }) -> the ctx acquirePdf takes + { fs, brokerUrl }.
 * `fetchImpl` / `readToken` / `fs` / `ncSource` / `poppler`: test seams. The DOCX render is the SAME ROUTE_II `convert` docx_render_pdf uses, on the same token.
 */
function createPdfReadCtx({ brokerUrl, instance = 'production', timeoutMs = 120000, env = process.env, fetchImpl = (...a) => globalThis.fetch(...a), readToken = null, fs = fsDefault, ncSource = null, poppler = null, limits = {} } = {}) {
  const token = defaultTokenFn(env, fs, readToken);
  const renderCtx = { brokerUrl, instance, timeoutMs, fetchImpl, fs, token };
  return {
    fs, brokerUrl,
    ncSource: ncSource || createNcWebdavV2Source({ brokerUrl, instance, timeoutMs, env, fetchImpl, readToken: token }),
    convertDocx: bytes => convert(renderCtx, bytes),
    poppler: poppler || createPoppler({ env }),
    limits: { ...DEFAULT_LIMITS, ...limits },
  };
}

/** a configured loopback broker is a precondition of every read here (the source read AND the DOCX render go through it) */
const brokerProblem = ctx => (typeof ctx.brokerUrl !== 'string' || !LOOPBACK_URL.test(ctx.brokerUrl) ? refuse('FETCH', 'BROKER_REQUEST_INVALID', 'no loopback broker configured') : null);

/** the first line of a `<tool> -v` (poppler prints it on stderr) -> { name, version } -- 'unobservable' when the tool cannot say, never guessed */
async function engineOf(poppler, tool) {
  const r = await poppler.run(tool, ['-v']);
  const line = r.ok ? String(r.stderr || r.stdout || '').split('\n')[0].trim() : '';
  return { name: tool, version: line || 'unobservable' };
}

// R3c: the argument checks and the malformed-PDF refusals the READ tools carried as byte-identical copies (every
// READ tool already requires this module). popplerFailedOr / popplerUnreadableOr are the two refusal TEXTS the tools
// used -- "<what> failed: ..." and "<tool> could not read the PDF: ..." -- and stay two functions.
function pathProblem(p) {
  if (typeof p !== 'string' || !p || p.includes('\0') || p.includes('\\')) return 'target.path must be a non-empty path';
  if (path.extname(p).toLowerCase() !== '.json') return 'target.path must end in .json';
  return path.isAbsolute(p) && !p.split('/').includes('..') ? null : 'target.path must be absolute, without ".."';
}
function listArg(v, what, max, check) {
  if (v === undefined) return { ok: true, list: null };
  if (!Array.isArray(v) || v.length < 1 || v.length > max) return bad(`${what} must be an array of 1..${max} entries`);
  for (let i = 0; i < v.length; i += 1) { const p = check(v[i], i, v); if (p) return bad(p); }
  return { ok: true, list: v.slice() };
}
function dirProblem(dir) {
  if (typeof dir !== 'string' || !dir || dir.includes('\0') || dir.includes('\\')) return 'target.dir must be a non-empty path';
  if (!path.isAbsolute(dir)) return 'target.dir must be absolute';
  if (dir.split('/').includes('..') || path.normalize(dir) !== dir) return 'target.dir must be a normalised absolute directory path (no "..", not the root)';
  return null;
}
const popplerFailedOr = (r, what) => (r.code === 'POPPLER_FAILED' ? refuse('VALIDATE', 'PDF_MALFORMED', `${what} failed: ${r.stderr || r.reason}`.slice(0, 300)) : r);
const popplerUnreadableOr = (r, tool) => (r.code === 'POPPLER_FAILED' ? refuse('VALIDATE', 'PDF_MALFORMED', `${tool} could not read the PDF: ${r.stderr || r.reason}`.slice(0, 300)) : r);

module.exports = { FILE_ID, refuse, bad, isObject, objectProblem, pagesArg, selectedPages, createPdfReadCtx, brokerProblem, engineOf, pathProblem, listArg, dirProblem, popplerFailedOr, popplerUnreadableOr };
