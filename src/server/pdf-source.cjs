'use strict';

/**
 * GH #461 + #435 U1 (design: docs/GH461-435-U0-READ-CONTRACT-DESIGN-20261123.md sections 1, 3, 4): get the PDF bytes a read tool will work
 * on from ONE Nextcloud fileId -- a reference PDF as it is, a saved DOCX rendered through ROUTE_II first -- and run the fail-closed gates
 * that are common to every PDF read tool. NEVER trusts a file extension: the bytes are classified by their own magic.
 *
 * Gates, in order (each a named refusal { ok:false, stage, code, reason }):
 *   source read refused  -> the ncSource code passes through (CONTROLLED_ACCESS_ERROR / ACCESS_DENIED / NOT_FOUND / BROKER_UNAVAILABLE ...)
 *   PDF_TOO_LARGE        -> source bytes over limits.maxBytes (checked BEFORE any parser sees them)
 *   SOURCE_NOT_PDF_NOR_DOCX
 *   (docx) the render refusal passes through (DS_* / BROKER_* ...), a non-PDF render answer is DS_OUTPUT_NOT_PDF
 *   PDF_ENCRYPTED        -> the PDF needs a USER password to open (pdfinfo answers "Incorrect password"). No decryption attempt, no password argument.
 *                           DECISION (owner-side dispatcher, U0c M6): an OWNER-password-only PDF -- one poppler opens without any password -- is READ, and the
 *                           answer NAMES it: `encryption: { encrypted: true, userPasswordRequired: false, permissions: { print, copy, change, addNotes }, algorithm }`
 *                           (from pdfinfo). The permission flags are REPORTED, never enforced (a read-only geometry / preview of the user's own document).
 *   PDF_MALFORMED        -> pdfinfo failed (any other reason) or reported no pages
 * The page-count limit is a separate pure function (checkPageLimit): it depends on the `pages` the CALLER selected.
 */

const crypto = require('node:crypto');
const { zipPartNames } = require('./document-create-tool.cjs');

const FILE_ID = /^[0-9]{1,15}$/;
const DOCX_PARTS = ['[Content_Types].xml', 'word/document.xml'];
const DEFAULT_LIMITS = Object.freeze({ maxBytes: 25 * 1024 * 1024, maxPages: 100 }); // (start) values of the design -- proposals, set by the handlers

const refuse = (stage, code, reason, extra = {}) => ({ ok: false, stage, code, reason, ...extra });
const sha256Hex = buf => crypto.createHash('sha256').update(buf).digest('hex');

/** 'pdf' | 'docx' | null -- by the bytes' own magic, never the file name */
function classifyBytes(bytes) {
  if (!Buffer.isBuffer(bytes) || bytes.length < 5) return null;
  if (bytes.toString('latin1', 0, 5) === '%PDF-') return 'pdf';
  const names = zipPartNames(bytes);
  if (names && DOCX_PARTS.every(n => names.includes(n))) return 'docx';
  return null;
}

/** the trailer references an /Encrypt dictionary (indirect or inline) -- measured visible on both U0c encrypted fixtures, absent on a plain PDF. A HINT only: the gate is pdfinfo's own answer. */
const hasEncryptMarker = bytes => /\/Encrypt\s*(\d+\s+\d+\s+R|<<)/.test(bytes.toString('latin1'));

/** pdfinfo's `Encrypted:` line -> { encrypted:false } | { encrypted:true, userPasswordRequired:false, permissions:{...booleans}, algorithm } | null (no such line: not measured, never guessed).
 * Measured shapes: `Encrypted:       no` and `Encrypted:       yes (print:no copy:yes change:yes addNotes:yes algorithm:RC4)`. */
function encryptionOfPdfinfo(text) {
  const m = /^Encrypted:\s*(no|yes)\b(?:\s*\(([^)]*)\))?\s*$/m.exec(String(text || ''));
  if (!m) return null;
  if (m[1] === 'no') return { encrypted: false };
  const permissions = {}; let algorithm = null;
  for (const kv of String(m[2] || '').split(/\s+/).filter(Boolean)) {
    const [k, v] = kv.split(':');
    if (k === 'algorithm') algorithm = v || null;
    else if (v === 'yes' || v === 'no') permissions[k] = v === 'yes';
  }
  return { encrypted: true, userPasswordRequired: false, permissions, algorithm };
}

/** the pages of a `pdfinfo` text -> a positive integer or null */
function pagesOfPdfinfo(text) {
  const m = /^Pages:\s*(\d+)\s*$/m.exec(String(text || ''));
  const n = m ? Number(m[1]) : NaN;
  return Number.isInteger(n) && n > 0 ? n : null;
}

/** pageCount + the caller's selection -> null (fine) | a refusal. `selected` = the explicit page list or null for "all". */
function checkPageLimit(pageCount, selected, maxPages = DEFAULT_LIMITS.maxPages) {
  if (Array.isArray(selected) && selected.length) {
    const bad = selected.filter(p => !Number.isInteger(p) || p < 1 || p > pageCount);
    if (bad.length) return refuse('VALIDATE', 'BAD_REQUEST', `page(s) out of range 1..${pageCount}: ${bad.join(', ')}`);
    return selected.length > maxPages ? refuse('VALIDATE', 'PDF_PAGE_LIMIT', `${selected.length} pages selected, the limit is ${maxPages}`) : null;
  }
  return pageCount > maxPages ? refuse('VALIDATE', 'PDF_PAGE_LIMIT', `the PDF has ${pageCount} pages, the limit is ${maxPages}; name the pages you need`) : null;
}

/**
 * acquirePdf({ ncSource, convertDocx, poppler, limits }, fileId) ->
 *   { ok:true, bytes (the PDF), sourceKind:'pdf'|'docx', sourceSha256, pdfSha256, pageCount, engine? } | refusal
 * `convertDocx(docxBytes)` -> { ok:true, bytes, engine } | refusal -- production: require('./docx-render-pdf-tool.cjs').convert bound to a ROUTE_II ctx. Injected, so this module holds no broker knowledge.
 */
async function acquirePdf(ctx, fileId) {
  const limits = { ...DEFAULT_LIMITS, ...(ctx.limits || {}) };
  if (typeof fileId !== 'string' || !FILE_ID.test(fileId)) return refuse('VALIDATE', 'BAD_REQUEST', 'fileId must be a numeric string');
  const read = await ctx.ncSource.readPackage(fileId);
  if (!read.ok) return refuse('FETCH', read.code, read.detail || 'the source document could not be read');
  const sourceBytes = read.bytes;
  if (sourceBytes.length > limits.maxBytes) return refuse('VALIDATE', 'PDF_TOO_LARGE', `the source is ${sourceBytes.length} bytes, the limit is ${limits.maxBytes}`);
  const sourceKind = classifyBytes(sourceBytes);
  if (!sourceKind) return refuse('FETCH', 'SOURCE_NOT_PDF_NOR_DOCX', 'the fileId points at neither a PDF nor a readable docx package');

  let pdfBytes = sourceBytes; let engine;
  if (sourceKind === 'docx') {
    const rendered = await ctx.convertDocx(sourceBytes);
    if (!rendered || rendered.ok !== true) return rendered && rendered.ok === false ? rendered : refuse('CONVERT', 'DS_NO_OUTPUT', 'the render step answered nothing usable');
    if (classifyBytes(rendered.bytes) !== 'pdf') return refuse('CONVERT', 'DS_OUTPUT_NOT_PDF', 'the render step returned bytes that are not a PDF');
    pdfBytes = rendered.bytes; engine = rendered.engine;
  }
  const info = await ctx.poppler.withTempPdf(pdfBytes, file => ctx.poppler.run('pdfinfo', [file]));
  if (!info.ok) {
    if (info.code !== 'POPPLER_FAILED') return info;
    if (/incorrect password/i.test(`${info.stderr || ''} ${info.reason || ''}`)) return refuse('VALIDATE', 'PDF_ENCRYPTED', 'the PDF needs a user password to open; no decryption is attempted');
    return refuse('VALIDATE', 'PDF_MALFORMED', `pdfinfo could not read the PDF: ${info.stderr || info.reason}`.slice(0, 300));
  }
  const pageCount = pagesOfPdfinfo(info.stdout);
  if (pageCount === null) return refuse('VALIDATE', 'PDF_MALFORMED', 'pdfinfo reported no pages');
  const encryption = encryptionOfPdfinfo(info.stdout);
  return { ok: true, bytes: pdfBytes, sourceKind, sourceSha256: sha256Hex(sourceBytes), pdfSha256: sha256Hex(pdfBytes), pageCount, ...(encryption ? { encryption } : {}), ...(engine ? { engine } : {}), ...(sourceKind === 'docx' ? { sourceBytes } : {}) };
}

module.exports = { acquirePdf, classifyBytes, hasEncryptMarker, encryptionOfPdfinfo, pagesOfPdfinfo, checkPageLimit, DEFAULT_LIMITS };
