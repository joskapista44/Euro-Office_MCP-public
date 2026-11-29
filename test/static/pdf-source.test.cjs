'use strict';

/**
 * GH #461 + #435 U1 offline: src/server/pdf-source.cjs -- classification by magic bytes, every named gate of the design's section 4 that belongs to the shared core,
 * each with a RED case that fails when its gate is removed. ncSource / convertDocx / poppler are fakes that RECORD their calls (no network, no DS, no poppler needed).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { SEEDS } = require('../../src/server/document-create-seeds.cjs');
const { acquirePdf, classifyBytes, hasEncryptMarker, encryptionOfPdfinfo, pagesOfPdfinfo, checkPageLimit } = require('../../src/server/pdf-source.cjs');

const PDF = Buffer.from('%PDF-1.4\n1 0 obj<</Type/Pages/Count 1>>endobj\ntrailer<< /Root 1 0 R >>\n%%EOF\n');
const DOCX = SEEDS.docx();
const FX = path.join(__dirname, '..', 'fixtures', 'pdf-read-contract');
const ENC_USER = fs.readFileSync(path.join(FX, 'encrypted-user-password.pdf'));
const ENC_OWNER = fs.readFileSync(path.join(FX, 'encrypted-owner-only.pdf'));
const INFO_1 = 'Title:          x\nPages:          1\nEncrypted:      no\n';

function ctxOf({ bytes, convert, info = { ok: true, stdout: INFO_1 }, limits } = {}) {
  const calls = { read: [], convert: [], pdfinfo: 0 };
  return {
    calls,
    ncSource: { readPackage: async id => { calls.read.push(id); return bytes === undefined ? { ok: false, code: 'NOT_FOUND', detail: 'no such file' } : bytes && bytes.ok === false ? bytes : { ok: true, bytes }; } },
    convertDocx: async b => { calls.convert.push(b.length); return convert ? convert(b) : { ok: true, bytes: PDF, engine: 'unobservable' }; },
    poppler: { withTempPdf: async (_b, fn) => fn('/tmp/x.pdf'), run: async () => { calls.pdfinfo += 1; return info; } },
    ...(limits ? { limits } : {}),
  };
}

test('classifyBytes: by magic, never by name -- PDF, DOCX, and everything else is null', () => {
  assert.equal(classifyBytes(PDF), 'pdf');
  assert.equal(classifyBytes(DOCX), 'docx');
  assert.equal(classifyBytes(Buffer.from('<html>not a pdf</html>')), null);
  assert.equal(classifyBytes(Buffer.alloc(2)), null);
  assert.equal(classifyBytes('%PDF-'), null);
});

test('hasEncryptMarker: both U0c-measured encrypted fixtures are seen, a plain PDF is not (RED both ways)', () => {
  assert.equal(hasEncryptMarker(ENC_USER), true);
  assert.equal(hasEncryptMarker(ENC_OWNER), true);
  assert.equal(hasEncryptMarker(PDF), false);
});

test('pagesOfPdfinfo: a real `Pages:` line; anything else or 0 is null', () => {
  assert.equal(pagesOfPdfinfo(INFO_1), 1);
  assert.equal(pagesOfPdfinfo('Pages:          0\n'), null);
  assert.equal(pagesOfPdfinfo('nothing here'), null);
  assert.equal(pagesOfPdfinfo(undefined), null);
});

test('acquirePdf: a reference PDF -> ok, sha256 of the SAME bytes, pageCount from pdfinfo, convertDocx never called', async () => {
  const c = ctxOf({ bytes: PDF });
  const r = await acquirePdf(c, '123');
  assert.equal(r.ok, true);
  assert.equal(r.sourceKind, 'pdf');
  assert.equal(r.pageCount, 1);
  assert.equal(r.sourceSha256, r.pdfSha256);
  assert.deepEqual(c.calls.convert, []);
  assert.deepEqual(c.calls.read, ['123']);
});

test('acquirePdf: a DOCX is rendered first; the PDF gates then run on the RENDERED bytes; engine is passed through', async () => {
  const c = ctxOf({ bytes: DOCX });
  const r = await acquirePdf(c, '7');
  assert.equal(r.ok, true);
  assert.equal(r.sourceKind, 'docx');
  assert.notEqual(r.sourceSha256, r.pdfSha256);
  assert.equal(r.engine, 'unobservable');
  assert.equal(c.calls.convert.length, 1);
});

test('acquirePdf (GH #452 U2, additive): a DOCX answer also carries `sourceBytes` = the package it read (the SAME bytes the sha256 is of); a PDF answer carries NO sourceBytes -- every other key is unchanged', async () => {
  const d = await acquirePdf(ctxOf({ bytes: DOCX }), '7');
  assert.equal(Buffer.isBuffer(d.sourceBytes), true); assert.equal(d.sourceBytes.equals(DOCX), true);
  assert.equal(d.sourceSha256, require('node:crypto').createHash('sha256').update(DOCX).digest('hex'));
  const p = await acquirePdf(ctxOf({ bytes: PDF }), '123');
  assert.equal('sourceBytes' in p, false);
  const rest = { ...d }; for (const k of ['sourceBytes', 'bytes', 'encryption']) delete rest[k]; assert.deepEqual(Object.keys(rest).sort(), ['engine', 'ok', 'pageCount', 'pdfSha256', 'sourceKind', 'sourceSha256']);
});

test('acquirePdf: bad fileId is refused BEFORE any read', async () => {
  const c = ctxOf({ bytes: PDF });
  for (const bad of ['abc', '', '12 3', 123, null]) assert.equal((await acquirePdf(c, bad)).code, 'BAD_REQUEST');
  assert.deepEqual(c.calls.read, []);
});

test('acquirePdf: a refused source read passes its OWN code through (NOT_FOUND / ACCESS_DENIED)', async () => {
  assert.equal((await acquirePdf(ctxOf({}), '9')).code, 'NOT_FOUND');
  assert.equal((await acquirePdf(ctxOf({ bytes: { ok: false, code: 'ACCESS_DENIED', detail: 'no' } }), '9')).code, 'ACCESS_DENIED');
});

test('acquirePdf: RED PDF_TOO_LARGE -- over the limit it is refused before classification, convert and poppler', async () => {
  const c = ctxOf({ bytes: PDF, limits: { maxBytes: 10 } });
  const r = await acquirePdf(c, '1');
  assert.equal(r.code, 'PDF_TOO_LARGE');
  assert.equal(c.calls.pdfinfo, 0);
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF, limits: { maxBytes: PDF.length } }), '1')).ok, true, 'exactly at the limit passes');
});

test('acquirePdf: SOURCE_NOT_PDF_NOR_DOCX for html / random bytes; poppler never runs', async () => {
  const c = ctxOf({ bytes: Buffer.from('<html>not a pdf</html>') });
  assert.equal((await acquirePdf(c, '1')).code, 'SOURCE_NOT_PDF_NOR_DOCX');
  assert.equal(c.calls.pdfinfo, 0);
});

const INFO_OWNER = 'Pages:          1\nEncrypted:      yes (print:no copy:yes change:yes addNotes:yes algorithm:RC4)\nPage size:      595.276 x 841.89 pts (A4)\n';
const WRONG_PW = { ok: false, code: 'POPPLER_FAILED', stderr: 'Command Line Error: Incorrect password\n' };

test('encryptionOfPdfinfo: the two MEASURED `Encrypted:` shapes; no such line is null, never a guess', () => {
  assert.deepEqual(encryptionOfPdfinfo(INFO_1), { encrypted: false });
  assert.deepEqual(encryptionOfPdfinfo(INFO_OWNER), { encrypted: true, userPasswordRequired: false, permissions: { print: false, copy: true, change: true, addNotes: true }, algorithm: 'RC4' });
  assert.equal(encryptionOfPdfinfo('Pages: 1\n'), null);
  assert.equal(encryptionOfPdfinfo(undefined), null);
});

test('acquirePdf: RED PDF_ENCRYPTED -- a PDF that needs a USER password (pdfinfo: Incorrect password) is refused, no further poppler call, the plain PDF passes the same ctx', async () => {
  const c = ctxOf({ bytes: ENC_USER, info: WRONG_PW });
  const r = await acquirePdf(c, '1');
  assert.equal(r.code, 'PDF_ENCRYPTED');
  assert.equal(c.calls.pdfinfo, 1, 'pdfinfo is the ONLY poppler contact');
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF }), '1')).ok, true);
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF, info: { ok: false, code: 'POPPLER_FAILED', stderr: 'Syntax Error: xref' } }), '1')).code, 'PDF_MALFORMED', 'a non-password failure is NOT reported as encryption');
});

test('acquirePdf: DECISION -- an OWNER-password-only PDF is READ and the answer NAMES the encryption + the permission flags (reported, never enforced)', async () => {
  const r = await acquirePdf(ctxOf({ bytes: ENC_OWNER, info: { ok: true, stdout: INFO_OWNER } }), '1');
  assert.equal(r.ok, true);
  assert.deepEqual(r.encryption, { encrypted: true, userPasswordRequired: false, permissions: { print: false, copy: true, change: true, addNotes: true }, algorithm: 'RC4' });
  assert.deepEqual((await acquirePdf(ctxOf({ bytes: PDF }), '1')).encryption, { encrypted: false });
  assert.equal('encryption' in (await acquirePdf(ctxOf({ bytes: PDF, info: { ok: true, stdout: 'Pages:          1\n' } }), '1')), false, 'no Encrypted line -> the field is absent, not guessed');
});

test('acquirePdf: a rendered DOCX that needs a user password is refused too (the gate runs on the PDF, not the source)', async () => {
  const r = await acquirePdf(ctxOf({ bytes: DOCX, convert: async () => ({ ok: true, bytes: ENC_USER }), info: WRONG_PW }), '1');
  assert.equal(r.code, 'PDF_ENCRYPTED');
});

test('acquirePdf: render refusal passes through; a non-PDF render answer is DS_OUTPUT_NOT_PDF; an empty answer is DS_NO_OUTPUT', async () => {
  assert.equal((await acquirePdf(ctxOf({ bytes: DOCX, convert: async () => ({ ok: false, stage: 'CONVERT', code: 'BROKER_UNAVAILABLE', reason: 'down' }) }), '1')).code, 'BROKER_UNAVAILABLE');
  assert.equal((await acquirePdf(ctxOf({ bytes: DOCX, convert: async () => ({ ok: true, bytes: Buffer.from('<html/>') }) }), '1')).code, 'DS_OUTPUT_NOT_PDF');
  assert.equal((await acquirePdf(ctxOf({ bytes: DOCX, convert: async () => undefined }), '1')).code, 'DS_NO_OUTPUT');
});

test('acquirePdf: RED PDF_MALFORMED -- pdfinfo failing or reporting no pages; POPPLER_UNAVAILABLE / RENDER_TIMEOUT pass through under their own names', async () => {
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF, info: { ok: false, code: 'POPPLER_FAILED', stderr: 'Syntax Error: Couldn\'t read xref table' } }), '1')).code, 'PDF_MALFORMED');
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF, info: { ok: true, stdout: 'Pages:          0\n' } }), '1')).code, 'PDF_MALFORMED');
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF, info: { ok: false, code: 'POPPLER_UNAVAILABLE', reason: 'gone' } }), '1')).code, 'POPPLER_UNAVAILABLE');
  assert.equal((await acquirePdf(ctxOf({ bytes: PDF, info: { ok: false, code: 'RENDER_TIMEOUT', reason: 'slow' } }), '1')).code, 'RENDER_TIMEOUT');
});

test('checkPageLimit: all pages over the limit refuses and names the way out; an explicit in-range list passes; out-of-range is BAD_REQUEST; a too-long list is PDF_PAGE_LIMIT', () => {
  assert.equal(checkPageLimit(100, null, 100), null);
  assert.equal(checkPageLimit(101, null, 100).code, 'PDF_PAGE_LIMIT');
  assert.match(checkPageLimit(101, null, 100).reason, /name the pages/);
  assert.equal(checkPageLimit(500, [1, 2, 3], 100), null);
  assert.equal(checkPageLimit(5, [6], 100).code, 'BAD_REQUEST');
  assert.equal(checkPageLimit(5, [0], 100).code, 'BAD_REQUEST');
  assert.equal(checkPageLimit(500, Array.from({ length: 101 }, (_v, i) => i + 1), 100).code, 'PDF_PAGE_LIMIT');
});
