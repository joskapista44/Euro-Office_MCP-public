'use strict';

/**
 * GH #460 U2: offline tests for src/server/pdf-bytes.cjs -- the product-side lift of the
 * normalization U1/U1b/U1c/U1d's own test/live harness LIVE-measured (comment #ref:
 * normalizedIdentical TRUE, two ROUTE_II runs). This file exercises the SAME cases the harness's
 * own selftest() already proved, against the lifted module directly.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { NORMALIZED_FIELDS, normalizePdfBytes, normalizedSha256, pdfHeaderConfirmed, countPdfPages } = require('../../src/server/pdf-bytes.cjs');

test('normalizePdfBytes/normalizedSha256: non-buffer input is named null, not thrown', () => {
  assert.equal(normalizePdfBytes('x'), null);
  assert.equal(normalizedSha256('x'), null);
});

test('NORMALIZED_FIELDS: a date-length change that shifts xref/startxref offsets normalizes away', () => {
  const a = Buffer.from('%PDF-1.4\n/CreationDate (D:20260101)\n0000000009 00000 n \nstartxref\n1234\n%%EOF');
  const b = Buffer.from('%PDF-1.4\n/CreationDate (D:202601011200)\n0000000021 00000 n \nstartxref\n1246\n%%EOF');
  assert.equal(normalizedSha256(a), normalizedSha256(b));
  assert.equal(typeof normalizedSha256(a), 'string');
});

test('NORMALIZED_FIELDS/FontSubsetTag: a different, same-length font-subset tag normalizes away', () => {
  const a = Buffer.from('%PDF-1.4\n/BaseFont /ABCDEF+Arial\n0000000009 00000 n \nstartxref\n1234\n%%EOF');
  const b = Buffer.from('%PDF-1.4\n/BaseFont /ZYXWVU+Arial\n0000000009 00000 n \nstartxref\n1234\n%%EOF');
  assert.equal(normalizedSha256(a), normalizedSha256(b));
});

test('NORMALIZED_FIELDS/XmpCreateDate: the LIVE-observed element-form timestamp normalizes away', () => {
  const a = Buffer.from('<xmp:CreateDate>2026-11-21T22:20:53+00:00</xmp:CreateDate>/Other (same)');
  const b = Buffer.from('<xmp:CreateDate>2026-11-21T22:20:55+00:00</xmp:CreateDate>/Other (same)');
  assert.equal(normalizedSha256(a), normalizedSha256(b));
});

test('NORMALIZED_FIELDS/XmpModifyDate: the defensive attribute-form alternative also normalizes away', () => {
  const a = Buffer.from('<x xmp:ModifyDate="2026-11-21T22:20:53+00:00"/>');
  const b = Buffer.from('<x xmp:ModifyDate="2026-11-21T22:20:59+00:00"/>');
  assert.equal(normalizedSha256(a), normalizedSha256(b));
});

test('NORMALIZED_FIELDS: exactly twelve entries, each a [name, RegExp] pair with a unique name', () => {
  assert.equal(NORMALIZED_FIELDS.length, 12);
  const names = NORMALIZED_FIELDS.map(([name]) => name);
  assert.equal(new Set(names).size, names.length, 'no duplicate field name');
  for (const [, re] of NORMALIZED_FIELDS) assert.ok(re instanceof RegExp && re.global, 'every pattern is global');
});

test('pdfHeaderConfirmed: true only for bytes that actually start %PDF-', () => {
  assert.equal(pdfHeaderConfirmed(Buffer.from('%PDF-1.4')), true);
  assert.equal(pdfHeaderConfirmed(Buffer.from('NOT A PDF')), false);
  assert.equal(pdfHeaderConfirmed(Buffer.from('%PDF')), false, 'too short to carry the full marker');
  assert.equal(pdfHeaderConfirmed('x'), false, 'non-buffer input named false, not thrown');
});

test('countPdfPages: reads /Type /Pages /Count over individual /Type /Page objects when both are present', () => {
  const buf = Buffer.from('%PDF-1.4\n1 0 obj<</Type/Pages/Count 3>>endobj\n2 0 obj<</Type/Page>>endobj\n3 0 obj<</Type/Page>>endobj\n4 0 obj<</Type/Page>>endobj\n');
  const r = countPdfPages(buf);
  assert.equal(r.count, 3);
  assert.equal(r.via, 'pages-count');
  assert.equal(r.pageObjects, 3);
  assert.equal(r.agree, true);
});

test('countPdfPages: falls back to counting /Type /Page objects when no /Count is found', () => {
  const buf = Buffer.from('%PDF-1.4\n2 0 obj<</Type/Page>>endobj\n3 0 obj<</Type/Page>>endobj\n');
  const r = countPdfPages(buf);
  assert.equal(r.count, 2);
  assert.equal(r.via, 'page-objects');
});

test('countPdfPages: object streams hide the page tree -- named, not guessed', () => {
  const buf = Buffer.from('%PDF-1.4\n1 0 obj<</Type/ObjStm/Length 10>>endobj\n');
  const r = countPdfPages(buf);
  assert.equal(r.count, null);
  assert.equal(r.reason, 'object-streams-hide-the-page-tree');
});

test('countPdfPages: not a PDF, or too short, or non-buffer -- named, not guessed', () => {
  assert.equal(countPdfPages(Buffer.from('not a pdf at all')).reason, 'not-a-pdf');
  assert.equal(countPdfPages(Buffer.from('%PD')).reason, 'not-bytes');
  assert.equal(countPdfPages('x').reason, 'not-bytes');
});
