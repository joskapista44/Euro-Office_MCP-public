'use strict';

/**
 * GH #460 U2: product-side PDF byte helpers -- the normalization (and, for the page count, the
 * same pure logic) the U1/U1b/U1c/U1d test harness (test/live/docx-gh460-pdf-conversion-route-
 * probe.live.cjs) already LIVE-measured, lifted into src/ so a product tool can use it directly.
 * Product code never requires from test/ -- this module is the SHARED, non-test home for that
 * logic; the harness keeps its own copy (it predates this module and is independently reviewed),
 * but the two must stay in agreement: a change here that is not also made there (or vice versa)
 * would mean the product's own normalizedSha256 no longer matches what the LIVE review verified.
 *
 * NORMALIZED_FIELDS: every field a classic PDF's own byte layout carries that is either (a) a
 * per-run timestamp/identity value with no bearing on rendered content, or (b) a literal byte
 * OFFSET that shifts whenever (a) changes length -- stripped to a fixed placeholder so the SAME
 * source run twice through the SAME route hashes identically (GH #460 U1 LIVE review; U1b's
 * normalization of the resulting offset drift; U1c's FontSubsetTag; U1d's five XMP entries,
 * LIVE-confirmed normalizedIdentical TRUE).
 */

const NORMALIZED_FIELDS = [
  ['CreationDate', /\/CreationDate\s*\([^)]*\)/g],
  ['ModDate', /\/ModDate\s*\([^)]*\)/g],
  ['ID', /\/ID\s*\[[^\]]*\]/g],
  // classic xref table entries: fixed 20-byte "nnnnnnnnnn ggggg n|f" records, one per object --
  // literal byte OFFSETS into the file, not semantic content.
  ['XrefOffsets', /^\d{10} \d{5} [nf]\s*$/gm],
  // the file's own pointer to its xref table (and, on an incremental update, the trailer's own
  // pointer to the PREVIOUS xref table) -- both are byte offsets, same reasoning as above.
  ['StartXref', /startxref\s*\n\s*\d+/g],
  ['Prev', /\/Prev\s+\d+/g],
  // PDF font subsetting (ISO 32000-1 9.6.4) assigns each embedded subset a random six-uppercase-
  // letter tag ("ABCDEF+Arial") per run -- the SAME offset-drift mechanism as the date fields.
  ['FontSubsetTag', /\b[A-Z]{6}\+/g],
  // the XMP metadata stream (XML, latin1-readable -- NOT compressed in the LIVE sample, GH #460
  // U1c LIVE review) carries its own date/identity fields, independent of the classic ones above.
  // Element form is what LIVE measured (`<xmp:CreateDate>...</xmp:CreateDate>`); the attribute
  // form is a defensive fallback never itself LIVE-observed.
  ['XmpCreateDate', /<xmp:CreateDate>[^<]*<\/xmp:CreateDate>|\bxmp:CreateDate="[^"]*"/g],
  ['XmpModifyDate', /<xmp:ModifyDate>[^<]*<\/xmp:ModifyDate>|\bxmp:ModifyDate="[^"]*"/g],
  ['XmpMetadataDate', /<xmp:MetadataDate>[^<]*<\/xmp:MetadataDate>|\bxmp:MetadataDate="[^"]*"/g],
  ['XmpDocumentID', /<xmpMM:DocumentID>[^<]*<\/xmpMM:DocumentID>|\bxmpMM:DocumentID="[^"]*"/g],
  ['XmpInstanceID', /<xmpMM:InstanceID>[^<]*<\/xmpMM:InstanceID>|\bxmpMM:InstanceID="[^"]*"/g],
];

/** A PDF buffer with every field in NORMALIZED_FIELDS replaced by a fixed placeholder. Returns
 * null for non-buffer input, named, never thrown. */
function normalizePdfBytes(buf) {
  if (!Buffer.isBuffer(buf)) return null;
  let s = buf.toString('latin1');
  for (const [name, re] of NORMALIZED_FIELDS) s = s.replace(re, `${name}_NORMALIZED`);
  return Buffer.from(s, 'latin1');
}

const crypto = require('node:crypto');
function normalizedSha256(buf) {
  const n = normalizePdfBytes(buf);
  return n ? crypto.createHash('sha256').update(n).digest('hex') : null;
}

/** bytes actually start `%PDF-` -- the SAME independent, PDF-specific verdict the harness's own
 * judgeRouteIIAnswer uses, never trusting a broker's own ok/outcome fields for this. */
function pdfHeaderConfirmed(buf) {
  return Buffer.isBuffer(buf) && buf.length >= 5 && buf.toString('latin1', 0, 5) === '%PDF-';
}

/** GH #356's own pure page-counter (test/live/xlsx-gh356-ds-pdf-pagecount-probe.live.cjs),
 * REUSED VERBATIM here (format-agnostic: reads the PDF's own /Type /Page objects / /Type /Pages
 * /Count, never the source format) -- copied, not required from test/, because product code does
 * not depend on test files. A PDF's page count from its bytes -> { count, via, ... } | { count:
 * null, reason }. Object streams hide the page tree: named, not guessed. */
function countPdfPages(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 8) return { count: null, reason: 'not-bytes' };
  const s = buf.toString('latin1');
  if (!s.startsWith('%PDF-')) return { count: null, reason: 'not-a-pdf' };
  if (/\/Type\s*\/ObjStm\b/.test(s)) return { count: null, reason: 'object-streams-hide-the-page-tree' };
  const pageObjects = (s.match(/\/Type\s*\/Page(?![A-Za-z])/g) || []).length;
  const counts = [];
  for (const m of s.matchAll(/\/Type\s*\/Pages(?![A-Za-z])[^]*?>>/g)) {
    const c = /\/Count\s+(\d+)/.exec(m[0]);
    if (c) counts.push(Number(c[1]));
  }
  const root = counts.length ? Math.max(...counts) : null;
  if (!pageObjects && root === null) return { count: null, reason: 'no-page-tree-found' };
  return { count: root !== null ? root : pageObjects, via: root !== null ? 'pages-count' : 'page-objects', pageObjects, pagesCount: root, agree: root === null ? null : root === pageObjects };
}

module.exports = { NORMALIZED_FIELDS, normalizePdfBytes, normalizedSha256, pdfHeaderConfirmed, countPdfPages };
