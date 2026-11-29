'use strict';

/** shared fixtures for the pdf_render_pages / pdf_page_geometry offline tests: a fake ncSource, a ctx with REAL poppler (named skip when absent), generated PDFs (the U0c probe's builders) */
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { buildPdf, fixtures } = require('../live/pdf-read-contract-probe.live.cjs');
const { createPdfReadCtx } = require('../../src/server/pdf-read-common.cjs');
const { SEEDS } = require('../../src/server/document-create-seeds.cjs');

const BROKER = 'http://127.0.0.1:3420/api/euro-broker';
const HAVE_POPPLER = ['pdftoppm', 'pdftotext', 'pdfinfo', 'pdffonts', 'pdftohtml'].every(t => fs.existsSync(`/usr/bin/${t}`));
const SKIP_NO_POPPLER = HAVE_POPPLER ? false : 'SKIPPED: poppler is not installed on this host (/usr/bin/pdftoppm|pdftotext|pdfinfo|pdffonts|pdftohtml)';
const FX = path.join(__dirname, '..', 'fixtures', 'pdf-read-contract');
const LETTER = [0, 0, 612, 792];
const F = { ...fixtures(), encOwner: fs.readFileSync(path.join(FX, 'encrypted-owner-only.pdf')), encUser: fs.readFileSync(path.join(FX, 'encrypted-user-password.pdf')), docx: SEEDS.docx() };
/** a two-page PDF: page 1 has text, page 2 has none (a MIXED document) */
F.mixed = buildPdf([{ media: LETTER, content: 'BT /F1 24 Tf 72 700 Td (Only page one) Tj ET\n' }, { media: LETTER, content: 'q 0.5 g 100 100 50 50 re f Q\n' }]);
F.huge = buildPdf([{ media: [0, 0, 5000, 5000], content: 'BT /F1 24 Tf 72 700 Td (Huge page) Tj ET\n' }]);

/** a ctx whose source read answers `bytes`; `convert` replaces the ROUTE_II render; `poppler` / `limits` override */
function ctxFor(bytes, { convert, poppler, limits, brokerUrl = BROKER, readAnswer } = {}) {
  const calls = { read: [] };
  const ncSource = { readPackage: async id => { calls.read.push(id); return readAnswer || { ok: true, bytes }; } };
  const ctx = createPdfReadCtx({ brokerUrl, ncSource, readToken: () => 'test-token', ...(poppler ? { poppler } : {}), ...(limits ? { limits } : {}) });
  if (convert) ctx.convertDocx = convert;
  ctx.calls = calls;
  return ctx;
}
const tmp = prefix => fs.mkdtempSync(path.join(os.tmpdir(), prefix));
module.exports = { F, ctxFor, tmp, BROKER, HAVE_POPPLER, SKIP_NO_POPPLER, buildPdf, LETTER };
