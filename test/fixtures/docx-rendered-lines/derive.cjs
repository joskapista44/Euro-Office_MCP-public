'use strict';

/**
 * GH #457 U1: derives test/fixtures/docx-rendered-lines/capture-20261124.json from the REAL Euro Office / DS capture of the U0d harness (test/live/docx-rendered-lines-capture.live.cjs), run on 2026-11-24.
 *   node test/fixtures/docx-rendered-lines/derive.cjs <CAPTURE_DIR> <out.json>        (CAPTURE_DIR = the EURO_CAPTURE_DIR of that run: base/ a_font/ ... containers/ + capture-summary.json)
 * The fixture holds: the RAW word boxes, images and vector paths of the BASE flow document and of the CONTAINERS document (no binary, numbers rounded to 0.01 pt), and for every other variant the per-element METRICS this repo's own code derives from that variant's raw render (the raw words of five more
 * variants would be ~0.6 MB of the same shape; the metrics are what the drift classifier consumes, and the base's metrics are re-derived from its raw words in the test as the consistency leg). The sha256 of every source file is recorded.
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const cap = require('../../live/docx-rendered-lines-capture.live.cjs');
const S = require('../../../src/server/docx-body-structure.cjs');
const R = require('../../../src/server/docx-rendered-objects.cjs');
const L = require('../../../src/server/docx-rendered-lines.cjs');
const { packPages } = require('./load.cjs');

const r2 = v => Math.round(v * 100) / 100;
const sha = f => crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
/** the raw capture files of one document -> render pages in the #456 pairing shape */
function pagesOf(dir) {
  const words = JSON.parse(fs.readFileSync(path.join(dir, 'words.json'), 'utf8')).pages; const inv = JSON.parse(fs.readFileSync(path.join(dir, 'inventory.json'), 'utf8')).pages;
  return words.map((wp, i) => { const els = (inv[i] || {}).elements || []; return { page: i + 1, width: wp.width, height: wp.height, words: wp.words.map(w => ({ text: w.text, xMin: r2(w.xMin), yMin: r2(w.yMin), xMax: r2(w.xMax), yMax: r2(w.yMax) })),
    images: els.filter(e => e.type === 'image').map(e => ({ bboxPt: e.bboxPt.map(r2), order: e.order })), paths: els.filter(e => e.type !== 'image').map(e => ({ bboxPt: e.bboxPt.map(r2), shape: e.shape, closed: e.closed, order: e.order })) }; });
}
/** one flow document: raw pages -> the #456 pairing -> the lines -> the metrics */
function flowMetrics(key, plan, pages) {
  const { pkg } = cap.flowDoc(key, plan); const elements = S.bodyOf(pkg);
  const pairing = R.pairRendered({ elements, furniture: S.readFurniture(pkg), pages, margins: S.marginsOf(pkg) });
  return L.elementMetrics({ elements: pairing.elements, lines: L.readAllLines({ elements, pairing, wordPages: pages }), pictures: pairing.pictures }).map(m => (m.kind === 'none' ? { index: m.index, kind: 'none' } : Object.fromEntries(Object.entries(m).map(([k, v]) => [k, typeof v === 'number' ? Math.round(v * 1e4) / 1e4 : v]))));
}
function derive(dir) {
  const summary = JSON.parse(fs.readFileSync(path.join(dir, 'capture-summary.json'), 'utf8')); const plan = summary.plan; const out = { meta: { source: 'GH #457 U0d capture, the real Euro Office / DS render, 2026-11-24', plan, calibration: summary.calibration, sha256: {} }, base: null, containers: null, variantMetrics: {} };
  for (const k of ['base', 'a_font', 'b_spacing', 'c_picture', 'd_line', 'e_margin', 'containers']) for (const f of ['words.json', 'inventory.json']) out.meta.sha256[`${k}/${f}`] = sha(path.join(dir, k, f));
  const basePages = pagesOf(path.join(dir, 'base')); out.base = { pages: packPages(basePages) }; out.containers = { pages: packPages(pagesOf(path.join(dir, 'containers'))) };
  for (const k of ['a_font', 'b_spacing', 'c_picture', 'd_line', 'e_margin']) out.variantMetrics[k] = flowMetrics(k, plan, pagesOf(path.join(dir, k)));
  out.baseMetrics = flowMetrics('base', plan, basePages);
  return out;
}
if (require.main === module) { const [dir, outFile] = process.argv.slice(2); if (!dir || !outFile) { console.error('usage: derive.cjs <CAPTURE_DIR> <out.json>'); process.exit(2); } fs.writeFileSync(outFile, JSON.stringify(derive(dir))); console.log('written', outFile); }
module.exports = { derive, pagesOf, flowMetrics };
