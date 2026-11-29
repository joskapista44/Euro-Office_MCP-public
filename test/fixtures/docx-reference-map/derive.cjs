'use strict';

/**
 * GH #465 U1: derives test/fixtures/docx-reference-map/capture-20261124.json from the REAL Euro Office / DS capture of the U0d harness (test/live/docx-reference-map-capture.live.cjs), run on 2026-11-24.
 *   node test/fixtures/docx-reference-map/derive.cjs <CAPTURE_DIR> <out.json>        (CAPTURE_DIR = the EURO_CAPTURE_DIR of that run: base/ v_spacing/ ... + capture-summary.json)
 * The fixture holds, for each of the SIX references (the target's own render and the five variants): the RAW word boxes (arrays, rounded to 0.01 pt), the #436 inventory pages and the #437 table pages (derived HERE from render.pdf through the landed #437 handler, real poppler);
 * for the TARGET the real #456 answer (objects.json, the post-render side); and the real #462 diff regions (compare/result.json) of every variant that has them. The sha256 of every source file is recorded.
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { createPdfReadCtx } = require('../../../src/server/pdf-read-common.cjs');
const { tableGeometry } = require('../../../src/server/pdf-table-geometry-tool.cjs');

const r2 = v => Math.round(v * 100) / 100;
const sha = f => crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
const KEYS = ['base', 'v_spacing', 'v_font', 'v_word', 'v_zerogap', 'v_break'];
const readJson = f => JSON.parse(fs.readFileSync(f, 'utf8'));

async function tablesOf(pdf) {
  const ctx = createPdfReadCtx({ brokerUrl: 'http://127.0.0.1:3420/api/euro-broker', readToken: () => 't', ncSource: { readPackage: async () => ({ ok: true, bytes: pdf }) } });
  const tg = await tableGeometry({ ...ctx, limits: { ...ctx.limits, inlineMaxBytes: Number.MAX_SAFE_INTEGER } }, { fileId: '1', box: 'media' });
  if (!tg.ok) throw new Error(`table geometry: ${tg.code} ${tg.reason}`);
  return tg.pages.map(p => ({ page: p.page, tables: p.tables || [], textColumns: p.textColumns || [] }));
}
async function derive(dir) {
  const out = { meta: { source: 'GH #465 U0d capture, the real Euro Office / DS render, 2026-11-24', sha256: {} }, references: {}, target: null, diffs: {} };
  for (const k of KEYS) {
    const wf = path.join(dir, k, 'words.json'); const inf = path.join(dir, k, 'inventory.json'); const pf = path.join(dir, k, 'render.pdf');
    for (const f of [wf, inf, pf]) out.meta.sha256[`${k}/${path.basename(f)}`] = sha(f);
    const words = readJson(wf).pages.map(p => ({ page: p.page || 0, width: p.width, height: p.height, words: p.words.map(w => [w.text, r2(w.xMin), r2(w.yMin), r2(w.xMax), r2(w.yMax)]) }));
    out.references[k] = { words, inventory: readJson(inf).pages, tables: await tablesOf(fs.readFileSync(pf)) };
    const cf = path.join(dir, k, 'compare', 'result.json');
    if (fs.existsSync(cf)) { out.meta.sha256[`${k}/compare/result.json`] = sha(cf); const r = readJson(cf); out.diffs[k] = { verdict: r.verdict, pages: r.pages.map(p => ({ referencePage: p.referencePage, candidatePage: p.candidatePage, verdict: p.verdict, regions: (p.regions || []).map(g => ({ id: g.id, kind: g.kind, bboxPt: g.bboxPt })), alignedRegions: (p.alignedRegions || []).map(g => ({ id: g.id, kind: g.kind, bboxPt: g.bboxPt })) })) }; }
  }
  const of = path.join(dir, 'base', 'objects.json'); out.meta.sha256['base/objects.json'] = sha(of); out.target = readJson(of);
  const sum = readJson(path.join(dir, 'capture-summary.json')); out.meta.idempotence = sum.idempotence; out.meta.compareVerdicts = Object.fromEntries(Object.entries(sum.references).map(([k, v]) => [k, v.compareVerdict]));
  return out;
}
if (require.main === module) { const [dir, outFile] = process.argv.slice(2); if (!dir || !outFile) { console.error('usage: derive.cjs <CAPTURE_DIR> <out.json>'); process.exit(2); } derive(dir).then(o => { fs.writeFileSync(outFile, JSON.stringify(o)); console.log('written', outFile, fs.statSync(outFile).size, 'bytes'); }).catch(e => { console.error(e); process.exit(1); }); }
module.exports = { derive, KEYS };
