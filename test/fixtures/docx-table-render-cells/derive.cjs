'use strict';

/**
 * GH #457 U1c: derives test/fixtures/docx-table-render-cells/recapture-20261124.json from the REAL Euro Office / DS RE-CAPTURE of the U0d harness (2026-11-24, every table on a page of its own): the render tables the landed #437 core (`analyzePage`) reads from the raw words and vector elements
 * of the `containers` document, pages 6-8 (a narrow column holding a long word, an exact-height row holding more text than fits, a column narrower than a token). Numbers rounded to 0.01 pt, no binary; the sha256 of the source files is recorded.
 *   node test/fixtures/docx-table-render-cells/derive.cjs <CAPTURE_DIR> <out.json>
 */
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { analyzePage } = require('../../../src/server/pdf-table-geometry.cjs');

const sha = f => crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
function derive(dir) {
  const c = path.join(dir, 'containers'); const words = JSON.parse(fs.readFileSync(path.join(c, 'words.json'), 'utf8')).pages; const inv = JSON.parse(fs.readFileSync(path.join(c, 'inventory.json'), 'utf8')).pages;
  const pages = words.map((wp, i) => ({ page: i + 1, ...analyzePage({ page: i + 1, elements: inv[i].elements, words: wp.words }) })).filter(p => p.tables.length).map(p => ({ page: p.page, tables: p.tables, textColumns: p.textColumns || [] }));
  return { meta: { source: 'GH #457 U0d re-capture (every table on its own page), the real Euro Office / DS render, 2026-11-24', sha256: { 'containers/words.json': sha(path.join(c, 'words.json')), 'containers/inventory.json': sha(path.join(c, 'inventory.json')) } }, renderPages: JSON.parse(JSON.stringify(pages, (k, v) => (typeof v === 'number' ? Math.round(v * 100) / 100 : v))) };
}
if (require.main === module) { const [dir, out] = process.argv.slice(2); if (!dir || !out) { console.error('usage: derive.cjs <CAPTURE_DIR> <out.json>'); process.exit(2); } fs.writeFileSync(out, JSON.stringify(derive(dir))); console.log('written', out); }
module.exports = { derive };
