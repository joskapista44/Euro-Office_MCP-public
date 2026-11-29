'use strict';

/**
 * GH #442 U3: the per-word, per-page bounding-box layer of a rendered PDF, via
 * poppler's own `pdftotext -bbox` -- the SAME standard tool/output shape the card's own ask
 * ("a meglevo pdftotext/bbox minta") names. `test/live/lib/render-check.cjs`, referenced in the
 * card, is NOT present in this checkout (searched: nowhere under test/, src/, or any committed
 * path) -- this module is a NEW, independent build on the SAME underlying tool, not a port of
 * that file. If render-check.cjs already carries different field names or a different page/word
 * shape, the two should be reconciled before this unit's own LIVE round is treated as the
 * established pattern -- named here so the gap is not silently assumed away.
 *
 * `-bbox` emits one fixed, well-documented XHTML shape (poppler 0.x-26.x, measured locally):
 *   <page width="PT" height="PT"><word xMin="PT" yMin="PT" xMax="PT" yMax="PT">TEXT</word>...</page>
 * Units are PDF points (1/72 inch); the y axis is TOP-DOWN (yMin is closer to the page top) --
 * the SAME orientation `wp:anchor`'s own vertical offset uses once converted from EMU, so no
 * flip is needed when comparing a stored box's own offset against a rendered word's position.
 * `<word>` text is itself already HTML-entity-decoded by poppler for the common cases (&amp; etc);
 * decoded again here defensively (idempotent on already-plain text) in case a future poppler
 * version changes that.
 */

const { spawnSync: defaultSpawnSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const crypto = require('node:crypto');

const { decodeXmlEntitiesAndCharRefs: decode } = require('../shared/xml-entities.cjs');

/** the `-bbox` XHTML -> { pages: [{ width, height, words: [{ xMin, yMin, xMax, yMax, text }] }] }.
 * Pure. A page with no parseable <page> tag, or a word with a non-numeric coordinate, is simply
 * absent (never a guessed 0) -- the caller sees fewer pages/words than expected, not a wrong one. */
function parseBboxXml(xml) {
  const pages = [];
  for (const pm of String(xml || '').matchAll(/<page\b([^>]*)>([\s\S]*?)<\/page>/g)) {
    const pa = {}; for (const am of pm[1].matchAll(/([A-Za-z]+)="([^"]*)"/g)) pa[am[1]] = am[2];
    const width = Number(pa.width); const height = Number(pa.height);
    if (!Number.isFinite(width) || !Number.isFinite(height)) continue;
    const words = [];
    for (const wm of pm[2].matchAll(/<word\b([^>]*)>([\s\S]*?)<\/word>/g)) {
      const wa = {}; for (const am of wm[1].matchAll(/([A-Za-z]+)="([^"]*)"/g)) wa[am[1]] = am[2];
      const xMin = Number(wa.xMin); const yMin = Number(wa.yMin); const xMax = Number(wa.xMax); const yMax = Number(wa.yMax);
      if (![xMin, yMin, xMax, yMax].every(Number.isFinite)) continue;
      words.push({ xMin, yMin, xMax, yMax, text: decode(wm[2]) });
    }
    pages.push({ width, height, words });
  }
  return { pages };
}

/**
 * pdfBytes -> { ok:true, pages } | { ok:false, reason }. Writes `pdfBytes` to a throwaway temp
 * file (pdftotext needs a real path, not stdin, for the INPUT side on every poppler version this
 * was checked against) and ALWAYS deletes it, success or failure -- the SAME discipline the
 * card's own ask states for the render step itself ("A lokalis PDF mindig torlodik"), applied
 * here to this module's own, even-shorter-lived copy.
 * `spawnSync` / `tmpDir` / `bin` are test seams; the real call never passes them.
 */
function extractWordBoxes(pdfBytes, { spawnSync = defaultSpawnSync, tmpDir = os.tmpdir, bin = 'pdftotext' } = {}) {
  if (!Buffer.isBuffer(pdfBytes) || pdfBytes.length === 0) return { ok: false, reason: 'pdf-bytes-empty-or-not-a-buffer' };
  const dir = typeof tmpDir === 'function' ? tmpDir() : tmpDir;
  const file = path.join(dir, `eo-pdf-bbox-${crypto.randomBytes(6).toString('hex')}.pdf`);
  try {
    fs.writeFileSync(file, pdfBytes);
  } catch (err) {
    return { ok: false, reason: `temp-write-failed: ${String((err && err.message) || err).slice(0, 200)}` };
  }
  try {
    const r = spawnSync(bin, ['-bbox', file, '-'], { encoding: 'utf8', maxBuffer: 64 * 1024 * 1024 });
    if (r.error) return { ok: false, reason: `pdftotext-spawn-failed: ${String(r.error.message || r.error).slice(0, 200)}` };
    if (typeof r.status === 'number' && r.status !== 0) return { ok: false, reason: `pdftotext-exit-${r.status}: ${String(r.stderr || '').slice(0, 200)}` };
    const parsed = parseBboxXml(r.stdout);
    if (parsed.pages.length === 0) return { ok: false, reason: 'pdftotext-produced-no-pages' };
    return { ok: true, pages: parsed.pages };
  } finally {
    try { fs.unlinkSync(file); } catch { /* best-effort cleanup; a failed unlink is not this call's own failure */ }
  }
}

module.exports = { parseBboxXml, extractWordBoxes };
