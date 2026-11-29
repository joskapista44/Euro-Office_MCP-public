'use strict';

// GH #456 follow-up v2 (internal tracker; the LIVE regression of docx_reference_map #465): a pattern paint whose tile is NOT on the page (`imageBboxPt: null`) is not a picture the DS drew -- it must NOT enter the page images (the pairing read `null[2]` and the whole tool threw).
// Subject: the REAL DS page of the GH #464 header-logo capture (base64 payloads STRIPPED), the painted path moved over the empty part of the tile: ONE pattern paint with no image under it.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const G = require('../../src/server/pdf-graphics-svg.cjs');
const O = require('../../src/server/docx-rendered-objects-tool.cjs');

// the page of the GH #464 header logo with its painted path moved over the EMPTY part of the pattern tile (right of the picture copy): a pattern paint with NO image under it. (The GH #465 page 4 this test was first written on turned out to be a far-translated tile the
// resolver could not reach -- fixed in pdf-graphics-svg.cjs, see pdf-graphics-svg-pattern-far-tile.test.cjs; it now resolves.)
const svg = fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'gh464-header-footer', 'hf_logo_inline', 'p1.svg'), 'utf8').replace('d="M 236.152344 72 L 344.152344 72 L 344.152344 36 L 236.152344 36 Z M 236.152344 72 "', 'd="M 350 72 L 390 72 L 390 36 L 350 36 Z M 350 72 "');
const frame = { widthPt: 612, heightPt: 792 };
const page = () => G.inventoryPage({ page: 4, svg, imagesText: '', pdfFrame: frame, patternImages: true });

test('POSITIVE control: the real page holds a pattern paint with NO tile in view (the raw resolver says so), so the subject is the case', () => {
  const r = G.rasterPaintsOfSvg(svg, G.scanPageSvg(svg, {}).frame);
  assert.equal(r.ok, true); assert.deepEqual(r.paints.map(p => [p.via, p.imageBboxPt === null]), [['pattern', true]]);
});

test('inventoryPage patternImages never carries an entry without an image box; the unlocatable paint stays a SHAPE (as before the follow-up)', () => {
  const ip = page(); assert.equal(ip.status, 'EXTRACTED');
  assert.ok(Array.isArray(ip.patternImages)); assert.ok(ip.patternImages.every(q => Array.isArray(q.imageBboxPt) && q.imageBboxPt.length === 4), JSON.stringify(ip.patternImages));
  assert.equal(ip.patternImages.length, 0);
});

test('renderPagesOf on that page does not throw and yields no image with a null box', () => {
  const ip = page(); const words = [{ words: [{ text: 'x', xMin: 0, yMin: 0, xMax: 1, yMax: 1 }] }];
  const rp = O.renderPagesOf ? O.renderPagesOf(words, [ip]) : null; assert.ok(rp, 'renderPagesOf is exported');
  assert.ok(rp.pages[0].images.every(im => Array.isArray(im.bboxPt)));
});

test('NEGATIVE control: a pattern paint WITH a tile on the page is still reported (the #456 follow-up is not switched off)', () => {
  const fx = path.join(__dirname, '..', 'fixtures', 'gh463-editable-objects', 'flat1', 'p1.svg'); const s1 = fs.readFileSync(fx, 'utf8');
  const ip = G.inventoryPage({ page: 1, svg: s1, imagesText: '', pdfFrame: frame, patternImages: true });
  assert.ok(ip.patternImages.length >= 1 && ip.patternImages.every(q => Array.isArray(q.imageBboxPt)), JSON.stringify(ip.patternImages));
});
