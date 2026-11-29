'use strict';

// GH #464 U1a prerequisite: `rasterPaintsOfSvg` tried only TILE_REPEAT_RANGE (2) repetitions around the pattern ORIGIN, but a pattern's translation is NOT reduced modulo the tile: the REAL DS header logo (GH #464 U0b capture, hf_logo_inline page 1) is a 216 x 72 pt tile whose
// patternTransform translates by (-33.85, 810) -- the copy that lies on the painted shape is the 11th tile in y, so the resolver reported `imageBboxPt: null` for a picture that IS drawn. The search must be centred on the tile that contains the painted shape.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const G = require('../../src/server/pdf-graphics-svg.cjs');

const FX = path.join(__dirname, '..', 'fixtures');
const svg = f => fs.readFileSync(path.join(FX, f), 'utf8');
const paintsOf = s => G.rasterPaintsOfSvg(s, G.scanPageSvg(s, {}).frame).paints;
const near = (a, b) => Array.isArray(a) && a.length === 4 && a.every((v, i) => Math.abs(v - b[i]) <= 0.05);

test('the REAL header logo (pattern tile translated 11 tiles away from the origin) resolves to the 108 x 36 pt picture, not null', () => {
  const p = paintsOf(svg('gh464-header-footer/hf_logo_inline/p1.svg')); assert.equal(p.length, 1, JSON.stringify(p));
  assert.equal(p[0].via, 'pattern'); assert.ok(near(p[0].imageBboxPt, [236.152, 36, 344.152, 72]), JSON.stringify(p[0]));
  assert.ok(near(p[0].paintedBboxPt, [236.152, 36, 344.152, 72])); assert.ok(p[0].visibleBboxPt, 'the picture is on the page');
});

test('NO REGRESSION: the #463 / #456 captures (tile near the origin) resolve exactly as before -- the flat1 page picture and the 540 pt square', () => {
  const a = paintsOf(svg('gh463-editable-objects/flat1/p1.svg')); assert.ok(a.length >= 1 && a.every(x => Array.isArray(x.imageBboxPt)), JSON.stringify(a));
  assert.ok(a.some(x => near(x.imageBboxPt, [0, 0, 612, 792])), JSON.stringify(a));
  const b = paintsOf(svg('gh463-editable-objects/partial/p1.svg')); assert.ok(b.some(x => x.via === 'pattern' && near(x.imageBboxPt.map(Math.round), [36, 108, 576, 648])), JSON.stringify(b));
});

const noTileSvg = () => { const s = svg('gh464-header-footer/hf_logo_inline/p1.svg'); const d = 'd="M 236.152344 72 L 344.152344 72 L 344.152344 36 L 236.152344 36 Z M 236.152344 72 "'; assert.ok(s.includes(d), 'the fixture carries the painted path'); return s.replace(d, 'd="M 350 72 L 390 72 L 390 36 L 350 36 Z M 350 72 "'); };

test('the REAL GH #465 page 4 picture (a 50 x 50 pt pattern, the same far-translated tile) resolved to null before this fix -- it is the same defect, not an absent tile', () => {
  const p = paintsOf(svg('gh465-pattern-no-tile/p4.svg')).filter(x => x.via === 'pattern'); assert.equal(p.length, 1);
  assert.ok(near(p[0].imageBboxPt, [72, 201.298, 122, 251.298]), JSON.stringify(p[0]));
});

test('NEGATIVE control: the SAME pattern painted over the EMPTY part of its tile (x 350..390, right of the picture copy) has no image under it and stays null -- the search is centred, not widened to find something', () => {
  const p = paintsOf(noTileSvg()); assert.equal(p.length, 1, JSON.stringify(p)); assert.equal(p[0].via, 'pattern'); assert.equal(p[0].imageBboxPt, null, JSON.stringify(p[0]));
});
