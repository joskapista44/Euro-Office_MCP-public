'use strict';

/** GH #457 U1: the committed capture fixture (capture-20261124.json) in the shape the pure cores take: words stored as [text, xMin, yMin, xMax, yMax] arrays are expanded back to word boxes. */
const fs = require('node:fs');
const path = require('node:path');

const expandPages = pages => pages.map(p => ({ ...p, words: p.words.map(([text, xMin, yMin, xMax, yMax]) => ({ text, xMin, yMin, xMax, yMax })) }));
const packPages = pages => pages.map(p => ({ ...p, words: p.words.map(w => [w.text, w.xMin, w.yMin, w.xMax, w.yMax]) }));
function loadFixture() {
  const fx = JSON.parse(fs.readFileSync(path.join(__dirname, 'capture-20261124.json'), 'utf8'));
  return { ...fx, base: { pages: expandPages(fx.base.pages) }, containers: { pages: expandPages(fx.containers.pages) } };
}
module.exports = { loadFixture, expandPages, packPages };
