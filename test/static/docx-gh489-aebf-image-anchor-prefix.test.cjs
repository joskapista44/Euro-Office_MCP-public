'use strict';

/**
 * GH #489 / internal tracker: insert_image position 'after' on a plain-paragraph anchor in a document that holds a list. LIVE (prod, 953d86ff): the dispatch and the primitive
 * verification passed, the integral preservation did not -- ONE sub-check, prefixSame, false for every anchor (the first paragraph before a list, a paragraph after one, the
 * last paragraph), while insert_shape and insert_chart on the SAME anchor applied. The prefix compare of insert_image was the only one without the anchor's border-alt
 * equivalence (the re-save spelling flip `mso-border-<side>-alt:none` <-> `border-<side>:none` the other anchored inserts tolerate on the anchor, and only there).
 * These tests are on the real shape: a list block in the document, the anchor before / after / at the end of it, the anchor's style spelled both ways.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const img = require('../../src/adapters/docx/families/image-insert.cjs');
const shp = require('../../src/adapters/docx/families/shape-insert.cjs');

const obsOf = (html, document = {}) => ({ primary: { blocks: normalizeInventory({ html, paragraphs: [] }).blocks, document } });
const NUM = items => `<ol>${items.map(t => `<li>${t}</li>`).join('')}</ol>`;
const ALT = 'margin:0cm;mso-border-top-alt:none;mso-border-bottom-alt:none';   // the spelling in the observation before the write
const FLIPPED = 'margin:0cm;border-top:none;border-bottom:none';               // the same style, spelled the other way after the re-save
const op = anchor => img.plan({ intent: 'insert_image', selector: { afterParagraph: anchor }, source: 'data:image/png;base64,AAAA', widthEmu: 190500, heightEmu: 190500 }, 0).operation;
const imageRow = o => ({ paragraph: '', placement: 'inline', widthEmu: o.widthEmu, heightEmu: o.heightEmu });
const p = (t, style) => `<p${style ? ` style="${style}"` : ''}>${t}</p>`;
const doc = (parts) => parts.join('');

/** the three anchors of the LIVE probe: first paragraph before a list, a paragraph after a list (a list follows), the last paragraph */
const SHAPES = [
  { name: 'P4 the first paragraph, a list follows', anchor: 'Intro', before: s => doc([p('Intro', s), NUM(['one', 'two']), p('Closing')]), after: s => doc([p('Intro', s), '<p></p>', NUM(['one', 'two']), p('Closing')]) },
  { name: 'P1 a paragraph after one list, another follows', anchor: 'Closing', before: s => doc([p('Intro'), NUM(['one', 'two']), p('Closing', s), NUM(['solo'])]), after: s => doc([p('Intro'), NUM(['one', 'two']), p('Closing', s), '<p></p>', NUM(['solo'])]) },
  { name: 'P2 the LAST paragraph', anchor: 'Tail', before: s => doc([p('Intro'), NUM(['one', 'two']), p('Tail', s)]), after: s => doc([p('Intro'), NUM(['one', 'two']), p('Tail', s), '<p></p>']) },
];

for (const sh of SHAPES) {
  test(`${sh.name}: the anchor's style spelled both ways before / after the write is the SAME block -- insert_image preserves (was: prefixSame false)`, () => {
    const o = op(sh.anchor);
    const before = obsOf(sh.before(ALT), { images: [] });
    const after = obsOf(sh.after(FLIPPED), { images: [imageRow(o)] });
    const v = img.verifyPreservation(o, before, after);
    assert.equal(v.ok, true, JSON.stringify(v.evidence));
    assert.equal(v.evidence.prefixSame, true);
    assert.equal(v.evidence.prefixDiff, undefined);
    // the unchanged spelling passes too (the pre-existing behaviour)
    assert.equal(img.verifyPreservation(o, before, obsOf(sh.after(ALT), { images: [imageRow(o)] })).ok, true);
  });

  test(`${sh.name}: insert_shape on the SAME anchor and spellings preserves -- the family the image check is aligned to`, () => {
    const o = shp.plan({ intent: 'insert_shape', selector: { afterParagraph: sh.anchor }, shape: { type: 'rect', widthMm: 40, heightMm: 20, fill: '1E64C8', stroke: '000000', text: 'ZL shape text' } }, 0).operation;
    const row = { text: o.text, paragraph: '', previous: sh.anchor, drawingType: 'inline', wrapType: 'through', behindDoc: null, hRel: null, hAlign: null, hOffset: null, vRel: null, vAlign: null, vOffset: null, widthEmu: o.widthEmu, heightEmu: o.heightEmu };
    const v = shp.verifyPreservation(o, obsOf(sh.before(ALT), { shapes: [], images: [] }), obsOf(sh.after(FLIPPED), { shapes: [row], images: [] }));
    assert.equal(v.ok, true, JSON.stringify(v.evidence));
  });

  test(`${sh.name}: a REAL change is still caught -- a different anchor border, a changed anchor text, a changed NON-anchor prefix block`, () => {
    const o = op(sh.anchor);
    const before = obsOf(sh.before(ALT), { images: [] });
    const red = (afterHtml, label) => { const v = img.verifyPreservation(o, before, obsOf(afterHtml, { images: [imageRow(o)] })); assert.equal(v.ok, false, label); return v; };
    const realBorder = red(sh.after('margin:0cm;border-left:1px solid;border-top:none;border-bottom:none'), 'a real border change on the anchor');
    assert.equal(realBorder.evidence.prefixSame, false);
    // the evidence names the block and both sides (the anchor is shown in its normalized spelling, the one the compare used)
    assert.equal(realBorder.evidence.prefixDiff.before[3], FLIPPED);
    assert.match(realBorder.evidence.prefixDiff.after[3], /border-left:1px solid/);
    red(sh.after(FLIPPED).replace(sh.anchor, `${sh.anchor} CHANGED`), 'a changed anchor text');
  });
}

test('a NON-anchor block of the prefix keeps the exact compare (only the anchor is normalized): a flipped spelling on the paragraph BEFORE the anchor still fails', () => {
  const o = op('Closing');
  const before = obsOf(doc([p('Intro', ALT), NUM(['one', 'two']), p('Closing', ALT), NUM(['solo'])]), { images: [] });
  const after = obsOf(doc([p('Intro', FLIPPED), NUM(['one', 'two']), p('Closing', FLIPPED), '<p></p>', NUM(['solo'])]), { images: [imageRow(o)] });
  const v = img.verifyPreservation(o, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.prefixSame, false);
  assert.equal(v.evidence.prefixDiff.index, 0);
});

test('regression: a document WITHOUT a list, and a list-item anchor (middle / last), verify exactly as before', () => {
  const o = op('Body');
  const b = obsOf(doc([p('Intro'), p('Body', ALT), p('Outro')]), { images: [] });
  const a = obsOf(doc([p('Intro'), p('Body', ALT), '<p></p>', p('Outro')]), { images: [imageRow(o)] });
  assert.equal(img.verifyPreservation(o, b, a).ok, true);
  const lo = op('two');
  const lb = obsOf(doc([p('Intro'), NUM(['one', 'two', 'three'])]), { images: [] });
  const la = obsOf(doc([p('Intro'), NUM(['one', 'two']), '<p></p>', NUM(['three'])]), { images: [imageRow(lo)] });
  assert.equal(img.verifyPreservation(lo, lb, la).ok, true);
  const bad = obsOf(doc([p('Intro'), NUM(['one', 'two', 'three']), '<p></p>']), { images: [imageRow(lo)] });
  assert.equal(img.verifyPreservation(lo, lb, bad).ok, false);
});
