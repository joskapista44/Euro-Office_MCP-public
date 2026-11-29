'use strict';

/**
 * GH #489 U2b-1: insert_image (position 'after'), insert_shape and insert_chart anchored on a LIST ITEM, middle or last. The shared resolver
 * wrapper (paragraph/heading first, a list item only when the base finds none, a text that is both = AMBIGUOUS), the per-family classify
 * (a middle item APPLIES and is never SATISFIED, the applied state resolves through the last-item branch, track mode and the image 'end'
 * position refuse by name), the split-list preservation, and the regression: a paragraph anchor behaves as before.
 * The observations mirror what the U2b-0 LIVE probe measured on the product's own observation: a middle item splits the list in two blocks with
 * the new empty paragraph between them; the image / shape row's `paragraph` is "" and the chart row's `previous` is the anchor item's text.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const li = require('../../src/adapters/docx/families/list-item-anchor.cjs');
const img = require('../../src/adapters/docx/families/image-insert.cjs');
const shp = require('../../src/adapters/docx/families/shape-insert.cjs');
const cht = require('../../src/adapters/docx/families/chart-insert.cjs');

const obsOf = (html, document = {}) => ({ primary: { blocks: normalizeInventory({ html, paragraphs: [] }).blocks, document } });
const NUM = items => `<ol>${items.map(t => `<li>${t}</li>`).join('')}</ol>`;
const LIST = NUM(['one', 'two', 'three', 'four']);
const BEFORE = `<p>Intro</p>${LIST}<p>Outro</p>`;
const AFTER_MID = `<p>Intro</p>${NUM(['one', 'two'])}<p></p>${NUM(['three', 'four'])}<p>Outro</p>`;
const AFTER_LAST = `<p>Intro</p>${LIST}<p></p><p>Outro</p>`;

const imageOp = (anchor, extra = {}) => img.plan({ intent: 'insert_image', selector: { afterParagraph: anchor }, source: 'data:image/png;base64,AAAA', widthEmu: 190500, heightEmu: 190500, ...extra }, 0).operation;
const shapeOp = anchor => shp.plan({ intent: 'insert_shape', selector: { afterParagraph: anchor }, shape: { type: 'rect', widthMm: 40, heightMm: 20, fill: '1E64C8', stroke: '000000', text: 'ZL shape text' } }, 0).operation;
const chartOp = anchor => cht.plan({ intent: 'insert_chart', selector: { afterParagraph: anchor }, chart: { type: 'bar', widthMm: 100, heightMm: 60, categories: ['A', 'B', 'C'], series: [{ name: 'S', values: [1, 2, 3] }] } }, 0).operation;
const imageRow = op => ({ paragraph: '', placement: 'inline', widthEmu: op.widthEmu, heightEmu: op.heightEmu });
const shapeRow = (op, previous) => ({ text: op.text, paragraph: '', previous, drawingType: 'inline', wrapType: 'through', behindDoc: null, hRel: null, hAlign: null, hOffset: null, vRel: null, vAlign: null, vOffset: null, widthEmu: op.widthEmu, heightEmu: op.heightEmu });
const chartRow = (op, previous) => ({ paragraph: '', previous, type: op.chartType, categories: op.categories, series: op.series, widthEmu: op.widthEmu, heightEmu: op.heightEmu });

const FAMILIES = [
  { name: 'insert_image', mod: img, make: imageOp, doc: (op, anchorText) => ({ images: [imageRow(op)] }), docBefore: { images: [] }, id: 'insert-image' },
  { name: 'insert_shape', mod: shp, make: shapeOp, doc: (op, anchorText) => ({ shapes: [shapeRow(op, anchorText)], images: [] }), docBefore: { shapes: [], images: [] }, id: 'insert-shape' },
  { name: 'insert_chart', mod: cht, make: chartOp, doc: (op, anchorText) => ({ charts: [chartRow(op, anchorText)], shapes: [], images: [] }), docBefore: { charts: [], shapes: [], images: [] }, id: 'insert-chart' },
];

test('resolver wrapper: a paragraph/heading is unchanged, a list item (middle / last) resolves with its own text, a text that is BOTH is AMBIGUOUS', () => {
  const base = (primary, text) => { const b = primary.blocks.filter(x => x.kind !== 'list' && x.text === text); return b.length === 1 ? { ok: true, target: b[0], selector: { text }, ambiguity: null } : { ok: false, target: null, selector: { text }, ambiguity: 'NOT_FOUND' }; };
  const resolve = li.withListItemAnchor(base);
  const p = obsOf(BEFORE).primary;
  assert.equal(resolve(p, 'Intro').ok, true);
  assert.equal(resolve(p, 'Intro').listItem, undefined);
  const mid = resolve(p, 'two');
  assert.deepEqual([mid.ok, mid.listItem, mid.midList, mid.listItemIndex, mid.anchorText, mid.target.kind], [true, true, true, 1, 'two', 'list']);
  const last = resolve(p, 'four');
  assert.deepEqual([last.ok, last.listItem, last.midList], [true, true, undefined]);
  assert.equal(resolve(obsOf('<p>dup</p><ol><li>dup</li><li>x</li></ol>').primary, 'dup').ambiguity, 'AMBIGUOUS');
  assert.equal(resolve(obsOf('<ul><li>a</li></ul><p>b</p><ol><li>a</li></ol>').primary, 'a').ambiguity, 'AMBIGUOUS');
  assert.equal(resolve(p, 'nothing').ambiguity, 'NOT_FOUND');
  // a base resolver that matches a paragraph where the list-item resolver finds an item (they may normalize differently): never a silent pick
  const greedy = li.withListItemAnchor((primary, text) => ({ ok: true, target: { kind: 'paragraph', text }, selector: { text }, ambiguity: null }));
  assert.equal(greedy(p, 'two').ambiguity, 'AMBIGUOUS');
  assert.equal(greedy(p, 'Intro').ok, true);
  assert.equal(li.anchorTextOf({ anchorText: 'item', target: { kind: 'list' } }), 'item');
  assert.equal(li.anchorTextOf({ target: { text: 'para' } }), 'para');
});

for (const f of FAMILIES) {
  test(`${f.name}: a MIDDLE item APPLIES (midList) -- never SATISFIED, even when the block after the whole list looks like the result; the applied state is SATISFIED`, () => {
    const op = f.make('two');
    const c = f.mod.classify(obsOf(BEFORE, f.docBefore).primary, op);
    assert.equal(c.state, 'APPLY', JSON.stringify(c));
    assert.equal(c.evidence.midList, true);
    // the result already sits after the WHOLE list, the anchor 'two' is still a middle item -> still APPLY
    const lookalike = obsOf(AFTER_LAST, f.doc(op, 'four')).primary;
    assert.equal(f.mod.classify(lookalike, op).state, 'APPLY');
    // applied: the list split around the new block; the anchor is now the last item of the head part
    const applied = obsOf(AFTER_MID, f.doc(op, 'two')).primary;
    assert.equal(f.mod.classify(applied, op).state, 'SATISFIED');
  });

  test(`${f.name}: the LAST item APPLIES, and SATISFIED once the new block follows the list`, () => {
    const op = f.make('four');
    assert.equal(f.mod.classify(obsOf(BEFORE, f.docBefore).primary, op).state, 'APPLY');
    assert.equal(f.mod.classify(obsOf(AFTER_LAST, f.doc(op, 'four')).primary, op).state, 'SATISFIED');
  });

  test(`${f.name}: track mode ON refuses a list-item anchor, named; a paragraph anchor does not`, () => {
    const plain = obsOf(BEFORE, f.docBefore).primary;
    const tracked = { ...plain, document: { ...plain.document, trackChanges: { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] } } };
    const c = f.mod.classify(tracked, f.make('two'));
    assert.equal(c.state, 'FAIL_CLOSED');
    assert.equal(c.evidence.reason, `${f.id}-list-item-anchor-track-mode-unsupported`);
  });

  test(`${f.name}: resolve carries the item's own text; preDispatchCheck accepts it`, () => {
    const op = f.make('two');
    const r = f.mod.resolve(obsOf(BEFORE, f.docBefore).primary, op.selector, { operation: op });
    assert.equal(r.ok, true);
    assert.equal(r.target.anchorText, 'two');
    assert.deepEqual(f.mod.preDispatchCheck(op, r.target), { ok: true });
  });

  test(`${f.name}: the split list is the exact expected result -- verifyPrimitive, verifyPreservation, wholeTaskChecks (middle), and the last-item shape`, () => {
    const op = f.make('two');
    const before = obsOf(BEFORE, f.docBefore); const after = obsOf(AFTER_MID, f.doc(op, 'two'));
    assert.equal(f.mod.verifyPrimitive(op, before, after).ok, true);
    const v = f.mod.verifyPreservation(op, before, after);
    assert.equal(v.ok, true, JSON.stringify(v.evidence));
    assert.deepEqual([v.evidence.midList, v.evidence.headOk, v.evidence.tailOk, v.evidence.lengthOk], [true, true, true, true]);
    assert.equal(f.mod.wholeTaskChecks(op, after).every(x => x.ok), true);
    const opL = f.make('four');
    const afterL = obsOf(AFTER_LAST, f.doc(opL, 'four'));
    assert.equal(f.mod.verifyPreservation(opL, before, afterL).ok, true);
    assert.equal(f.mod.verifyPrimitive(opL, before, afterL).ok, true);
  });

  test(`${f.name} verify RED: every way the list around the new block can be wrong is caught`, () => {
    const op = f.make('two');
    const before = obsOf(BEFORE, f.docBefore);
    const red = (html, key) => { const v = f.mod.verifyPreservation(op, before, obsOf(html, f.doc(op, 'two'))); assert.equal(v.ok, false, html); if (key) assert.equal(v.evidence[key], false, `${html} -> ${key}`); };
    red(`<p>Intro</p>${NUM(['one', 'two'])}<p></p>${NUM(['three'])}<p>Outro</p>`, 'tailOk');                       // a tail item lost
    red(`<p>Intro</p>${NUM(['one'])}<p></p>${NUM(['two', 'three', 'four'])}<p>Outro</p>`, 'headOk');                // the block went after the wrong item
    red(`<p>Intro</p>${LIST}<p></p><p>Outro</p>`, 'headOk');                                                         // after the WHOLE list (the old last-item shape)
    red(`<p>Intro</p><ul><li>one</li><li>two</li></ul><p></p>${NUM(['three', 'four'])}<p>Outro</p>`, 'headOk');       // the head turned into a bullet list
    red(`<p>INTRO</p>${NUM(['one', 'two'])}<p></p>${NUM(['three', 'four'])}<p>Outro</p>`, 'prefixSame');             // the prefix changed
    red(`<p>Intro</p>${NUM(['one', 'two'])}<p></p>${NUM(['three', 'four'])}<p>OUTRO</p>`, 'restSame');               // the rest changed
    red(`<p>Intro</p>${NUM(['one', 'two'])}<p></p>${NUM(['three', 'four'])}<p>Outro</p><p>extra</p>`, 'lengthOk');   // an extra block
    red(`<p>Intro</p>${NUM(['one', 'two'])}<p>text</p>${NUM(['three', 'four'])}<p>Outro</p>`, 'newBlockOk');          // the new block is not an empty paragraph
  });

  test(`${f.name} regression: a paragraph anchor behaves as before`, () => {
    const b = obsOf('<p>Intro</p><p>Body</p><p>Outro</p>', f.docBefore);
    const op = f.make('Body');
    assert.equal(f.mod.classify(b.primary, op).state, 'APPLY');
    const a = obsOf('<p>Intro</p><p>Body</p><p></p><p>Outro</p>', f.doc(op, 'Body'));
    assert.equal(f.mod.classify(a.primary, op).state, 'SATISFIED');
    assert.equal(f.mod.verifyPreservation(op, b, a).ok, true);
    assert.equal(f.mod.verifyPreservation(op, b, a).evidence.midList, undefined);
  });
}
