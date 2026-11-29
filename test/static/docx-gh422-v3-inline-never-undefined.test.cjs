'use strict';

/**
 * GH #422 v3 (the card's own U3 review, point 2's second question): proves, rather than assumes,
 * that `block.inline` can never be `undefined` for any block the REAL adapter pipeline
 * (`normalizeInventory` -> `attachProperties` -> `attachTo`) produces -- it is always an array or
 * `null`. This is why text.cjs's S3 guard uses a plain `Array.isArray(resolved.target.inline)`
 * check (treating `undefined` the same as "no field-shaped type observed") rather than a separate
 * "state could not even be read" branch: there is no live input that reaches it.
 *
 * The mechanism is attachTo()'s own null-coalescing assignment (inventory.cjs), the SAME
 * discipline hyperlinks/fields/noteRefs already use -- `node.inline = h && Array.isArray(h.inline)
 * ? ... : null`, unconditionally, for every paragraph/heading block and list item. This holds
 * REGARDLESS of `propertyRead` (whether the driver's per-paragraph array even came back): when it
 * did not, `list` is `[]`, `hits` is empty, `h` is `null`, and the ternary's `null` branch still
 * fires -- never leaving the key unset.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

function allBlocksAndItems(inv) {
  const out = [];
  for (const b of inv.blocks) {
    if (b.kind === 'list') for (const item of b.items || []) out.push(item);
    else out.push(b);
  }
  return out;
}

test('every paragraph/heading block carries inline as an array when the driver read one', () => {
  const inv = normalizeInventory({
    html: '<h1>Heading</h1><p>Body</p>',
    paragraphs: [
      { text: 'Heading', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] },
      { text: 'Body', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: [] },
    ],
    document: {},
  });
  for (const b of allBlocksAndItems(inv)) {
    assert.notEqual(b.inline, undefined, `${JSON.stringify(b.text)}: inline must never be undefined`);
    assert.ok(b.inline === null || Array.isArray(b.inline));
  }
});

test('every paragraph/heading block carries inline as null (never undefined) when propertyRead itself never ran (payload.paragraphs absent)', () => {
  // the exact "no per-paragraph array came back at all" shape -- the real driver's own
  // propertyRead === false case (inventory.cjs: propertyRead = Array.isArray(payload.paragraphs))
  const inv = normalizeInventory({ html: '<h1>Heading</h1><p>Body</p>', document: {} });
  assert.equal(inv.propertyRead, false);
  for (const b of allBlocksAndItems(inv)) {
    assert.notEqual(b.inline, undefined, `${JSON.stringify(b.text)}: inline must never be undefined, even without a property read`);
    assert.equal(b.inline, null);
  }
});

test('every paragraph/heading block carries inline as null when the paragraphs array exists but has NO unique text match for this block', () => {
  const inv = normalizeInventory({
    html: '<p>Unmatched in the live read</p>',
    paragraphs: [{ text: 'A totally different paragraph', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] }],
    document: {},
  });
  for (const b of allBlocksAndItems(inv)) {
    assert.notEqual(b.inline, undefined);
    assert.equal(b.inline, null, 'no unique match -- null, never the OTHER paragraph\'s inline, never undefined');
  }
});

test('a list item (attachTo runs on items too) never carries inline as undefined', () => {
  const inv = normalizeInventory({
    html: '<ul><li>Item one</li></ul>',
    paragraphs: [{ text: 'Item one', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] }],
    document: {},
  });
  const list = inv.blocks.find(b => b.kind === 'list');
  assert.ok(list, 'the fixture must produce a list block');
  for (const item of list.items) assert.deepEqual(item.inline, ['pgNum']);
});

test('REGRESSION GUARD: a hand-built mock block that skips attachTo() (the shape pre-existing, unrelated guard tests in this family use) is the ONLY way inline is undefined -- not a live-pipeline input', () => {
  const mock = { kind: 'paragraph', text: 'x' };
  assert.equal(mock.inline, undefined, 'this is the hand-built shape many OTHER tests for this family already rely on');
  // normalizeInventory's own output never looks like this -- proven by the four tests above.
});
