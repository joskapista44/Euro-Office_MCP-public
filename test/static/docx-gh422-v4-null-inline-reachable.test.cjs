'use strict';

/**
 * GH #422 v4 (the card's own U3 v3 review, point 2): disproves the "null is always refused by
 * an earlier gate" hypothesis rather than assuming either resolution. `resolved.target.inline
 * === null` with `resolved.ok === true` IS reachable through the real
 * normalizeInventory -> resolveStableTarget pipeline, with no hand-built mock target and no
 * skipped attachTo() call.
 *
 * The mechanism: attachTo()'s own live-text match (inventory.cjs) requires the block's text to
 * be UNIQUE among the driver's property-read paragraphs (`list.filter(p => norm(p.text) ===
 * norm(node.text))`); when two live paragraphs share the same normalized text, `node.inline`
 * stays `null` for BOTH -- already proven by
 * docx-gh422-v3-inline-never-undefined.test.cjs's "no unique text match" case. What that test
 * did not check is whether `resolveStableTarget` can still return `ok: true` on one of those
 * two blocks. `resolveSectionParagraph` (the `sectionHeading` + `paragraphOrdinal` selector)
 * does exactly that: it picks a block by its POSITION within a section, never by a text-
 * uniqueness requirement. So a selector using it can disambiguate two duplicate-text paragraphs
 * that attachTo() itself could not -- landing `resolved.ok === true` on a block whose `inline`
 * is `null`.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { resolveStableTarget } = require('../../src/adapters/docx/resolver.cjs');

test('resolveStableTarget can return ok:true on a block whose inline is null (two duplicate-text paragraphs, ordinal selector)', () => {
  const inv = normalizeInventory({
    html: '<h1>Section</h1><p>Note</p><p>Note</p>',
    paragraphs: [
      { text: 'Note', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] },
      { text: 'Note', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] },
    ],
    document: {},
  });
  // The non-unique live-text match already lands null on BOTH duplicate paragraphs -- the
  // precondition this test's selector then exploits.
  const notes = inv.blocks.filter(b => b.kind === 'paragraph' && b.text === 'Note');
  assert.equal(notes.length, 2);
  for (const n of notes) assert.equal(n.inline, null);

  const resolved = resolveStableTarget({ blocks: inv.blocks }, { sectionHeading: 'Section', paragraphOrdinal: 2 });
  assert.equal(resolved.ok, true, 'a position-based selector resolves uniquely even though the text match does not');
  assert.equal(resolved.target.inline, null, 'the resolved target still carries the non-unique-match null, not an array');
});

test('REGRESSION GUARD: the SAME shape with a unique paragraph (no duplicate) resolves with a real inline array, not null', () => {
  const inv = normalizeInventory({
    html: '<h1>Section</h1><p>Unique line</p>',
    paragraphs: [
      { text: 'Unique line', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] },
    ],
    document: {},
  });
  const resolved = resolveStableTarget({ blocks: inv.blocks }, { sectionHeading: 'Section', paragraphOrdinal: 1 });
  assert.equal(resolved.ok, true);
  assert.deepEqual(resolved.target.inline, ['pgNum'], 'a unique live match is unaffected -- the gap is specific to non-unique text matches');
});
