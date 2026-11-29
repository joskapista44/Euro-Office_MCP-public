'use strict';

/**
 * internal tracker U2 (building on this card's own U1 LIVE measurement, which found attachTo()'s
 * own text-match guard leaving `.props`/`.format`/`.runs`/`.engineInternalId` null for a track-mode
 * pending deletion and a twin-text pair). Unit tests for the two new, module-private helpers
 * `positionalUnits()` and `decideAttachMode()` (both exported here for direct testing, the SAME
 * convention `parseBlocks`/`decorate`/`locateChangeBlockByReviewedElement` already use), isolated
 * from the full `normalizeInventory()`/`attachProperties()` pipeline the acceptance-level tests
 * (`test/acceptance/gh229-format-text-write-release.test.cjs`,
 * `test/static/docx-gh422-v4-read-tool-projection.test.cjs`) already exercise end to end.
 *
 * U2 v2 (the card's own REVIEW of U2 v1): adds unit tests for `formattableTextOccurrences()`
 * (families/formatting.cjs) -- the new, dedicated classify()-level gate that keeps a
 * position-provable duplicate-text target from actually DISPATCHING a write, independently of
 * the read-side attachMode fix above.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { positionalUnits, decideAttachMode, decorate, parseBlocks, attachProperties } = require('../../src/adapters/docx/inventory.cjs');
const { formattableTextOccurrences } = require('../../src/adapters/docx/families/formatting.cjs');

// ---- positionalUnits() -----------------------------------------------------------------------

test('positionalUnits: paragraph/heading blocks pass through directly, in order', () => {
  const blocks = decorate(parseBlocks('<h1>Head</h1><p>Body</p>'));
  const units = positionalUnits(blocks);
  assert.equal(units.length, 2);
  assert.equal(units[0].text, 'Head');
  assert.equal(units[1].text, 'Body');
});

test('positionalUnits: a list block is flattened into ONE unit per item, never as one unit for the whole list', () => {
  const blocks = decorate(parseBlocks('<p>Before</p><ul><li>One</li><li>Two</li></ul><p>After</p>'));
  const units = positionalUnits(blocks);
  assert.deepEqual(units.map(u => u.text), ['Before', 'One', 'Two', 'After']);
});

test('positionalUnits: a table block is excluded entirely -- it never contributes a unit', () => {
  const blocks = decorate(parseBlocks('<p>Before</p><table><tr><td>Cell</td></tr></table><p>After</p>'));
  const units = positionalUnits(blocks);
  assert.deepEqual(units.map(u => u.text), ['Before', 'After']);
});

test('positionalUnits: an empty-text paragraph is excluded -- mirrors the engine\'s own top-level walk, which skips a paragraph whose text is empty/whitespace-only (docx-driver.cjs:610-613)', () => {
  const blocks = decorate(parseBlocks('<p>Before</p><p></p><p>   </p><p>After</p>'));
  const units = positionalUnits(blocks);
  assert.deepEqual(units.map(u => u.text), ['Before', 'After']);
});

test('positionalUnits: an empty-text list item is ALSO excluded, the same way, even though its siblings in the SAME list are not', () => {
  const blocks = decorate(parseBlocks('<ul><li>One</li><li></li><li>Three</li></ul>'));
  const units = positionalUnits(blocks);
  assert.deepEqual(units.map(u => u.text), ['One', 'Three']);
});

test('positionalUnits: each unit\'s own `node` is the EXACT block/item object (identity-preserving, for Map-keying by node)', () => {
  const blocks = decorate(parseBlocks('<p>Only</p>'));
  const units = positionalUnits(blocks);
  assert.equal(units[0].node, blocks[0]);
});

// ---- decideAttachMode() ----------------------------------------------------------------------

const unit = text => ({ node: { text }, text });
const raw = (text, extra = {}) => ({ text, ...extra });

test('decideAttachMode: a length mismatch (fewer/more units than paragraphs) -> text-match, reason length-mismatch, regardless of content', () => {
  assert.deepEqual(decideAttachMode([unit('A')], [raw('A'), raw('B')], undefined), { mode: 'text-match', reason: 'length-mismatch' });
  assert.deepEqual(decideAttachMode([unit('A'), unit('B')], [raw('A')], undefined), { mode: 'text-match', reason: 'length-mismatch' });
});

test('decideAttachMode: equal lengths, every pair\'s text matches directly -> positional, reason null', () => {
  const units = [unit('A'), unit('B'), unit('B')]; // a twin pair, B/B -- position alone proves it once lengths match
  const paragraphs = [raw('A'), raw('B'), raw('B')];
  assert.deepEqual(decideAttachMode(units, paragraphs, undefined), { mode: 'positional', reason: null });
});

test('decideAttachMode: equal lengths, ONE pair mismatches with no track-changes available -> text-match, reason names the FIRST failing index', () => {
  const units = [unit('A'), unit('B')];
  const paragraphs = [raw('A'), raw('DIFFERENT')];
  assert.deepEqual(decideAttachMode(units, paragraphs, undefined), { mode: 'text-match', reason: 'positional-text-mismatch@1' });
});

test('decideAttachMode: a mismatched pair IS explained by that paragraph\'s own pending TextRem deletion (reviewedElement === engineInternalId) -> positional', () => {
  const units = [unit('keep end')]; // the HTML projection already shows the deletion applied
  const paragraphs = [raw('keep DELETEME end', { engineInternalId: 'P1' })]; // the raw array still carries it
  const trackChanges = { trackModeOn: true, allChanges: [{ type: 'TextRem', value: 'DELETEME', reviewedElement: 'P1' }] };
  assert.deepEqual(decideAttachMode(units, paragraphs, trackChanges), { mode: 'positional', reason: null });
});

test('decideAttachMode: a deletion tied to a DIFFERENT paragraph (reviewedElement mismatch) never explains this one\'s own mismatch -- stays text-match', () => {
  const units = [unit('keep end')];
  const paragraphs = [raw('keep DELETEME end', { engineInternalId: 'P1' })];
  const trackChanges = { trackModeOn: true, allChanges: [{ type: 'TextRem', value: 'DELETEME', reviewedElement: 'SOME-OTHER-PARAGRAPH' }] };
  assert.deepEqual(decideAttachMode(units, paragraphs, trackChanges), { mode: 'text-match', reason: 'positional-text-mismatch@0' });
});

test('decideAttachMode: track mode OFF never uses the deletion-adjusted check, even if the value/reviewedElement would otherwise match', () => {
  const units = [unit('keep end')];
  const paragraphs = [raw('keep DELETEME end', { engineInternalId: 'P1' })];
  const trackChanges = { trackModeOn: false, allChanges: [{ type: 'TextRem', value: 'DELETEME', reviewedElement: 'P1' }] };
  assert.deepEqual(decideAttachMode(units, paragraphs, trackChanges), { mode: 'text-match', reason: 'positional-text-mismatch@0' });
});

test('decideAttachMode: an UNOBSERVABLE: engineInternalId never ties a deletion to that paragraph (the SAME guard locateChangeBlockByReviewedElement already applies)', () => {
  const units = [unit('keep end')];
  const paragraphs = [raw('keep DELETEME end', { engineInternalId: 'UNOBSERVABLE:no-such-getter' })];
  const trackChanges = { trackModeOn: true, allChanges: [{ type: 'TextRem', value: 'DELETEME', reviewedElement: 'UNOBSERVABLE:no-such-getter' }] };
  assert.deepEqual(decideAttachMode(units, paragraphs, trackChanges), { mode: 'text-match', reason: 'positional-text-mismatch@0' });
});

test('decideAttachMode: a non-TextRem change (e.g. TextAdd) tied to the SAME paragraph never explains a mismatch -- only TextRem\'s own value is ever removed', () => {
  const units = [unit('keep end')];
  const paragraphs = [raw('keep DELETEME end', { engineInternalId: 'P1' })];
  const trackChanges = { trackModeOn: true, allChanges: [{ type: 'TextAdd', value: 'DELETEME', reviewedElement: 'P1' }] };
  assert.deepEqual(decideAttachMode(units, paragraphs, trackChanges), { mode: 'text-match', reason: 'positional-text-mismatch@0' });
});

test('decideAttachMode: two deletions tied to the SAME paragraph are BOTH removed before the comparison', () => {
  const units = [unit('keep  end')]; // two words removed, two spaces left behind
  const paragraphs = [raw('keep ONE TWO end', { engineInternalId: 'P1' })];
  const trackChanges = { trackModeOn: true, allChanges: [
    { type: 'TextRem', value: 'ONE', reviewedElement: 'P1' },
    { type: 'TextRem', value: 'TWO', reviewedElement: 'P1' },
  ] };
  assert.deepEqual(decideAttachMode(units, paragraphs, trackChanges), { mode: 'positional', reason: null });
});

test('decideAttachMode: zero units and zero paragraphs -- vacuously positional (nothing to attach, nothing to prove wrong)', () => {
  assert.deepEqual(decideAttachMode([], [], undefined), { mode: 'positional', reason: null });
});

// ---- attachProperties() end-to-end return shape -----------------------------------------------

test('attachProperties: returns { blocks, attachMode, attachModeReason } -- not a bare blocks array', () => {
  const blocks = decorate(parseBlocks('<p>Only</p>'));
  const out = attachProperties(blocks, [raw('Only')], undefined);
  assert.ok(Array.isArray(out.blocks));
  assert.equal(out.attachMode, 'positional');
  assert.equal(out.attachModeReason, null);
});

test('attachProperties: a twin pair with a provable position attaches CORRECTLY by position -- the first block gets the first paragraph\'s own props, the second the second\'s, never both the same one', () => {
  const blocks = decorate(parseBlocks('<p>Twin</p><p>Twin</p>'));
  const out = attachProperties(blocks, [raw('Twin', { props: { bold: true } }), raw('Twin', { props: { bold: false } })], undefined);
  assert.deepEqual(out.blocks[0].props, { bold: true });
  assert.deepEqual(out.blocks[1].props, { bold: false });
});

test('attachProperties: a length mismatch leaves a twin pair null, BYTE-IDENTICAL to the pre-U2 text-match rule (hits.length > 1 -> null)', () => {
  const blocks = decorate(parseBlocks('<p>Twin</p><p>Twin</p><p>Extra unmatched block</p>'));
  const out = attachProperties(blocks, [raw('Twin', { props: { bold: true } }), raw('Twin', { props: { bold: false } })], undefined);
  assert.equal(out.attachMode, 'text-match');
  assert.equal(out.blocks[0].props, null);
  assert.equal(out.blocks[1].props, null);
});

test('attachProperties: a UNIQUE text match is UNCHANGED when attachMode is text-match -- the pre-U2 primary path, untouched', () => {
  const blocks = decorate(parseBlocks('<p>Unique</p><p>Extra unmatched block too</p>'));
  // force text-match via a length mismatch (3 paragraphs would be needed for 2 units + 1 extra
  // HTML block -- here paragraphs intentionally has only 1, well under the unit count)
  const out = attachProperties(blocks, [raw('Unique', { props: { bold: true } })], undefined);
  assert.equal(out.attachMode, 'text-match');
  assert.deepEqual(out.blocks[0].props, { bold: true });
  assert.equal(out.blocks[1].props, null, 'the second block has no raw paragraph at all -- unknown, never guessed');
});

// ---- formattableTextOccurrences() (families/formatting.cjs, U2 v2) ---------------------------
// internal tracker U2 v2 (the card's own REVIEW of U2 v1): classifyInner()'s new, dedicated,
// named gate -- fires whenever a format_text target's own text is not document-wide unique among
// FORMATTABLE_KINDS (paragraph/heading) blocks, INDEPENDENTLY of inventory.cjs's attachMode, so a
// position-provable duplicate still refuses to WRITE (0 dispatch) rather than landing on an
// unproven occurrence or coming back uncertain post-dispatch. The full classify()-level behavior
// (both whole-paragraph and range) is covered end to end by
// test/acceptance/gh229-format-text-write-release.test.cjs's own (ii)/(ii-b) -- these are unit
// tests for the counting helper itself, isolated from selector/dispatch machinery.

test('formattableTextOccurrences: a unique paragraph text counts 1', () => {
  const primary = { blocks: [{ kind: 'paragraph', text: 'Alone' }, { kind: 'paragraph', text: 'Other' }] };
  assert.equal(formattableTextOccurrences(primary, 'Alone'), 1);
});

test('formattableTextOccurrences: a duplicated paragraph text counts every occurrence, normalized', () => {
  const primary = { blocks: [{ kind: 'paragraph', text: 'Dup' }, { kind: 'paragraph', text: '  Dup  ' }, { kind: 'heading', text: 'Dup', level: 1 }] };
  assert.equal(formattableTextOccurrences(primary, 'Dup'), 3, 'whitespace-only differences and heading-vs-paragraph kind both still count -- norm() + FORMATTABLE_KINDS');
});

test('formattableTextOccurrences: a list-item or table-cell sharing the SAME text does NOT count -- only FORMATTABLE_KINDS (paragraph/heading) blocks are formattable targets at all', () => {
  const primary = { blocks: [
    { kind: 'paragraph', text: 'Shared' },
    { kind: 'list', items: [{ text: 'Shared' }] },
    { kind: 'table', rows: [[{ text: 'Shared' }]] },
  ] };
  assert.equal(formattableTextOccurrences(primary, 'Shared'), 1, 'the list item and table cell are not format_text-addressable in the first place (resolveFormattable\'s own FORMATTABLE_KINDS guard) -- they must not inflate this count either');
});

test('formattableTextOccurrences: no blocks at all / no matching text -> 0', () => {
  assert.equal(formattableTextOccurrences({ blocks: [] }, 'Anything'), 0);
  assert.equal(formattableTextOccurrences({ blocks: [{ kind: 'paragraph', text: 'Other' }] }, 'Nowhere'), 0);
});
