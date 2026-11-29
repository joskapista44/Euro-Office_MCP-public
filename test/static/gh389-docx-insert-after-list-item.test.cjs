'use strict';

/**
 * GH #389 (DOCX PU, the #387 follow-on): a list item could not be used as an
 * `{ afterParagraph }` anchor -- MEASURED (run 73f630, main a987664f harness, T7 naiveFill):
 * `insert_paragraphs { selector: { afterParagraph: "<last list item>" } }` refused
 * `insert-paragraphs-anchor-not-found`, which was misleading: the resolver's own text match
 * never reaches a per-item identity at all (a `list` block's text is every item joined with a
 * space, inventory.cjs `blockText`), so neither the resolver's existing kind-gate nor its real
 * reason ever surfaced.
 *
 * Fix: `paragraph-list-anchor.cjs`'s shared `resolveAfterParagraphAnchor`, now used by both
 * `insert_paragraphs` and `insert_table` (the two families this card names; image/shape/chart/
 * section-break-insert keep their own separate, unchanged copy of the old resolver -- out of
 * scope here, listed in the delivery). A list item anchors ONLY when it is the LAST item of its
 * list (the new content lands right after the whole list, outside it, every item unchanged);
 * a non-last item is refused by name, `list-item-not-last`, never guessed.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { resolveAfterParagraphAnchor } = require('../../src/adapters/docx/families/paragraph-list-anchor.cjs');
const pi = require('../../src/adapters/docx/families/paragraphs-insert.cjs');
const ti = require('../../src/adapters/docx/families/table-insert.cjs');

const obsOf = html => ({ primary: normalizeInventory({ html, paragraphs: [] }) });
const primaryOf = html => obsOf(html).primary;

// ---- the shared resolver, directly ------------------------------------------------------------

test('resolveAfterParagraphAnchor: the LAST item of a list resolves -- target is the CONTAINING LIST BLOCK (so blocks.indexOf finds it), anchorText is the ITEM\'s own text', () => {
  const html = '<p>Intro</p><ul><li>one</li><li>two</li><li>three</li></ul><p>Outro</p>';
  const primary = primaryOf(html);
  const r = resolveAfterParagraphAnchor(primary, 'three');
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.kind, 'list');
  assert.equal(primary.blocks.indexOf(r.target) >= 0, true, 'the target is one of the real top-level blocks');
  assert.equal(r.anchorText, 'three');
});

test('resolveAfterParagraphAnchor: a NON-last item is refused by name, LIST_ITEM_NOT_LAST, never guessed', () => {
  const html = '<ul><li>one</li><li>two</li><li>three</li></ul>';
  const r = resolveAfterParagraphAnchor(primaryOf(html), 'two');
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'LIST_ITEM_NOT_LAST');
});

test('resolveAfterParagraphAnchor: the SAME item text in TWO different lists is AMBIGUOUS, not a silent first-match', () => {
  const html = '<ul><li>dup</li></ul><p>between</p><ol><li>x</li><li>dup</li></ol>';
  const r = resolveAfterParagraphAnchor(primaryOf(html), 'dup');
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'AMBIGUOUS');
  assert.equal(r.candidates, 2);
});

test('resolveAfterParagraphAnchor: a single-item list resolves too (BEFORE this fix: UNSUPPORTED_TARGET_KIND -- the block-level text match already hit the whole list)', () => {
  const r = resolveAfterParagraphAnchor(primaryOf('<p>Intro</p><ul><li>only</li></ul>'), 'only');
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.kind, 'list');
  assert.equal(r.anchorText, 'only');
});

test('resolveAfterParagraphAnchor: an ordinary paragraph anchor, no list anywhere in the document, resolves exactly as before this card', () => {
  const r = resolveAfterParagraphAnchor(primaryOf('<p>Intro</p><p>Target</p><p>Outro</p>'), 'Target');
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.kind, 'paragraph');
  assert.equal(r.anchorText, 'Target');
});

test('resolveAfterParagraphAnchor: a text that matches BOTH a standalone paragraph and a list item elsewhere is genuinely AMBIGUOUS -- never silently preferring one candidate class over the other', () => {
  const html = '<p>Shared</p><ul><li>Shared</li><li>other</li></ul>';
  const r = resolveAfterParagraphAnchor(primaryOf(html), 'Shared');
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.ambiguity, 'AMBIGUOUS');
  assert.equal(r.candidates, 2);
});

test('resolveAfterParagraphAnchor: an anchor naming a TABLE\'s own joined text is still refused UNSUPPORTED_TARGET_KIND, unchanged', () => {
  const html = '<table><tr><td>cell</td></tr></table>';
  const r = resolveAfterParagraphAnchor(primaryOf(html), 'cell');
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'UNSUPPORTED_TARGET_KIND');
  assert.equal(r.kind, 'table');
});

test('resolveAfterParagraphAnchor: text matching NEITHER a block NOR any list item stays NOT_FOUND', () => {
  const r = resolveAfterParagraphAnchor(primaryOf('<p>Intro</p><ul><li>one</li></ul>'), 'nowhere');
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'NOT_FOUND');
});

// ---- insert_paragraphs, end to end --------------------------------------------------------------

const items = texts => texts.map(text => ({ text }));
const piOp = (overrides = {}) => pi.plan({ intent: 'insert_paragraphs', selector: { afterParagraph: 'three' }, paragraphs: items(['new1', 'new2']), ...overrides }, 0).operation;

test('insert_paragraphs: classify APPLY anchored on the last item of a list; after APPLY, the new paragraphs land right after the WHOLE list, the list itself byte-for-byte unchanged (verifyPreservation)', () => {
  const html = '<p>Intro</p><ul><li>one</li><li>two</li><li>three</li></ul><p>Outro</p>';
  const before = obsOf(html);
  const c = pi.classify(before.primary, piOp());
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const after = obsOf('<p>Intro</p><ul><li>one</li><li>two</li><li>three</li></ul><p>new1</p><p>new2</p><p>Outro</p>');
  const v = pi.verifyPreservation(piOp(), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  const vp = pi.verifyPrimitive(piOp(), before, after);
  assert.equal(vp.ok, true, JSON.stringify(vp.evidence));
});

test('insert_paragraphs: a NON-last item is a valid anchor since GH #489 U2a (APPLY, midList) -- the shared resolver still refuses it by default (insert_table below)', () => {
  const c = pi.classify(obsOf('<ul><li>one</li><li>two</li><li>three</li></ul>').primary, piOp({ selector: { afterParagraph: 'two' } }));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.midList, true);
});

test('insert_paragraphs verifyPreservation: a MUTATED list item inside the (list-anchored) unchanged prefix now FAILS -- the list\'s own content is part of the preservation key (canonicalBlock), not a silent pass', () => {
  const before = obsOf('<ul><li>one</li><li>two</li><li>three</li></ul>');
  const mutatedList = obsOf('<ul><li>one</li><li>TWO-CHANGED</li><li>three</li></ul><p>new1</p><p>new2</p>');
  const v = pi.verifyPreservation(piOp(), before, mutatedList);
  assert.equal(v.ok, false, 'a changed, non-anchor item inside the list must not pass as "prefix unchanged"');
});

// ---- insert_table, end to end --------------------------------------------------------------------

const tiOp = (overrides = {}) => ti.plan({ intent: 'insert_table', selector: { afterParagraph: 'three' }, rows: 1, cols: 1, ...overrides }, 0).operation;

test('insert_table: classify APPLY anchored on the last item of a list; after APPLY, the table lands right after the WHOLE list, the list unchanged (verifyPreservation, including the measured trailing-empty-paragraph artifact since the list was the last body element)', () => {
  const html = '<ul><li>one</li><li>two</li><li>three</li></ul>';
  const before = obsOf(html);
  const c = ti.classify(before.primary, tiOp());
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  const after = obsOf('<ul><li>one</li><li>two</li><li>three</li></ul><table><tr><td></td></tr></table><p></p>');
  const v = ti.verifyPreservation(tiOp(), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.equal(v.evidence.wasLast, true);
});

test('insert_table: a NON-last item is a valid anchor since GH #489 U2a-2 (APPLY, midList); the shared resolver still refuses it by default', () => {
  const c = ti.classify(obsOf('<ul><li>one</li><li>two</li><li>three</li></ul>').primary, tiOp({ selector: { afterParagraph: 'two' } }));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.midList, true);
});
