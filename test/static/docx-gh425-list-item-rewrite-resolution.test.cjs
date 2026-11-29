'use strict';

/**
 * GH #425 ([DOCX PU][WRITE], P2, parent #370) U2: `rewrite_paragraph` now resolves an existing
 * list item's own exact, unique text -- classify()/resolve() fall back to textUnits()'s
 * already-flattened list_item units when the flat block-level search NOT_FOUNDs, scoped to the
 * simplest selector shape (plain text, no anchors, no `contains`). verifyPrimitive (L1) and
 * wholeTaskChecks (L2) use the SAME fallback for presence/absence counting (countExact alone
 * cannot see a list item's own text at all) and additionally require the item's own numId/level
 * to survive, the measured U1 LIVE finding this unit exists to act on. verifyPreservation (L3)
 * needs no change beyond using the fallback-aware resolution -- a list item's `.props`/`.runs`
 * are already attached the SAME way a paragraph/heading block's are (inventory.cjs's attachTo()).
 *
 * U2v2 (a measured LIVE retry finding): the SAME task dispatched a SECOND time (a genuine
 * idempotent retry) on a list item was refused with the generic reason instead of SATISFIED --
 * the unanchored terminal branch had no way to recognize "op.text already exists uniquely" for a
 * list item. Fixed, but deliberately SCOPED to `resolveListItemFallback` alone (never the wider
 * `resolveTargetWithListItemFallback`, which also matches a plain paragraph/heading): an EXISTING
 * acceptance test (`docx-rewrite-slice.test.cjs`, "retry identity: without structural anchors a
 * missing original is FAIL_CLOSED, never a blind SATISFIED") deliberately requires an unanchored
 * NON-list retry to stay refused, and this fix must not widen past list items or it breaks that
 * invariant.
 *
 * All fixtures here are hand-built `primary` objects -- no `document` key, so trackChangesRefusal
 * never interferes (paragraph-lookup.cjs's own documented behaviour: a key entirely absent from
 * `primary` is "never asked", not "attempted and failed").
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const text = require('../../src/adapters/docx/families/text.cjs');

const item = (txt, { numId = 7, level = 0 } = {}) => ({
  text: txt,
  numbering: { numId, level },
  props: Object.freeze({ bold: false }),
  format: null,
  hyperlinks: null,
  noteRefs: null,
  sectionIndex: null,
  engineInternalId: null,
  runs: Object.freeze([Object.freeze({ text: txt, start: 0, end: txt.length, format: Object.freeze({}) })]),
});

const ITEM_A = 'GH425 list item A';
const ITEM_B = 'GH425 list item B, the target';
const ITEM_C = 'GH425 list item C';
const ITEM_B_NEW = 'GH425 list item B, REWRITTEN';

const listBlock = (items) => ({ kind: 'list', ordered: true, items });
const baseline = () => listBlock([item(ITEM_A), item(ITEM_B), item(ITEM_C)]);

test('classify(): a plain exact-text selector on an EXISTING list item resolves to APPLY (was: FAIL_CLOSED rewrite-terminal-identity-insufficient-selector)', () => {
  const primary = { blocks: [baseline()] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: ITEM_B }, text: ITEM_B_NEW });
  assert.equal(r.state, 'APPLY');
});

test('RED CONTROL: the SAME plain-text selector, run through the UNCHANGED flat block search alone, is NOT_FOUND (proves the fallback is doing the work, not some unrelated change)', () => {
  const { resolveStableTarget } = require('../../src/adapters/docx/resolver.cjs');
  const primary = { blocks: [baseline()] };
  const r = resolveStableTarget(primary, { text: ITEM_B });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'NOT_FOUND');
});

test('classify(): TWO list items sharing the exact same text -- a NEW, named ambiguity (not the generic insufficient-selector, not the block-level AMBIGUOUS)', () => {
  const primary = { blocks: [listBlock([item(ITEM_A), item(ITEM_B), item(ITEM_B)])] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: ITEM_B }, text: ITEM_B_NEW });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-list-item-ambiguous-old-target');
  assert.equal(r.evidence.candidates, 2);
});

test('classify(): a selector with NO list-item match at all (0 hits) falls through to the EXISTING generic reason -- behaviour unchanged for a genuinely absent text', () => {
  const primary = { blocks: [baseline()] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: 'nonexistent text' }, text: 'whatever' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
});

test('classify(): the fallback does NOT apply when the selector carries an anchor field (kind) -- scoped to the plain, simplest shape only', () => {
  const primary = { blocks: [baseline()] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: ITEM_B, kind: 'paragraph' }, text: ITEM_B_NEW });
  // unchanged behaviour: anchors present, but no terminal (new) text exists yet either -> the
  // pre-existing terminal-target-not-found path, never our list-item fallback.
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.notEqual(r.evidence.reason, 'rewrite-list-item-ambiguous-old-target');
});

test('classify(): the fallback does NOT apply when the selector carries contains:true -- resolveTextUnit has no notion of substring matching (a substring that ALSO happens to occur in the list block\'s own JOINED blockText would otherwise resolve through the UNRELATED, pre-existing contains-on-the-whole-block path -- picked a substring absent from every item\'s text, isolating this check to the fallback guard alone)', () => {
  const primary = { blocks: [baseline()] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: 'zzz-nonexistent-fragment', contains: true }, text: ITEM_B_NEW });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector', 'the fallback must not have fired -- same generic reason as before this card');
});

test('classify(): already-terminal retry (the list item ALREADY carries the new text) -- SATISFIED, same as the paragraph case', () => {
  const primary = { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)])] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: ITEM_B_NEW }, text: ITEM_B_NEW });
  assert.equal(r.state, 'SATISFIED');
});

test('classify(): a GENUINE unanchored retry on a LIST ITEM -- selector still names the OLD (now-gone) text, but op.text already exists uniquely as a list item -- SATISFIED (the measured LIVE retry finding: old text gone, new text present, no anchor to re-locate a terminal unit through)', () => {
  const primary = { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)])] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: ITEM_B }, text: ITEM_B_NEW });
  assert.equal(r.state, 'SATISFIED');
  assert.equal(r.evidence.proof, 'fresh-live-unanchored-retry-terminal-list-item');
});

test('RED CONTROL: the SAME unanchored retry shape for a PLAIN (non-list) paragraph stays FAIL_CLOSED -- this fix is deliberately SCOPED to list items only, preserving the EXISTING acceptance invariant (docx-rewrite-slice.test.cjs: "without structural anchors a missing original is FAIL_CLOSED, never a blind SATISFIED")', () => {
  const PLAIN_OLD = 'GH425 plain paragraph, old text';
  const PLAIN_NEW = 'GH425 plain paragraph, REWRITTEN';
  const primary = { blocks: [{ kind: 'paragraph', text: PLAIN_NEW, props: Object.freeze({ bold: false }) }] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: PLAIN_OLD }, text: PLAIN_NEW });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
});

test('RED CONTROL: an unanchored retry where op.text does NOT exist anywhere stays the EXISTING generic refusal -- no change for a genuinely absent target', () => {
  const primary = { blocks: [baseline()] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: 'never existed' }, text: 'also never existed' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
});

test('RED CONTROL: an unanchored DELETE retry (op.text is the empty string, old text genuinely gone) does NOT treat an UNRELATED empty paragraph elsewhere as this delete\'s own terminal state -- stays the existing generic refusal (the empty-string collision risk this fix deliberately excludes)', () => {
  const primary = { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)]), { kind: 'paragraph', text: '', props: Object.freeze({ bold: false }) }] };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: ITEM_B }, text: '' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
});

test('resolve(): the execution-time path (adapter.cjs resolveTarget calls this) ALSO resolves a list item, tagged kind:list_item so REWRITABLE_KINDS accepts it', () => {
  const primary = { blocks: [baseline()] };
  const r = text.resolve(primary, { text: ITEM_B });
  assert.equal(r.ok, true);
  assert.equal(r.target.kind, 'list_item');
  assert.equal(r.target.text, ITEM_B);
});

test('verifyPrimitive (L1): numId/level preserved -- the measured U1 LIVE finding this unit acts on', () => {
  const before = { primary: { blocks: [baseline()] } };
  const after = { primary: { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)])] } };
  const r = text.verifyPrimitive({ selector: { text: ITEM_B }, text: ITEM_B_NEW }, before, after);
  assert.equal(r.ok, true);
  assert.equal(r.evidence.numIdPreserved, true);
  assert.equal(r.evidence.levelPreserved, true);
  assert.equal(r.evidence.proof, 'fresh-live-terminal-state-list-item');
});

test('RED CONTROL verifyPrimitive (L1): a numId that CHANGED across the rewrite (simulated renumbering regression) fails, named', () => {
  const before = { primary: { blocks: [baseline()] } };
  const after = { primary: { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW, { numId: 99 }), item(ITEM_C)])] } };
  const r = text.verifyPrimitive({ selector: { text: ITEM_B }, text: ITEM_B_NEW }, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.numIdPreserved, false);
});

test('verifyPrimitive (L1): a plain paragraph target is UNCHANGED by this card -- still uses countExact\'s own path, not the list-item branch', () => {
  const para = { kind: 'paragraph', text: 'plain target', props: Object.freeze({ bold: false }) };
  const before = { primary: { blocks: [para] } };
  const after = { primary: { blocks: [{ kind: 'paragraph', text: 'plain target REWRITTEN', props: Object.freeze({ bold: false }) }] } };
  const r = text.verifyPrimitive({ selector: { text: 'plain target' }, text: 'plain target REWRITTEN' }, before, after);
  assert.equal(r.ok, true);
  assert.equal(r.evidence.proof, 'fresh-live-terminal-state');
});

test('verifyPreservation (L3): a list item\'s props are already attached (attachTo enriches every item) -- no change needed beyond fallback-aware resolution', () => {
  const before = { primary: { blocks: [baseline()] } };
  const after = { primary: { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)])] } };
  const r = text.verifyPreservation({ selector: { text: ITEM_B }, text: ITEM_B_NEW }, before, after);
  assert.equal(r.ok, true);
});

test('wholeTaskChecks (L2): "final text present once" sees a list item (countExact alone could not)', () => {
  const after = { primary: { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)])] } };
  const checks = text.wholeTaskChecks({ id: 'op1', selector: { text: ITEM_B }, text: ITEM_B_NEW }, after);
  const presentCheck = checks.find(c => c.name.includes('final text present once'));
  assert.ok(presentCheck);
  assert.equal(presentCheck.ok, true);
});

test('wholeTaskChecks (L2): "original target text absent" does not vacuously pass when the list item is UNCHANGED (the old text still there, unresolved by this card alone, would previously pass vacuously since resolveStableTarget never saw it)', () => {
  const after = { primary: { blocks: [baseline()] } }; // the rewrite never actually happened
  const checks = text.wholeTaskChecks({ id: 'op1', selector: { text: ITEM_B }, text: ITEM_B_NEW }, after);
  const absentCheck = checks.find(c => c.name.includes('original target text absent'));
  assert.ok(absentCheck);
  assert.equal(absentCheck.ok, false, 'the old text is STILL there as a list item -- must not vacuously pass');
});

test('wholeTaskChecks (L2): "original target text absent" passes once the list item genuinely carries the new text', () => {
  const after = { primary: { blocks: [listBlock([item(ITEM_A), item(ITEM_B_NEW), item(ITEM_C)])] } };
  const checks = text.wholeTaskChecks({ id: 'op1', selector: { text: ITEM_B }, text: ITEM_B_NEW }, after);
  const absentCheck = checks.find(c => c.name.includes('original target text absent'));
  assert.equal(absentCheck.ok, true);
});
