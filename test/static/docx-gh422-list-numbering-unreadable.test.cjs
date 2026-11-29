'use strict';

/**
 * GH #422 next version (card comment #ref): the LARGE run's 14 list-intent
 * "list-state-unreadable" failures all carried the SAME bare reason, with no way to tell a
 * genuine bridge refusal (BRIDGE_THREW, CAPABILITY_MISSING, ...) apart from a shape the driver
 * read but rejected (VALUE_SHAPE_INVALID) or a paragraph the driver never attempted to read at
 * all (no numberingUnreadable set). listState()/resolve() now carry that distinction as an
 * additive `detail` -- these tests exercise list.cjs directly (pure functions, no VM/bridge
 * mock needed: numberingUnreadable arrives on the block/item fixture exactly as inventory.cjs's
 * attachProperties() sets it from the driver's runInfo).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { listState, resolve } = require('../../src/adapters/docx/families/list.cjs');

const paraBlock = (text, extra = {}) => ({ kind: 'paragraph', text, numbering: null, numberingUnreadable: null, ...extra });
const listBlock = (items, extra = {}) => ({ kind: 'list', ordered: true, text: null, items, ...extra });

test('listState: a named bridge refusal on a plain paragraph -- unreadable with detail carrying the reason', () => {
  const primary = { blocks: [paraBlock('Target', { numberingUnreadable: 'BRIDGE_THREW' })] };
  const r = listState(primary, 'Target');
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'list-state-unreadable');
  assert.equal(r.detail, 'BRIDGE_THREW');
});

test('listState: a named bridge refusal on a list item -- same reason/detail shape as the paragraph case', () => {
  const item = { text: 'Target', numbering: null, numberingUnreadable: 'CAPABILITY_MISSING' };
  const primary = { blocks: [listBlock([item])] };
  const r = listState(primary, 'Target');
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'list-state-unreadable');
  assert.equal(r.detail, 'CAPABILITY_MISSING');
});

test('listState: numbering genuinely never attempted (no bridge refusal reported) -- unreadable, detail ABSENT', () => {
  const primary = { blocks: [paraBlock('Target')] };
  const r = listState(primary, 'Target');
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'list-state-unreadable');
  assert.equal('detail' in r, false, 'no guessed detail when the driver never named a reason');
});

test('listState: the bridge SUCCEEDED but the value shape is invalid -- numberingUnreadable absent, detail still absent (the VALUE_SHAPE_INVALID case lives at the driver, not here)', () => {
  // the driver computes VALUE_SHAPE_INVALID itself when rd() returns a non-null value that
  // validNumbering() rejects; list.cjs only ever sees the end result (numbering: null), so a
  // block with no numberingUnreadable and no numbering is indistinguishable here from the
  // never-attempted case above -- this test pins that equivalence, not a third code path.
  const primary = { blocks: [paraBlock('Target', { numbering: null, numberingUnreadable: null })] };
  const r = listState(primary, 'Target');
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'list-state-unreadable');
  assert.equal('detail' in r, false);
});

test('listState: numbering IS readable -- detail never appears on a successful read', () => {
  const item = { text: 'Target', numbering: { present: true, level: 0, numId: 7 }, numberingUnreadable: null };
  const primary = { blocks: [listBlock([item])] };
  const r = listState(primary, 'Target');
  assert.equal(r.ok, true);
  assert.equal('detail' in r, false);
});

test('listState: ambiguous match (two targets with the same text) -- detail never appears, reason stays list-target-ambiguous', () => {
  const primary = { blocks: [paraBlock('Dup', { numberingUnreadable: 'BRIDGE_THREW' }), paraBlock('Dup', { numberingUnreadable: 'BRIDGE_THREW' })] };
  const r = listState(primary, 'Dup');
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'list-target-ambiguous');
  assert.equal('detail' in r, false, 'the ambiguity reason never carried a bridge detail, named reason or not');
});

test('resolve: carries listState\'s detail through into its own ambiguity-bearing failure object', () => {
  const primary = { blocks: [paraBlock('Target', { numberingUnreadable: 'CAPABILITY_VERSION_MISMATCH' })] };
  const r = resolve(primary, { text: 'Target' });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'STATE-UNREADABLE');
  assert.equal(r.detail, 'CAPABILITY_VERSION_MISMATCH');
});

test('resolve: no detail on the never-attempted case -- the ok:false object has no detail key at all', () => {
  const primary = { blocks: [paraBlock('Target')] };
  const r = resolve(primary, { text: 'Target' });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'STATE-UNREADABLE');
  assert.equal('detail' in r, false);
});

test('resolve: an unrelated ambiguity (not-found) never carries a detail key', () => {
  const primary = { blocks: [] };
  const r = resolve(primary, { text: 'Missing' });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'TARGET-NOT_FOUND');
  assert.equal('detail' in r, false);
});
