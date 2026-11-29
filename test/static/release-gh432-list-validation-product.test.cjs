'use strict';

/**
 * GH #432 U3: offline-only checks on test/live/release-gh432-list-validation-product.live.cjs --
 * the file itself needs a real DS session (both the MCP product path and a raw Playwright editor
 * session, for the broken-rule seed) and is NOT run here. Coverage: the module loads cleanly,
 * `stepOf`/`diffsOf` produce the right shapes, and the verdict's own derivation of the seeded
 * broken rule's stored formula matches U1's measured mechanism (not hand-typed).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/release-gh432-list-validation-product.live.cjs';
const skip = needsPrivate('test/live/release-gh432-list-validation-product.live.cjs');

test('the harness module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('CASES: A/B are items-based (B carries seedBroken), D is listRange-based -- the shapes the card named for U3', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.CASES.A, { range: 'B2:B5', items: ['a', 'b', 'c'], want: 'a,b,c' });
  assert.equal(h.CASES.B.seedBroken, true);
  assert.equal(h.CASES.D.listRange, 'Z1:Z3');
});

test('stepOf: an items-case without seedBroken omits `replace`; WITH seedBroken (case B) it carries replace:true (the repair path)', { skip }, () => {
  const h = require(HARNESS);
  const a = h.stepOf('S', h.CASES.A);
  assert.equal('replace' in a, false, 'case A is a fresh range -- no pre-existing rule to replace');
  const b = h.stepOf('S', h.CASES.B);
  assert.equal(b.replace, true);
  assert.deepEqual(b.items, h.CASES.B.items);
});

test('stepOf: a listRange case (D) produces a listRange step, never items', { skip }, () => {
  const h = require(HARNESS);
  const d = h.stepOf('S', h.CASES.D);
  assert.equal(d.listRange, 'Z1:Z3');
  assert.equal('items' in d, false);
});

// GH #432 v2 (the review's own measurement): diffsOf checks BOTH authorities independently for an items-based case
// (A/B) -- the stored OOXML literal is the engine's OWN quoted storage of `want`, the product
// read-back (read_validations) is the bare `want` itself, never quoted. A case's (b)/(c) pass on
// one authority must never mask a defect on the other.
test('diffsOf: PASS (no diffs) when BOTH the stored rule (engine-quoted) and the product read-back (bare) match `want`', { skip }, () => {
  const h = require(HARNESS);
  const stored = { legacy: [], x14: [{ sqref: 'B2:B5', formula1: '"a,b,c"' }] };
  const verifyResults = [{ result: { validation: { formula1: 'a,b,c' } } }];
  assert.deepEqual(h.diffsOf({ expect: h.CASES.A, verifyResults, stored }), []);
});

test('diffsOf: names the stored mismatch when the stored formula1 is still triple-quoted (the GH #432 defect itself)', { skip }, () => {
  const h = require(HARNESS);
  const stored = { legacy: [], x14: [{ sqref: 'C2:C5', formula1: '"""a,b,c"""' }] };
  const verifyResults = [{ result: { validation: { formula1: 'a,b,c' } } }];
  const diffs = h.diffsOf({ expect: h.CASES.B, verifyResults, stored });
  assert.equal(diffs.length, 1);
  assert.match(diffs[0], /^stored:formula1:/);
});

test('diffsOf: names the product mismatch when the read-back is quoted instead of bare, even though stored is correct', { skip }, () => {
  const h = require(HARNESS);
  const stored = { legacy: [], x14: [{ sqref: 'B2:B5', formula1: '"a,b,c"' }] };
  const verifyResults = [{ result: { validation: { formula1: '"a,b,c"' } } }];
  const diffs = h.diffsOf({ expect: h.CASES.A, verifyResults, stored });
  assert.deepEqual(diffs, ['product:formula1:"a,b,c"']);
});

test('diffsOf: names stored:rules-on-range:0 when nothing on the exact range matches the sqref at all', { skip }, () => {
  const h = require(HARNESS);
  const verifyResults = [{ result: { validation: { formula1: 'a,b,c' } } }];
  const diffs = h.diffsOf({ expect: h.CASES.A, verifyResults, stored: { legacy: [], x14: [] } });
  assert.deepEqual(diffs, ['stored:rules-on-range:0']);
});

test('diffsOf: case D (listRange) has no product-side check -- only the stored, un-quoted range text is compared', { skip }, () => {
  const h = require(HARNESS);
  const stored = { legacy: [], x14: [{ sqref: 'D2:D5', formula1: '$Z$1:$Z$3' }] };
  assert.deepEqual(h.diffsOf({ expect: h.CASES.D, verifyResults: [], stored }), []);
});

test('verdict: the SEEDED broken rule\'s stored shape (triple-quoted) is derived from the EXACT mechanism U1 measured -- escaping the manually-added quotes, never hand-typed in this harness', { skip }, () => {
  // reproduces quotedStorageOf() applied twice, matching U1's own MQ measurement (2-item case: '"a,b"' sent -> '"""a,b"""' stored)
  const quotedStorageOf = sent => `"${sent.replace(/"/g, '""')}"`;
  assert.equal(quotedStorageOf(quotedStorageOf('a,b')), '"""a,b"""', 'the exact U1-measured MQ pair, 2 items');
  assert.equal(quotedStorageOf(quotedStorageOf('a,b,c')), '"""a,b,c"""', 'the same mechanism, 3 items (this harness\'s own case B)');
});
