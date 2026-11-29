'use strict';

/**
 * GH #421 round 2 U2/U3: offline-only checks on test/live/docx-gh421-content-control-value-
 * product.live.cjs -- the file itself needs a real DS session + the real product binary and is
 * NOT run here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh421-content-control-value-product.live.cjs';
const skip = needsPrivate('test/live/docx-gh421-content-control-value-product.live.cjs', 'test/live/stored-content-gate.cjs', 'test/live/docx-rewrite.live.cjs', 'test/live/copy-cleanup.cjs', 'test/live/docx-gh395-content-controls-boundary.live.cjs', 'test/live/docx-gh420-content-control-read-firstwrite.live.cjs');

test('the harness module loads and exports its own fixture constants', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.DATE_VALUE, 'string');
  assert.match(h.DATE_VALUE, /^\d{4}-\d{2}-\d{2}$/);
  assert.equal(typeof h.MISSING_TAG, 'string');
  assert.ok(h.MISSING_TAG.length > 0);
});

test('INACCESSIBLE_FILE_ID defaults to a numeric-string placeholder (the fileId schema\'s own shape)', { skip }, () => {
  const h = require(HARNESS);
  assert.match(h.INACCESSIBLE_FILE_ID, /^[0-9]+$/);
});

// GH #421 v7 (a maintainer's own LIVE finding, #ref): blocksUnchangedForL3's own null-tolerant,
// kind/text-strict block comparison -- the GREEN case is the exact ambiguity-resolution shape
// the live run hit, the RED cases are the corruption blocksUnchangedForL3 must still catch.

test('GREEN (the v7 live finding, reproduced): a non-excluded block whose own text/kind is unchanged but whose derived `inline` flips null -> non-null (ambiguity resolved by an earlier host-block edit) still counts as unchanged, and is recorded in `unmeasured`', { skip }, () => {
  const { blocksUnchangedForL3 } = require(HARNESS);
  const before = [
    { kind: 'paragraph', text: 'Alpha', inline: null },
    { kind: 'paragraph', text: 'Beta-host', inline: ['inlineLvlSdt'] },
  ];
  const after = [
    { kind: 'paragraph', text: 'Alpha', inline: ['inlineLvlSdt'] }, // text/kind unchanged, inline resolved
    { kind: 'paragraph', text: 'Changed-host-text', inline: ['inlineLvlSdt'] },
  ];
  const excluded = new Set([1]); // block 1 is the host block this round actually wrote
  const { ok, unmeasured } = blocksUnchangedForL3(before, after, excluded);
  assert.equal(ok, true);
  assert.deepEqual(unmeasured, [{ index: 0, key: 'inline' }]);
});

test('GREEN: two fields null on BOTH sides still count as unmeasured (never measured, so never silently passed as equal)', { skip }, () => {
  const { blocksUnchangedForL3 } = require(HARNESS);
  const before = [{ kind: 'paragraph', text: 'X', inline: null, fields: null }];
  const after = [{ kind: 'paragraph', text: 'X', inline: null, fields: null }];
  const { ok, unmeasured } = blocksUnchangedForL3(before, after, new Set());
  assert.equal(ok, true);
  assert.deepEqual(unmeasured, [{ index: 0, key: 'inline' }, { index: 0, key: 'fields' }]);
});

test('RED: a non-excluded block\'s own TEXT changing still fails, even though every other key matches', { skip }, () => {
  const { blocksUnchangedForL3 } = require(HARNESS);
  const before = [{ kind: 'paragraph', text: 'Original', inline: null }];
  const after = [{ kind: 'paragraph', text: 'Corrupted', inline: null }];
  const { ok } = blocksUnchangedForL3(before, after, new Set());
  assert.equal(ok, false);
});

test('RED: a non-excluded block\'s derived field changing between two NON-null values still fails (real corruption, not ambiguity resolution)', { skip }, () => {
  const { blocksUnchangedForL3 } = require(HARNESS);
  const before = [{ kind: 'paragraph', text: 'X', inline: ['inlineLvlSdt'] }];
  const after = [{ kind: 'paragraph', text: 'X', inline: [] }];
  const { ok } = blocksUnchangedForL3(before, after, new Set());
  assert.equal(ok, false);
});

test('an excluded index is skipped even when its text changes (the host block this round actually wrote)', { skip }, () => {
  const { blocksUnchangedForL3 } = require(HARNESS);
  const before = [{ kind: 'paragraph', text: 'Alpha' }];
  const after = [{ kind: 'paragraph', text: 'Beta' }];
  const { ok } = blocksUnchangedForL3(before, after, new Set([0]));
  assert.equal(ok, true);
});

test('falls back to the pre-v7 whole-array byte-identical compare when the block arrays are not same-shaped', { skip }, () => {
  const { blocksUnchangedForL3 } = require(HARNESS);
  const { ok } = blocksUnchangedForL3([{ kind: 'paragraph', text: 'A' }], [{ kind: 'paragraph', text: 'A' }, { kind: 'paragraph', text: 'B' }], new Set());
  assert.equal(ok, false);
  const same = blocksUnchangedForL3(null, null, new Set());
  assert.equal(same.ok, true);
});
