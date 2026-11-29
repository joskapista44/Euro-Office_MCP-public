'use strict';

/**
 * GH #429 U3: offline-only checks on test/live/docx-gh429-core-properties-product.live.cjs -- the
 * file itself needs a real DS session + the real product binary and is NOT run here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh429-core-properties-product.live.cjs';
const skip = needsPrivate('test/live/docx-gh429-core-properties-product.live.cjs', 'test/live/stored-content-gate.cjs', 'test/live/docx-rewrite.live.cjs', 'test/live/copy-cleanup.cjs');

test('the harness module loads and exports its own fixture constants', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.TITLE_V, 'string');
  assert.equal(typeof h.SUBJECT_V, 'string');
  assert.equal(typeof h.KEYWORDS_V, 'string');
  assert.ok(h.TITLE_V.length > 0 && h.SUBJECT_V.length > 0 && h.KEYWORDS_V.length > 0);
  // distinct values -- a copy-paste bug (all three identical) would pass the WRITE round's own
  // field-match checks even if the three fields were accidentally swapped
  assert.equal(new Set([h.TITLE_V, h.SUBJECT_V, h.KEYWORDS_V]).size, 3);
});

test('INACCESSIBLE_FILE_ID defaults to a numeric-string placeholder (the fileId schema\'s own shape)', { skip }, () => {
  const h = require(HARNESS);
  assert.match(h.INACCESSIBLE_FILE_ID, /^[0-9]+$/);
});
