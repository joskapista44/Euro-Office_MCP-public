'use strict';

/**
 * GH #422 U4 (offline-only checks): test/live/docx-gh422-u4-toc-fields-write-product.live.cjs
 * needs a real DS session and is NOT run here.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh422-u4-toc-fields-write-product.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh422-u4-toc-fields-write-product.live.cjs',
  'test/live/docx-gh397-toc-field-inventory.live.cjs',
  'test/live/docx-gh395-content-controls-boundary.live.cjs',
  'test/live/docx-gh393-track-changes-read-product.live.cjs',
  'test/live/docx-stored-content-release-gate.live.cjs',
);

test('the harness module loads without throwing and exports its own helpers', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.findByPrefix, 'function');
  assert.equal(typeof h.setupBodyNoToc, 'function');
  assert.equal(typeof h.SettleTimeoutError, 'function');
  assert.equal(typeof h.classifyCaughtError, 'function');
});

test('findByPrefix finds the block whose text starts with the prefix, and returns undefined otherwise (POZ+NEG)', { skip }, () => {
  const h = require(HARNESS);
  const blocks = [{ text: 'GH397PAGE host: whatever' }, { text: 'unrelated' }];
  assert.equal(h.findByPrefix(blocks, 'GH397PAGE host: '), blocks[0]);
  assert.equal(h.findByPrefix(blocks, 'NOT-A-PREFIX'), undefined);
});

test('setupBodyNoToc is a well-formed vm script, never calls AddTableOfContents, never creates a heading style', { skip }, () => {
  const vm = require('node:vm');
  const h = require(HARNESS);
  const body = h.setupBodyNoToc();
  assert.doesNotThrow(() => new vm.Script(`(function(){${body}})`));
  assert.doesNotMatch(body, /AddTableOfContents/);
  assert.doesNotMatch(body, /SetStyle\(doc\.GetStyle\('Heading/);
  assert.match(body, /CreateParagraph/);
});

test('every new literal (R2/R3/R5/NO_TOC text) is distinct from the others and from the h397/h393 fixture labels this card reuses', { skip }, () => {
  const h = require(HARNESS);
  const h397 = require('../live/docx-gh397-toc-field-inventory.live.cjs');
  const h393 = require('../live/docx-gh393-track-changes-read-product.live.cjs');
  const own = [h.R2_NEW_TEXT, h.R3_NEW_HEADING_TEXT, h.R5_NEW_TEXT, h.NO_TOC_PLAIN_TEXT];
  assert.equal(new Set(own).size, own.length, 'the harness\'s own new literals must be pairwise distinct');
  const reused = [h397.OUTSIDE, h397.P_H1_TEXT, h397.P_H2_TEXT, h397.P_H3_TEXT, h397.P_PAGE_HOST_LABEL,
    h397.P_DATE_HOST_LABEL, h397.P_PAGEREF_HOST_LABEL, h397.P_FIELDLINK_HOST_LABEL, h397.P_WITNESS_HOST_LABEL,
    h393.OUTSIDE, h393.P_PLAIN_BASE];
  for (const lit of own) for (const r of reused) assert.ok(lit.indexOf(r) < 0 && r.indexOf(lit) < 0, `${JSON.stringify(lit)} must not collide with reused fixture label ${JSON.stringify(r)}`);
});

test('classifyCaughtError: a SettleTimeoutError becomes NEM-MERT/setup-key-never-settled; any other error becomes ERROR (POZ+NEG)', { skip }, () => {
  const h = require(HARNESS);
  const settleErr = new h.SettleTimeoutError({ ms: 90000, polls: 18 });
  const r1 = h.classifyCaughtError(settleErr);
  assert.equal(r1.VERDICT, 'NEM-MERT');
  assert.equal(r1.NEM_MERT_REASON, 'setup-key-never-settled');
  assert.deepEqual(r1.setupSettle, { ms: 90000, polls: 18 });
  const r2 = h.classifyCaughtError(new Error('something else'));
  assert.equal(r2.VERDICT, 'ERROR');
  assert.match(r2.ERROR, /something else/);
});
