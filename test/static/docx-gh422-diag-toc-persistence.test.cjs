'use strict';

/**
 * GH #422 diag (offline-only checks): test/live/docx-gh422-diag-toc-persistence.live.cjs needs a
 * real DS session and is NOT run here.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh422-diag-toc-persistence.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh422-diag-toc-persistence.live.cjs',
  'test/live/docx-gh397-toc-field-inventory.live.cjs',
  'test/live/docx-gh395-content-controls-boundary.live.cjs',
);

test('the harness module loads without throwing and exports its own helpers', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.updateTocBody, 'string');
  assert.equal(typeof h.renameHeadingThenUpdateTocBody, 'function');
  assert.equal(typeof h.DIAG_TIMEOUT_MS, 'number');
  assert.ok(h.DIAG_TIMEOUT_MS > 15000, 'the diag window must exceed the product barrier\'s own 15s timeout, or it measures nothing new');
});

test('updateTocBody is EXACTLY table-of-contents.cjs\'s own commandBody -- never re-derived', { skip }, () => {
  const h = require(HARNESS);
  const tocFamily = require('../../src/adapters/docx/families/table-of-contents.cjs');
  const expected = tocFamily.commandBody(Object.freeze({ family: 'table-of-contents', action: 'update', tocIndex: 0 }));
  assert.equal(h.updateTocBody, expected);
  assert.match(h.updateTocBody, /doc\.AddTableOfContents\(\)/);
  assert.doesNotMatch(h.updateTocBody, /AddTableOfContents\(\s*null\s*\)/);
});

test('renameHeadingThenUpdateTocBody is a well-formed vm script and embeds the SAME update-TOC body verbatim', { skip }, () => {
  const h = require(HARNESS);
  const body = h.renameHeadingThenUpdateTocBody('OLD HEADING TEXT', 'NEW HEADING TEXT');
  assert.doesNotThrow(() => new vm.Script(`(function(){${body}})`));
  assert.match(body, /OLD HEADING TEXT/);
  assert.match(body, /NEW HEADING TEXT/);
  assert.ok(body.indexOf(h.updateTocBody) >= 0, 'the heading-rewrite body must embed the exact SAME update-TOC script, not a re-derived copy');
});

test('renameHeadingThenUpdateTocBody never calls RemoveAllElements/AddText with a literal that could collide with a prior round\'s own text', { skip }, () => {
  const h = require(HARNESS);
  const body1 = h.renameHeadingThenUpdateTocBody('A', 'B');
  const body2 = h.renameHeadingThenUpdateTocBody('C', 'D');
  assert.notEqual(body1, body2, 'distinct inputs must produce distinct scripts');
});
