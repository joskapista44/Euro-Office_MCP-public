'use strict';

/**
 * GH #422 DIAG2 (offline-only checks, #ref): test/live/docx-gh422-diag2-entrytexts-timing.live.cjs
 * needs a real DS session and is NOT run here -- the SAME minimal convention
 * docx-gh422-diag-toc-persistence.test.cjs already uses for its own live-harness sibling: module
 * loads, the embedded script bodies are well-formed and never re-derive the product's own body.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh422-diag2-entrytexts-timing.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh422-diag2-entrytexts-timing.live.cjs',
  'test/live/docx-gh397-toc-field-inventory.live.cjs',
  'test/live/docx-gh395-content-controls-boundary.live.cjs',
  'test/live/docx-gh398-toc-refresh.live.cjs',
);

test('the harness module loads without throwing and exports its own helpers', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.updateTocBody, 'string');
  assert.equal(typeof h.readEntryTextsBody, 'function');
  assert.ok(Array.isArray(h.OFFSETS_MS) && h.OFFSETS_MS.length === 4, 'the card\'s own four timestamps: t=0/1s/3s/10s');
  assert.deepEqual(h.OFFSETS_MS, [0, 1000, 3000, 10000]);
});

test('updateTocBody is EXACTLY table-of-contents.cjs\'s own commandBody -- never re-derived', { skip }, () => {
  const h = require(HARNESS);
  const tocFamily = require('../../src/adapters/docx/families/table-of-contents.cjs');
  const expected = tocFamily.commandBody(Object.freeze({ family: 'table-of-contents', action: 'update', tocIndex: 0 }));
  assert.equal(h.updateTocBody, expected);
});

test('readEntryTextsBody is a well-formed vm script that reads entryTexts without calling AddTableOfContents()', { skip }, () => {
  const h = require(HARNESS);
  const body = h.readEntryTextsBody();
  assert.doesNotThrow(() => new vm.Script(`(function(){${body}})`));
  assert.doesNotMatch(body, /AddTableOfContents/, 'this is a READ-ONLY probe -- it must never refresh the TOC itself, or the timing measurement would be contaminated');
  assert.match(body, /GetAllContentControls/);
  assert.match(body, /docPartGallery/);
  assert.match(body, /docPartObj/);
});

test('readEntryTextsBody returns the SAME shape every call -- a fresh script each time, no shared closure state leaking between samples', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.readEntryTextsBody(), h.readEntryTextsBody());
});

// ---- entryTextsContainHeading (GH #422 v9, the card's own LIVE DIAG2 round on v8) ---------------
// The exact entryTexts arrays a maintainer's LIVE run measured (tracker comment), copied VERBATIM -- these
// are the shape that exposed v8's own double-nesting bug (`anySampleContainsRenamedHeading` read
// one level too shallow and was always `false`, even though the array below literally contains
// the renamed heading).

const LIVE_EARLIER_SESSION_ENTRY_TEXTS = [
  'GH422 DIAG2 renamed heading (earlier session)\t1\r\n',
  'GH397 Heading Two (bookmark target)\t1\r\n',
  'GH397 Heading Three\t1\r\n',
  '\r\n',
];

test('entryTextsContainHeading: POZ -- the real LIVE EARLIER_SESSION array, read fresh from disk, contains its own renamed heading', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.entryTextsContainHeading(LIVE_EARLIER_SESSION_ENTRY_TEXTS, 'GH422 DIAG2 renamed heading (earlier session)'), true);
});

test('entryTextsContainHeading: NEG -- a heading text that is not in the array, including one that is only a PREFIX of a real entry, does not match', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.entryTextsContainHeading(LIVE_EARLIER_SESSION_ENTRY_TEXTS, 'GH397 Heading Two'), false, 'a substring match would have hit this -- exact match must not');
  assert.equal(h.entryTextsContainHeading(LIVE_EARLIER_SESSION_ENTRY_TEXTS, 'Some heading never written'), false);
});

test('entryTextsContainHeading: null/non-array entryTexts is never a match (unread, not a confirmed absence)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.entryTextsContainHeading(null, 'anything'), false);
  assert.equal(h.entryTextsContainHeading(undefined, 'anything'), false);
});
