'use strict';

/**
 * GH #422 v14 (the review decision's own LIVE finding on insert_section_break/remove_section_break,
 * a real run: formatting@21, inline [] => ['nextPage'] on the anchor): preservationDiffs() gains a
 * narrowed `exceptInline` exception -- NOT a full-atom exclusion like `touched`. It strips exactly
 * the named marker from the named anchor's own `inline` array (in BOTH pre and post) before
 * comparing, so that one intended side effect (the section-break round's own sectPr marker on its
 * anchor paragraph) is not a preservation violation, while every OTHER field of that same atom --
 * and every other atom entirely -- stays fully checked. These are pure-logic cases: no DS session,
 * no fixture, calling the exported function directly against hand-built facets.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/gh271-final-docx-readwrite-acceptance.live.cjs';
const skip = needsPrivate('test/live/gh271-final-docx-readwrite-acceptance.live.cjs');

const unit = (text, inline) => ({ text, format: {}, runs: [], inline });
const facets = units => ({ read_formatting: { units } });

test('the harness module loads cleanly and exports preservationDiffs', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.preservationDiffs, 'function');
});

test('exceptInline: a marker ADDED on the exact anchor (pre: [], post: ["nextPage"]) produces no diff -- the exact insert_section_break shape', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Anchor', [])]);
  const post = facets([unit('Anchor', ['nextPage'])]);
  const out = h.preservationDiffs(pre, post, [], [], [], [{ facet: 'formatting', text: 'Anchor', marker: 'nextPage' }]);
  assert.deepEqual(out, []);
});

test('exceptInline: a marker REMOVED on the exact anchor (pre: ["nextPage"], post: []) also produces no diff -- the exact remove_section_break shape', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Anchor', ['nextPage'])]);
  const post = facets([unit('Anchor', [])]);
  const out = h.preservationDiffs(pre, post, [], [], [], [{ facet: 'formatting', text: 'Anchor', marker: 'nextPage' }]);
  assert.deepEqual(out, []);
});

test('exceptInline: WITHOUT the exception, the exact same marker change IS reported (proves the exception is doing real work, not vacuous)', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Anchor', [])]);
  const post = facets([unit('Anchor', ['nextPage'])]);
  const out = h.preservationDiffs(pre, post, [], [], [], []);
  assert.equal(out.length, 1);
  assert.match(out[0], /^formatting:changed@/);
});

test('exceptInline: a DIFFERENT, unrelated field change on the SAME anchor atom still surfaces -- the exception strips only the named marker, not the whole atom', { skip }, () => {
  const h = require(HARNESS);
  const pre = { read_formatting: { units: [{ text: 'Anchor', format: { bold: false }, runs: [], inline: [] }] } };
  const post = { read_formatting: { units: [{ text: 'Anchor', format: { bold: true }, runs: [], inline: ['nextPage'] }] } };
  const out = h.preservationDiffs(pre, post, [], [], [], [{ facet: 'formatting', text: 'Anchor', marker: 'nextPage' }]);
  assert.equal(out.length, 1, 'the bold change must still be caught even though the marker itself is excepted');
  assert.match(out[0], /^formatting:changed@/);
});

test('exceptInline: a DIFFERENT paragraph gaining the SAME marker string is NOT excepted -- the exception is keyed on the exact anchor text, never the marker alone', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Other paragraph', [])]);
  const post = facets([unit('Other paragraph', ['nextPage'])]);
  const out = h.preservationDiffs(pre, post, [], [], [], [{ facet: 'formatting', text: 'Anchor', marker: 'nextPage' }]);
  assert.equal(out.length, 1);
});

test('exceptInline: a DIFFERENT facet name is NOT affected by a same-text, same-marker exception scoped to "formatting"', { skip }, () => {
  const h = require(HARNESS);
  const pre = { read_tables: { tables: [] }, read_formatting: { units: [] } };
  const post = { read_tables: { tables: [{ rows: [['Anchor nextPage']] }] }, read_formatting: { units: [] } };
  const out = h.preservationDiffs(pre, post, [], [], [], [{ facet: 'formatting', text: 'Anchor', marker: 'nextPage' }]);
  assert.equal(out.length, 1);
  assert.match(out[0], /^tables:changed@/);
});

test('exceptInline: an empty array (the default for every OTHER round) changes nothing -- the existing preservationDiffs behaviour is unchanged when no exception is configured', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Anchor', ['nextPage'])]);
  const post = facets([unit('Anchor', ['nextPage'])]);
  assert.deepEqual(h.preservationDiffs(pre, post, [], [], [], []), []);
  assert.deepEqual(h.preservationDiffs(pre, post, [], []), []);
});
