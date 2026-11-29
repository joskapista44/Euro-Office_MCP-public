'use strict';

/**
 * GH #422 v17 -> v18 (the review decision's own LIVE finding, CORRECTED by the review's own
 * follow-up review of the v17 patch): a large-document footnote-reference paragraph whose
 * heavy-path ToJSON throws, on a rewrite round, reported `formatting:changed@...` for TWO
 * independent reasons -- `inline`/`inlineUnreadable` (v17's own target) AND, separately,
 * `fields`/`fieldsUnreadable` (fieldSummaryOf shares the identical e.ToJSON(false,false) call on
 * the SAME element, and fails the SAME way; v17 did not cover it). v17's fix (delete only the
 * MARKER, per side, in atoms()) was also structurally insufficient on its own: a substantive
 * value present on one side next to the honest post-failure value (null, for fields) on the
 * other is still a JSON structural difference regardless of whether the marker survives.
 *
 * v18: atoms() keeps BOTH the value and the marker (no per-side deletion at all); a NEW,
 * pairwise step inside preservationDiffs() itself -- which has both sides' atoms available at
 * once, unlike atoms() -- deletes `inline`+`inlineUnreadable` (or `fields`+`fieldsUnreadable`)
 * from BOTH sides whenever EITHER side's marker fired, and reports each exclusion on
 * `out.unmeasured` (e.g. "formatting@388:fields") so a passing preserve-check is never silent
 * about what it did not actually compare. These are pure-logic cases: no DS session, no fixture,
 * calling the exported function directly against hand-built facets -- the SAME pattern
 * `gh271-preservation-diffs-except-inline.test.cjs` already uses for a different exception on
 * the same comparator.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/gh271-final-docx-readwrite-acceptance.live.cjs';
const skip = needsPrivate('test/live/gh271-final-docx-readwrite-acceptance.live.cjs');

const unit = (text, extra = {}) => ({ text, format: {}, runs: [], inline: [], fields: [], ...extra });
const facets = units => ({ read_formatting: { units } });

test('the harness module loads cleanly and exports preservationDiffs', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(typeof h.preservationDiffs, 'function');
});

test('inlineUnreadable: present on the post side ONLY, inline value otherwise IDENTICAL, produces no diff -- reported as unmeasured, not silently passed', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'] })]);
  const post = facets([unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: "TOJSON:Cannot read properties of null (reading 'Id')" })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 0);
  assert.deepEqual(out.unmeasured, ['formatting@0:inline']);
});

test('inlineUnreadable: present on the PRE side only (the reverse direction) is likewise not a diff, likewise reported', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: 'TOJSON:boom' })]);
  const post = facets([unit('Footnote para', { inline: ['footnoteRef'] })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 0);
  assert.deepEqual(out.unmeasured, ['formatting@0:inline']);
});

test('fieldsUnreadable: the SAME exclusion, on the fields diagnostic rather than inline -- the ACTUAL gh271 regression shape (fields: [] -> null, fieldsUnreadable appearing)', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Field para', { fields: [{ kind: 'simple' }] })]);
  const post = facets([unit('Field para', { fields: null, fieldsUnreadable: 'TOJSON:boom' })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 0, 'fields: [...] -> null alone, with fieldsUnreadable, must not be reported as a content change');
  assert.deepEqual(out.unmeasured, ['formatting@0:fields']);
});

test('BOTH inline AND fields unreadable on the SAME atom, in the SAME round -- the exact zero-reported shape (U-K3 #ref): both exclusions apply, both are named, no diff', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'], fields: [] })]);
  const post = facets([unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: "TOJSON:Cannot read properties of null (reading 'Id')", fields: null, fieldsUnreadable: "TOJSON:Cannot read properties of null (reading 'Id')" })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 0);
  assert.deepEqual(out.unmeasured.slice().sort(), ['formatting@0:fields', 'formatting@0:inline']);
});

test('a change to `inline` that happens to COINCIDE with inlineUnreadable firing is NOT caught -- deliberate (zero\'s own correction, #ref): when the marker fires, the field is excluded entirely, not value-compared; a false "no diff" here is the accepted cost of never false-reporting a mere serialization hiccup as corruption', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'] })]);
  const post = facets([unit('Footnote para', { inline: ['UNREAD'], inlineUnreadable: "TOJSON:Cannot read properties of null (reading 'Id')" })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 0);
  assert.deepEqual(out.unmeasured, ['formatting@0:inline']);
});

test('NEG (proves the exclusion is not vacuous): a genuine `inline` change where NEITHER side is unreadable is still caught -- only a MARKER on either side triggers the exclusion', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'] })]);
  const post = facets([unit('Footnote para', { inline: ['bold'] })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 1, 'a genuine inline change with no marker on either side must still surface');
  assert.deepEqual(out.unmeasured, []);
});

test('NEG: a genuine `fields` change where NEITHER side is unreadable is still caught -- only a MARKER on either side triggers the exclusion', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Field para', { fields: [{ kind: 'simple', instr: 'DATE' }] })]);
  const post = facets([unit('Field para', { fields: [{ kind: 'simple', instr: 'PAGE' }] })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 1);
  assert.deepEqual(out.unmeasured, []);
});

test('NEG: a DIFFERENT, unrelated field change (bold) on the SAME atom still surfaces even though inlineUnreadable differs too -- the exclusion removes only inline/fields, not the whole atom', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'], format: { bold: false } })]);
  const post = facets([unit('Footnote para', { inline: ['footnoteRef'], format: { bold: true }, inlineUnreadable: 'TOJSON:boom' })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 1);
  assert.match(out[0], /^formatting:changed@/);
});

test('inlineUnreadable: a DIFFERENT paragraph is unaffected -- the exclusion is per-pair, not global', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([
    unit('Footnote para', { inline: ['footnoteRef'] }),
    unit('Other para', { inline: [] }),
  ]);
  const post = facets([
    unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: 'TOJSON:boom' }),
    unit('Other para', { inline: ['bold'] }),
  ]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 1, 'only the paragraph with a REAL inline change is reported');
  assert.match(out[0], /^formatting:changed@1:/, 'index 1 is the second atom ("Other para"), not the first ("Footnote para")');
  assert.deepEqual(out.unmeasured, ['formatting@0:inline'], 'the first atom\'s exclusion is still reported even though it produced no diff');
});

test('inlineUnreadable: identical on both sides (same stage/detail string) still produces no diff, and is still named as unmeasured (both sides agreeing does not make it measured)', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: 'TOJSON:boom' })]);
  const post = facets([unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: 'TOJSON:boom' })]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 0);
  assert.deepEqual(out.unmeasured, ['formatting@0:inline']);
});

test('mismatched atom counts (x.length !== y.length) on the formatting facet: the pairwise exclusion is skipped (out of scope), the plain v17-era behaviour applies -- an inlineUnreadable-only difference here is NOT excluded and still surfaces', { skip }, () => {
  const h = require(HARNESS);
  const pre = facets([unit('Footnote para', { inline: ['footnoteRef'] })]);
  const post = facets([
    unit('Footnote para', { inline: ['footnoteRef'], inlineUnreadable: 'TOJSON:boom' }),
    unit('Extra para', { inline: [] }),
  ]);
  const out = h.preservationDiffs(pre, post, [], []);
  assert.equal(out.length, 1, 'a genuine count mismatch is still reported -- this scope boundary is intentional, not silently absorbed');
  assert.deepEqual(out.unmeasured, []);
});
