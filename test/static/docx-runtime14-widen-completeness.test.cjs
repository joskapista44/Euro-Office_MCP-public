'use strict';

/**
 *  (the production host LIVE finding): the word /14 Bridge candidate is built ON TOP
 * of /13 (every /13 capability is present on /14 too, by construction), yet THREE capability
 * runtime lists stayed /13-only when /14 was introduced (DOCX_GH453_B_LINE_GROUPMARKER_WRITE_
 * RUNTIME_ENTRIES, DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_ENTRIES,
 * DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_ENTRIES) -- a REGRESSION (a /13-proven
 * capability stopped being reachable the moment a runtime reported /14 instead of /13), not a
 * new hard-gate. the request: a test that names this invariant GENERICALLY, so the SAME
 * class of miss at the next widening (/15) fails loudly here first, not on a LIVE round.
 *
 * The invariant: for EVERY exported `DOCX_*_RUNTIME_ENTRIES` array that contains DOCX_RUNTIME_13
 * (by reference -- these are frozen singleton objects, runtime-identity.cjs's own identity), the
 * SAME array must also contain DOCX_RUNTIME_14. A list that never reached /13 at all (introduced
 * at /14 only, like DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES) is correctly exempt --
 * "introduced at this runtime only" is a real, SEPARATE design (the public API has no setter at
 * any earlier runtime either), not the regression class this test guards.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const RI = require('../../src/core/runtime-identity.cjs');

function entriesKeys() {
  return Object.keys(RI).filter(k => /_RUNTIME_ENTRIES$/.test(k));
}

/** the invariant itself, pure: a list containing `must` must also contain `then` -- returns the
 * list of OFFENDING keys (empty when the invariant holds), never throws on an unusual shape. */
function widenCompleteness(obj, keys, must, then) {
  const offenders = [];
  for (const k of keys) {
    const list = obj[k];
    if (!Array.isArray(list)) continue;
    if (list.includes(must) && !list.includes(then)) offenders.push(k);
  }
  return offenders;
}

test('every DOCX_*_RUNTIME_ENTRIES list containing DOCX_RUNTIME_13 also contains DOCX_RUNTIME_14 (the three regressed lists are fixed)', () => {
  const keys = entriesKeys();
  assert.ok(keys.length > 10, `sanity floor: expected many *_RUNTIME_ENTRIES exports, got ${keys.length}`);
  const offenders = widenCompleteness(RI, keys, RI.DOCX_RUNTIME_13, RI.DOCX_RUNTIME_14);
  assert.deepEqual(offenders, [], `list(s) containing /13 but not /14: ${offenders.join(', ')}`);

  // the three NAMED regressed lists are specifically confirmed fixed, not just swept up by the generic check
  for (const k of ['DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_ENTRIES', 'DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_ENTRIES', 'DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_ENTRIES']) {
    assert.ok(RI[k].includes(RI.DOCX_RUNTIME_13), `${k} must still include /13`);
    assert.ok(RI[k].includes(RI.DOCX_RUNTIME_14), `${k} must now include /14`);
  }
});

test('POSITIVE: an /11-only list that never reached /13 (DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_ENTRIES) is unaffected by the invariant -- it DOES include both /13 and /14 for its own, separate reason (carried forward each revision)', () => {
  const list = RI.DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_ENTRIES;
  assert.ok(list.includes(RI.DOCX_RUNTIME_13) && list.includes(RI.DOCX_RUNTIME_14));
});

test('POSITIVE: an introduced-at-/14-only list (DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES) is exempt from this invariant -- it never contained /13, so there is nothing to widen', () => {
  const list = RI.DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES;
  assert.equal(list.includes(RI.DOCX_RUNTIME_13), false);
  assert.ok(list.includes(RI.DOCX_RUNTIME_14));
  assert.deepEqual(widenCompleteness(RI, ['DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_ENTRIES'], RI.DOCX_RUNTIME_13, RI.DOCX_RUNTIME_14), []);
});

test('RED CONTROL: widenCompleteness() names a list that contains /13 but not /14 -- proving the check itself can fail, not just always pass', () => {
  const fake = { AAA_RUNTIME_ENTRIES: [RI.DOCX_RUNTIME_13], BBB_RUNTIME_ENTRIES: [RI.DOCX_RUNTIME_13, RI.DOCX_RUNTIME_14] };
  assert.deepEqual(widenCompleteness(fake, ['AAA_RUNTIME_ENTRIES', 'BBB_RUNTIME_ENTRIES'], RI.DOCX_RUNTIME_13, RI.DOCX_RUNTIME_14), ['AAA_RUNTIME_ENTRIES']);
});

test('NEG: a non-array value under a matching key name is skipped, never thrown on', () => {
  const fake = { ZZZ_RUNTIME_ENTRIES: 'not-an-array' };
  assert.deepEqual(widenCompleteness(fake, ['ZZZ_RUNTIME_ENTRIES'], RI.DOCX_RUNTIME_13, RI.DOCX_RUNTIME_14), []);
});
