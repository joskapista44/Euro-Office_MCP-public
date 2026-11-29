'use strict';

/**
 * GH #483 U4 (part 2): `noProof` in a format_text `format` object is ALWAYS refused, named, BEFORE
 * any engine call -- the document server's own converter drops every existing `w:noProof` mark on
 * every save (U2c LIVE #ref + the x2t-only round-trip #ref), independent of what this write
 * does, so a write attempt here would never be a genuine, lasting primitive.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeWanted, plan } = require('../../src/adapters/docx/families/formatting.cjs');

test('normalizeWanted: noProof alone is refused with the specific named reason, not a generic "unknown format properties"', () => {
  const r = normalizeWanted({ noProof: true });
  assert.equal(r.ok, false);
  assert.match(r.detail, /^noproof-not-preserved-by-engine:/);
});

test('normalizeWanted: noProof:false is refused the SAME way -- the value never matters, only the field\'s presence', () => {
  const r = normalizeWanted({ noProof: false });
  assert.equal(r.ok, false);
  assert.match(r.detail, /^noproof-not-preserved-by-engine:/);
});

test('normalizeWanted: noProof combined with an otherwise-valid field refuses the WHOLE object -- never a partial apply of the other field', () => {
  const r = normalizeWanted({ bold: true, noProof: true });
  assert.equal(r.ok, false);
  assert.match(r.detail, /^noproof-not-preserved-by-engine:/);
});

test('REGRESSION GUARD: a format object with no noProof field is unaffected by this check', () => {
  const r = normalizeWanted({ bold: true, italic: false });
  assert.equal(r.ok, true);
  assert.deepEqual(r.wanted, { bold: true, italic: false });
});

test('plan: a format_text step requesting noProof propagates the SAME named refusal through to the step-level result', () => {
  const r = plan({ selector: { text: 'target run' }, format: { noProof: true } }, 3);
  assert.equal(r.ok, false);
  assert.match(r.detail, /^step 3: noproof-not-preserved-by-engine:/);
});
