'use strict';

/**
 * GH #470 v12 (card comment #ref, zero LIVE finding on the the production host rev8-candidate; decision
 * proposal condition (b)): with reviewedElement dropped from the Bridge call (see
 * track-changes-accept.cjs's BRIDGE_FIELDS), the Bridge's own matcher narrows to
 * author+type+value+(date), which can find more than one candidate for a quartet that collided
 * (see the sibling test file's own invariant proof: today this cannot happen via the real #469
 * resolver, but this test is about the BRIDGE's behaviour if it ever did). This reads the
 * ACTUAL build-rev8.py-generated findMatches() from the real bridge-block.js source text --
 * never a hand-copied snippet -- and proves it REFUSES target-ambiguous on >1 candidate rather
 * than silently accepting the first (the exact property a maintainer's condition (b) asked to have
 * quoted from source, with position).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const BRIDGE_BLOCK_PATH = path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1', 'rev8-candidate', 'bridge-block.js');
const BRIDGE_BLOCK = fs.readFileSync(BRIDGE_BLOCK_PATH, 'utf8');

/** the findMatches() function body, read from the generated source -- quoted, never retyped. */
function findMatchesSource() {
  const idx = BRIDGE_BLOCK.indexOf('function findMatches(report)');
  assert.ok(idx >= 0, 'findMatches(report) not found in bridge-block.js -- source shape changed');
  const end = BRIDGE_BLOCK.indexOf('var sanitized;', idx);
  assert.ok(end > idx, 'findMatches(report) body end marker not found');
  return { text: BRIDGE_BLOCK.slice(idx, end), startOffset: idx };
}

test('source quote: findMatches() narrows by author(key)+type+value, then OPTIONALLY date/reviewedElement', () => {
  const { text } = findMatchesSource();
  assert.match(text, /list\[i\]\.Type === args\.type/, 'type is an unconditional filter');
  assert.match(text, /list\[i\]\.Value === args\.value/, 'value is an unconditional filter');
  assert.match(text, /args\.date !== undefined && args\.date !== null.*String\(list\[i\]\.Date\) === String\(args\.date\)/s, 'date narrows ONLY when given');
  assert.match(text, /args\.reviewedElement !== undefined && args\.reviewedElement !== null.*String\(list\[i\]\.ReviewedElement\) === String\(args\.reviewedElement\)/s, 'reviewedElement narrows ONLY when given -- omitting it WIDENS to any value on that field');
});

test('source quote + position: the caller of findMatches() refuses target-ambiguous on >1, never accepts the first', () => {
  const idx = BRIDGE_BLOCK.indexOf('if (found.indices.length > 1) return { ok: false, reason: "target-ambiguous"');
  assert.ok(idx >= 0, 'the >1 -> target-ambiguous refusal was not found verbatim in bridge-block.js');
  // the 0-match refusal must come first in the source, and be a DISTINCT branch -- not the same
  // check inverted, which would conflate "nothing found" with "too much found".
  const zeroIdx = BRIDGE_BLOCK.indexOf('if (found.indices.length === 0) return { ok: false, reason: "target-not-found"');
  assert.ok(zeroIdx >= 0 && zeroIdx < idx, 'the 0-match and >1-match refusals must be two distinct, ordered branches');
  // between the two refusals, the source must not resolve a target yet (no `hits[0]`/`oChange`
  // assignment before the >1 check has run) -- i.e. the ambiguity check is NOT bypassable by an
  // early "take the first candidate" branch.
  const between = BRIDGE_BLOCK.slice(zeroIdx, idx);
  assert.equal(/hits\s*=/.test(between), false, 'no candidate selection must happen before the >1 refusal');
});

test('RED CONTROL: an "accept the first match" shape is NOT what the real source contains', () => {
  const { text } = findMatchesSource();
  // the defect this test guards against: a matcher that silently narrows to indices[0] without
  // first checking indices.length > 1. If the source had read e.g. `return { indices: [step[0]]
  // }` or omitted the length>1 branch entirely, this assertion (and the one above) would fail --
  // proving the test can actually discriminate, not just pattern-match something always true.
  assert.doesNotMatch(text, /indices:\s*\[\s*step\[0\]\s*\]/, 'a first-match-only shape would defeat the ambiguity refusal');
  const afterFindMatches = BRIDGE_BLOCK.slice(BRIDGE_BLOCK.indexOf('var found = findMatches(sanitized);'));
  const ambiguousCheckIdx = afterFindMatches.indexOf('target-ambiguous');
  const notFoundCheckIdx = afterFindMatches.indexOf('target-not-found');
  assert.ok(ambiguousCheckIdx >= 0 && notFoundCheckIdx >= 0 && notFoundCheckIdx < ambiguousCheckIdx,
    'both refusal branches must exist, 0-match checked before >1-match, in the caller of findMatches()');
});
