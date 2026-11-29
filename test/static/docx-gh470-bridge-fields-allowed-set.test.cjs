'use strict';

/**
 * GH #470 (Track Changes 3/10, card comment #ref, zero LIVE finding on the the production host rev8-candidate):
 * track-changes-accept.cjs's lower()/commandBody() sent the family's FULL `meta` object (including
 * the driver-only routing keys `family`/`bridgeRevisionSingleWrite`) as the Bridge call's own
 * `fields` -- the raw handler's own ALLOWED whitelist (build-rev8.py's WRITE_IMPL) does not know
 * those keys, so every accept/reject call refused "unsupported-property" before any mutation was
 * attempted. Fixed by filtering to a named Bridge-fields subset (bridgeFieldsOf()).
 *
 * This test reads the ALLOWED set from the GENERATED bridge-block.js SOURCE TEXT itself -- never
 * a hand-copied constant -- so a future change to build-rev8.py's own WRITE_IMPL automatically
 * re-checks this file's own BRIDGE_FIELDS against it, rather than two lists quietly drifting
 * apart (the exact defect class this card has already hit twice: inventory.cjs's stale
 * internalGate whitelist, ds-bridge.cjs's stale wrapper key-forwarding).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { lower } = require('../../src/adapters/docx/families/track-changes-accept.cjs');

const BRIDGE_BLOCK = fs.readFileSync(
  path.join(__dirname, '..', '..', 'documentserver-patches', '9.3.5.0', 'euro-office-bridge-word-v1', 'rev8-candidate', 'bridge-block.js'),
  'utf8',
);

/** the ALLOWED array literal, read from the generated source itself, never hand-copied. */
function allowedKeysFromSource() {
  const m = /var ALLOWED = \[([^\]]*)\]/.exec(BRIDGE_BLOCK);
  assert.ok(m, 'ALLOWED array literal not found in bridge-block.js -- source shape changed');
  return m[1].split(',').map(s => s.trim().replace(/^"|"$/g, ''));
}

/** the exact keys lower()'s own callCommand body embeds as the Bridge `fields` JSON -- read back
 * from the GENERATED script text, not from calling bridgeFieldsOf() directly (that would only
 * prove the helper is correct, not that lower() actually uses it end to end). */
function sentKeysFromLowerOutput(op, target) {
  const { body } = lower(op, target);
  const m = /const m = (\{[^}]*\});/.exec(body);
  assert.ok(m, 'the embedded `const m = {...}` literal was not found in the generated command body');
  const obj = JSON.parse(m[1]);
  return Object.keys(obj);
}

const ROW = { type: 'insertion', author: 'ReviewerA', value: ' tracked-added', date: '2026-01-01', reviewedElement: 'p1' };
const target = { kind: 'tracked_change_accept', identifier: 'any-id', row: ROW };
const op = { intent: 'accept_change', selector: { identifier: 'any-id' } };

test('every key lower() actually sends is in the ALLOWED set read from the real bridge-block.js source', () => {
  const allowed = allowedKeysFromSource();
  const sent = sentKeysFromLowerOutput(op, target);
  for (const k of sent) assert.ok(allowed.includes(k), `lower() sends '${k}', not in the Bridge's own ALLOWED set: ${JSON.stringify(allowed)}`);
});

test('every Bridge field this row needs is actually present -- the filter does not drop something it should keep', () => {
  const sent = sentKeysFromLowerOutput(op, target);
  for (const k of ['action', 'author', 'type', 'value', 'date']) assert.ok(sent.includes(k), k);
});

// GH #470 v12 (card comment #ref, zero LIVE finding on the the production host rev8-candidate): with
// reviewedElement included, the Bridge's own findMatches() refused target-not-found on both
// ACCEPT rounds -- a raw probe on the SAME fixture, reviewedElement omitted, returned ok:true.
// track-changes-accept.cjs's BRIDGE_FIELDS no longer forwards it (lower()'s own comment has the
// full reasoning); this is NOT a regression of the v11 fix above -- v11 proved every field the
// family's own meta carries THEN stays inside ALLOWED, this proves one specific field is no
// longer sent at all. meta.reviewedElement itself is still SET (kept for diagnostics), so this
// also proves the filter, not just the input, changed.
test('v12: reviewedElement is no longer sent to the Bridge, even though meta still carries it', () => {
  const { meta, body } = (() => {
    const fam = require('../../src/adapters/docx/families/track-changes-accept.cjs');
    return fam.lower(op, target);
  })();
  assert.equal(meta.reviewedElement, 'p1', 'meta itself keeps the field (diagnostics/receipt evidence)');
  const m = /const m = (\{[^}]*\});/.exec(body);
  const sent = Object.keys(JSON.parse(m[1]));
  assert.equal(sent.includes('reviewedElement'), false, 'reviewedElement must not reach the Bridge call');
});

test('RED CONTROL: the two driver-routing keys this bug used to leak are never sent to the Bridge', () => {
  const sent = sentKeysFromLowerOutput(op, target);
  assert.equal(sent.includes('family'), false, 'the old bug: meta.family leaked into the Bridge call');
  assert.equal(sent.includes('bridgeRevisionSingleWrite'), false, 'the old bug: meta.bridgeRevisionSingleWrite leaked into the Bridge call');
});

test('RED CONTROL: reproduces the ORIGINAL bug -- the family\'s full meta object (unfiltered) is NOT a subset of ALLOWED', () => {
  const allowed = allowedKeysFromSource();
  const fullMeta = { family: 'track-changes-accept', action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'x', date: '2026-01-01', reviewedElement: 'p1', bridgeRevisionSingleWrite: true };
  const leaked = Object.keys(fullMeta).filter(k => !allowed.includes(k));
  assert.deepEqual(leaked.sort(), ['bridgeRevisionSingleWrite', 'family'], 'the unfiltered meta the LIVE run actually sent carried exactly these two disallowed keys');
});
