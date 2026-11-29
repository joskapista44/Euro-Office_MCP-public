'use strict';

/**
 * GH #469 harness fix (internal tracker, comment #ref): offline-only checks on
 * test/live/docx-gh469-tracked-changes-list-product.live.cjs's own key-settle wiring. The file
 * itself needs a real DS session and is NOT run here -- this verifies the SOURCE-LEVEL ordering
 * (preSetupKey captured before SETUP opens, settle happens after SETUP lands, the sha0/key0
 * baseline is taken only after the settle), via `.toString()` on the real exported `runOne`, the
 * SAME convention GH #422's own offline test uses for its harness's exported functions.
 *
 * Root cause this fix addresses (a maintainer's #ref LIVE finding, ROUND_OFF, 2 of 10+ runs): the
 * harness took its sha0/key0 baseline immediately after SETUP's own canSave()===false, with no
 * key-settle -- a late-landing SETUP save then landed BETWEEN the two baseline reads, reporting a
 * false stored_unchanged/key_unchanged FAIL. GH #479's own `settleDocumentKey` (exported from
 * docx-gh479-u1-pending-revision-rewrite-product.live.cjs) is reused verbatim here, not
 * reimplemented -- per the kiosztás's own instruction.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh469-tracked-changes-list-product.live.cjs';
const HARNESS_ABS = path.join(__dirname, '..', 'live', 'docx-gh469-tracked-changes-list-product.live.cjs');
const skip = needsPrivate(
  'test/live/docx-gh469-tracked-changes-list-product.live.cjs',
  'test/live/docx-gh479-u1-pending-revision-rewrite-product.live.cjs',
);

test('the harness reuses GH #479 U1\'s settleDocumentKey verbatim -- no local reimplementation of the settle loop or its timeout error', { skip }, () => {
  const src = fs.readFileSync(HARNESS_ABS, 'utf8');
  assert.match(src, /require\('\.\/docx-gh479-u1-pending-revision-rewrite-product\.live\.cjs'\)/);
  assert.doesNotMatch(src, /async function settleDocumentKey/);
  assert.doesNotMatch(src, /class SettleTimeoutError/);
});

test('runOne captures preSetupKey BEFORE the SETUP session opens, settles the key only AFTER SETUP lands, and takes the sha0/key0 baseline only after the settle -- never right after canSave()===false', { skip }, () => {
  const h = require(HARNESS);
  const body = h.runOne.toString();
  const iPreSetupKey = body.indexOf('preSetupKey = await documentKeyDigest');
  const iSetupOpen = body.indexOf('sd.open(');
  const iSettleCall = body.indexOf('settleDocumentKey(c, d, fileId, preSetupKey)');
  const iSha0 = body.indexOf('sha0 = await d.sha256(p)');
  const iKey0 = body.indexOf('key0 = settle.key');
  assert.ok(iPreSetupKey !== -1, 'preSetupKey capture not found');
  assert.ok(iSetupOpen !== -1, 'SETUP open not found');
  assert.ok(iSettleCall !== -1, 'settleDocumentKey call not found');
  assert.ok(iSha0 !== -1, 'sha0 baseline not found');
  assert.ok(iKey0 !== -1, 'key0 assignment from settle.key not found');
  assert.ok(iPreSetupKey < iSetupOpen, 'preSetupKey must be read before the SETUP session opens');
  assert.ok(iSettleCall > iSetupOpen, 'the settle call must come after SETUP opens/lands');
  assert.ok(iSha0 > iSettleCall, 'the sha0 baseline must be taken only after the key has settled');
  assert.ok(iKey0 > iSettleCall, 'key0 must come from the settle result, not a fresh pre-settle digest');
});

test('a never-settling key throws (fail-closed, the same idiom as the existing "SETUP did not land" check), not silently swallowed into a false NO_MUTATION reading', { skip }, () => {
  const h = require(HARNESS);
  const body = h.runOne.toString();
  assert.match(body, /if \(!settle\.ok\) throw new Error\(`SETUP key never settled/);
});

test('NO_MUTATION carries the settle evidence (ms, polls, key, preSetupKey), as the kiosztás asked', { skip }, () => {
  const h = require(HARNESS);
  const body = h.runOne.toString();
  assert.match(body, /setupSettle: \{ ms: settle\.ms, polls: settle\.polls, key: settle\.key, preSetupKey: settle\.preSetupKey \}/);
});
