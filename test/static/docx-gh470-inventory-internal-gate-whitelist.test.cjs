'use strict';

/**
 * GH #470 (Track Changes 3/10, card comment #ref, zero LIVE finding, found by CODE READING
 * after the v9 receipt diagnostic made the symptom visible): inventory.cjs's own internalGateOf()
 * re-copies the driver's internalGate object onto a NARROWER whitelist before it ever reaches a
 * family as primary.internalGate -- and that whitelist was never widened past hyperlinkRemoveBridge,
 * so revisionAcceptBridge (and documentProtectionBridge, listScopeBridge, sectionVariant) were
 * ALWAYS undefined on primary.internalGate, on every runtime, regardless of what the driver's own
 * internalGateOf (docx-driver.cjs) correctly reported. The family's own runtime check
 * (track-changes-accept.cjs) could therefore never pass, on /8 or anywhere else.
 *
 * a maintainer's own diagnosis of why this stayed hidden: every existing offline test (including this
 * card's own docx-gh470-track-changes-accept-family.test.cjs and docx-gh470-track-changes-gate-
 * exemption.test.cjs) feeds classify() a HAND-BUILT primary.internalGate object directly --
 * bypassing inventory.cjs's real copy step entirely. This file instead drives the REAL pipeline:
 * the driver's own internalGateOf(runtimeId) -> wrapped as a payload.runtime object ->
 * inventory.cjs's normalizeInventory() -> the resulting primary.internalGate -> classify(). Those
 * other tests remain correct and useful for what they DO cover (classify()'s own logic); this
 * file covers the wiring between inventory.cjs and the driver that they structurally could not.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { internalGateOf: driverInternalGateOf } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { classify } = require('../../src/adapters/docx/families/track-changes-accept.cjs');

const WORD_8_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8';
const WORD_7_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/7';

/** the real pipeline: a driver-shaped payload, through normalizeInventory(), end to end. */
function primaryForRuntime(runtimeId) {
  const payload = { html: '<p>x</p>', runtime: { internalGate: driverInternalGateOf(runtimeId) } };
  const inv = normalizeInventory(payload);
  assert.ok(inv, 'normalizeInventory must not reject this minimal payload');
  return inv;
}

test('END TO END: word /8, through the driver and inventory.cjs, resolves revisionAcceptBridge true -- classify() reaches the family logic, not the runtime-not-proven refusal', () => {
  const primary = primaryForRuntime(WORD_8_ID);
  assert.equal(primary.internalGate.revisionAcceptBridge, true, 'this is exactly the field the LIVE run found always false');
  const state = classify(primary, { intent: 'accept_change', selector: { identifier: 'any-id' } });
  assert.notEqual(state.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
});

test('END TO END: word /7 resolves documentProtectionBridge true on primary.internalGate (not just on the driver\'s own, separate internalGateOf result)', () => {
  const primary = primaryForRuntime(WORD_7_ID);
  assert.equal(primary.internalGate.documentProtectionBridge, true);
  assert.equal(primary.internalGate.revisionAcceptBridge, false, 'word /7 does not carry the GH #470 capability -- that is /8 only, unaffected by this fix');
});

test('RED CONTROL: the OLD, narrower whitelist (runtime/numberingRemoveBridge/styleNextLinkBridge/hyperlinkRemoveBridge only) reproduces exactly the bug this fix closes', () => {
  // the pre-fix inventory.cjs internalGateOf(), reproduced verbatim as a LOCAL function (not
  // re-exported, not reachable from outside this test) -- proves the test CAN discriminate
  // between the old and new shape, not just that the new shape happens to look right.
  function oldNarrowGateOf(runtime) {
    const g = runtime && runtime.internalGate;
    if (!g || typeof g !== 'object') return null;
    return Object.freeze({ runtime: typeof g.runtime === 'string' ? g.runtime : null, numberingRemoveBridge: g.numberingRemoveBridge === true,
      styleNextLinkBridge: g.styleNextLinkBridge === true, hyperlinkRemoveBridge: g.hyperlinkRemoveBridge === true });
  }
  const oldGate = oldNarrowGateOf({ internalGate: driverInternalGateOf(WORD_8_ID) });
  assert.equal('revisionAcceptBridge' in oldGate, false, 'the old shape never carried this key at all');
  const fakePrimaryOld = { internalGate: oldGate };
  const stateOld = classify(fakePrimaryOld, { intent: 'accept_change', selector: { identifier: 'any-id' } });
  assert.equal(stateOld.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven', 'with the old whitelist, /8 refuses exactly like the LIVE run showed');
  // and the REAL (fixed) pipeline, same runtime, does not:
  const stateNew = classify(primaryForRuntime(WORD_8_ID), { intent: 'accept_change', selector: { identifier: 'any-id' } });
  assert.notEqual(stateNew.evidence.reason, 'docx-revision-accept-bridge-write-runtime-not-proven');
});

test('every retired/unknown runtime still resolves revisionAcceptBridge false through the real pipeline (fail-closed unaffected by the widening)', () => {
  for (const id of ['9.3.5|euro-office-bridge-word-v1/9.3.5.0/5', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/6', null, 'not-a-real-runtime']) {
    const primary = primaryForRuntime(id);
    assert.equal(primary.internalGate.revisionAcceptBridge, false, String(id));
  }
});
