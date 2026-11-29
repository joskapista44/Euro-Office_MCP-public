'use strict';

/**
 * GH #470 (Track Changes 3/10, card comment #ref, zero LIVE finding on the the production host v8-candidate):
 * `__eoBridgeRevisionSingleWrite` (src/drivers/eurooffice/ds-bridge.cjs,
 * BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC) is the IN-EDITOR CLIENT WRAPPER around the raw Bridge
 * capability's write() call -- it reshapes the Bridge's own response before anything else ever
 * sees it. Until this fix, it dropped EVERY key except ok/reason/uncertain/mutation, so the raw
 * handler's own per-field narrowing diagnostic (`counts` on target-not-found, `count` on
 * target-ambiguous -- test/static/docx-gh470-revision-single-write-bridge-handler.test.cjs proves
 * the RAW handler computes these) never reached the LIVE receipt at all. This file had NO test
 * before this fix -- the gap this fix closes was never covered offline, which is why a LIVE run
 * was the first thing to catch it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC } = require('../../src/drivers/eurooffice/ds-bridge.cjs');

/** runs __eoBridgeRevisionSingleWrite in a fresh VM, with `bridge.write` stubbed to return `raw`.
 * JSON-round-tripped on the way out -- the VM's own realm has a DIFFERENT Object/Array than this
 * one, which fails node:assert/strict's deepEqual on reference identity alone, the same
 * normalization test/static/docx-gh470-revision-single-write-bridge-handler.test.cjs's own
 * fakeEngine() already uses for the same reason. */
function callWith(raw, args = { action: 'accept', author: 'ReviewerA', type: 'TextAdd', value: 'x' }) {
  const ctx = { __raw: raw, __args: args, __capabilityId: 'docx.revision.single.write/v1', __result: undefined };
  vm.runInNewContext(`${BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC}
    const __bridge = { write: () => __raw };
    __result = __eoBridgeRevisionSingleWrite(__bridge, __capabilityId, __args);
  `, ctx);
  return JSON.parse(JSON.stringify(ctx.__result));
}

test('success: the exact shaped receipt passes through as { ok: true }, nothing else attached', () => {
  const r = callWith({ ok: true, value: { applied: ['accept-revision-change'] } });
  assert.deepEqual(r, { ok: true });
});

test('target-not-found WITH counts: the diagnostic is forwarded, under the known keys only', () => {
  const r = callWith({ ok: false, reason: 'target-not-found', counts: { author: 2, type: 1, value: 0 } });
  assert.deepEqual(r, { ok: false, reason: 'BRIDGE:target-not-found', uncertain: false, mutation: 'NONE', counts: { author: 2, type: 1, value: 0 } });
});

test('target-not-found carries all five counts keys when all are present', () => {
  const r = callWith({ ok: false, reason: 'target-not-found', counts: { author: 2, type: 2, value: 2, date: 1, reviewedElement: 0 } });
  assert.deepEqual(r.counts, { author: 2, type: 2, value: 2, date: 1, reviewedElement: 0 });
});

test('target-ambiguous WITH count: forwarded as a plain integer, not inside counts', () => {
  const r = callWith({ ok: false, reason: 'target-ambiguous', count: 2 });
  assert.deepEqual(r, { ok: false, reason: 'BRIDGE:target-ambiguous', uncertain: false, mutation: 'NONE', count: 2 });
});

test('RED CONTROL: counts is NEVER attached to a reason other than target-not-found, even if present on the raw response', () => {
  const r = callWith({ ok: false, reason: 'bad-args', counts: { author: 2 } });
  assert.equal('counts' in r, false, JSON.stringify(r));
  assert.equal(r.reason, 'BRIDGE:bad-args');
});

test('RED CONTROL: count is NEVER attached to a reason other than target-ambiguous', () => {
  const r = callWith({ ok: false, reason: 'target-not-found', count: 2 });
  assert.equal('count' in r, false, JSON.stringify(r));
});

test('RED CONTROL: a non-numeric or unexpected-key counts object is dropped entirely, never partially forwarded', () => {
  const r1 = callWith({ ok: false, reason: 'target-not-found', counts: { author: '2' } });
  assert.equal('counts' in r1, false, 'string value, not a number -- dropped');
  const r2 = callWith({ ok: false, reason: 'target-not-found', counts: { author: 2, unexpectedKey: 1 } });
  assert.equal('counts' in r2, false, 'unknown key present -- the whole object is dropped, not partially forwarded');
});

test('other reasons (document-unavailable, internal-missing) are unaffected -- no counts/count key appears', () => {
  for (const reason of ['document-unavailable', 'internal-missing', 'accept-threw', 'write-not-observed']) {
    const r = callWith({ ok: false, reason });
    assert.equal('counts' in r, false, reason);
    assert.equal('count' in r, false, reason);
  }
});

test('BRIDGE_THREW / UNEXPECTED_SHAPE paths are unaffected by the fix', () => {
  const ctx = { __args: { action: 'accept' }, __capabilityId: 'docx.revision.single.write/v1', __result: undefined };
  vm.runInNewContext(`${BRIDGE_REVISION_SINGLE_WRITE_CLIENT_SRC}
    const __bridge = { write: () => { throw new Error('boom'); } };
    __result = __eoBridgeRevisionSingleWrite(__bridge, __capabilityId, __args);
  `, ctx);
  assert.deepEqual(JSON.parse(JSON.stringify(ctx.__result)), { ok: false, reason: 'BRIDGE_THREW', uncertain: true, mutation: 'UNKNOWN' });
  assert.deepEqual(callWith({ ok: true, value: { applied: ['wrong-string'] } }), { ok: false, reason: 'UNEXPECTED_SHAPE', uncertain: true, mutation: 'UNKNOWN' });
});
