'use strict';

/**
 * GH #478b U5 v3 (a maintainer's v2 LIVE finding, #ref): test/live/gh478b-u5-two-client-lock-
 * diagnostics-probe.live.cjs's own `barrierOk()` -- offline-only, no DS session. The live run
 * that caught this: `seedCopy()` checked `barrier === true`, but xlsx-wave0-probe.live.cjs's
 * `until()` ALWAYS resolves to `{ok, ms}`, never a bare boolean -- so that check was false on
 * EVERY seed, live or not, and the whole harness errored before a single measurement happened.
 * This is exactly the kind of mistake that should never need a live DS to catch -- hence this
 * file, so the NEXT such shape mismatch fails here, not in prod.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/gh478b-u5-two-client-lock-diagnostics-probe.live.cjs';
const skip = needsPrivate('test/live/gh478b-u5-two-client-lock-diagnostics-probe.live.cjs', 'test/live/xlsx-wave0-probe.live.cjs');

test('the harness module loads without throwing -- every require resolves', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
  const h = require(HARNESS);
  for (const name of ['setupBody', 'storedBig', 'BIG', 'seedCopy', 'barrierOk']) assert.notEqual(h[name], undefined, name);
});

test('barrierOk: true on the REAL until() shape ({ok:true, ms}) -- the live bug this unit fixes', { skip }, () => {
  const { barrierOk } = require(HARNESS);
  assert.equal(barrierOk({ ok: true, ms: 1045 }), true);
});

test('barrierOk: false on the timed-out shape ({ok:false, ms}) -- not thrown, not a silent true', { skip }, () => {
  const { barrierOk } = require(HARNESS);
  assert.equal(barrierOk({ ok: false, ms: 120000 }), false);
});

test('barrierOk: false (never throws) on every degenerate input -- a bare boolean, undefined, null, or a shape with no .ok', { skip }, () => {
  const { barrierOk } = require(HARNESS);
  for (const bad of [true, false, undefined, null, {}, { ms: 10 }, 'ok']) {
    assert.doesNotThrow(() => barrierOk(bad));
    assert.equal(barrierOk(bad), false, JSON.stringify(bad));
  }
});

// RED CONTROL: the exact regression this unit exists to catch -- the OLD, live-measured-broken
// check (`barrier === true`) against the REAL until() shape. If this ever starts passing, the
// RED control itself is broken, not the bug being demonstrated.
test('RED CONTROL: the old `barrier === true` check is false on the real {ok:true,...} shape -- reproducing the live bug, not just describing it', { skip: false }, () => {
  const realBarrierShape = { ok: true, ms: 1045 };
  assert.equal(realBarrierShape === true, false, 'an object is never === true -- this is exactly why every seed failed live');
});
