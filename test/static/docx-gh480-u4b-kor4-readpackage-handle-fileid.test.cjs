'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createEuroOfficeDocxDriver } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #480 U4b kor4 (parent #467, tracker #370, LIVE finding):
 * readPackage()'s fileId source was `state.fileId`, set ONLY inside open() -- kor2/kor3's own
 * fix for the enrichment-package-transport. LIVE-measured on this card: enrichmentState FAILED,
 * detail "package HTTP 403" -- the broker branch's `state.fileId != null` check was false on the
 * REUSED driver, because core/session/open.cjs's own `reuseSession()` never calls open() again on
 * a kept driver (it builds a fresh SessionHandle carrying the CURRENT task's fileId, but never
 * touches the driver's own open()-time state). core/session/handle.cjs's `readPackage(handle,
 * request)` already hands the driver that handle -- this file proves readPackage() now reads
 * fileId FROM IT, not from `state`, so the warm-reuse path works too.
 *
 * `loadPlaywright: () => ({ ok: false, ... })` matches test/acceptance/gh220-docx-u1-driver-
 * surface.test.cjs's own convention for exercising driver methods that need no real browser --
 * open() is NEVER called in any test below, which is exactly the shape a kept, reused driver is in
 * by the time a LATER task's readPackage() runs on it (state.config/state.fileId both still at
 * their construction-time null, same as a driver this unit never opened).
 */

function driver(opts = {}) {
  return createEuroOfficeDocxDriver({ url: 'https://nc.example', user: 'u', pass: 'p', loadPlaywright: () => ({ ok: false, detail: 'none' }), ...opts });
}

test('readPackage(handle): the broker is called with the HANDLE\'s fileId, never the driver\'s own open()-time state -- proven by never calling open() at all (the warm-reuse shape)', async () => {
  const calls = [];
  const corePropertiesSource = { readPackage: async fileId => { calls.push(fileId); return { ok: true, bytes: Buffer.from('zip-bytes') }; } };
  const d = driver({ corePropertiesSource });
  const result = await d.readPackage({ fileId: 'f-current-task' });
  assert.deepEqual(calls, ['f-current-task']);
  assert.equal(result.ok, true);
  assert.equal(result.bytes.toString(), 'zip-bytes');
});

test('readPackage(handle): a SECOND handle with a DIFFERENT fileId, same never-opened driver -- resolves to the second fileId, not a stale first one (the exact hazard a `state.fileId` cache would reintroduce)', async () => {
  const calls = [];
  const corePropertiesSource = { readPackage: async fileId => { calls.push(fileId); return { ok: true, bytes: Buffer.from(`bytes-for-${fileId}`) }; } };
  const d = driver({ corePropertiesSource });
  const r1 = await d.readPackage({ fileId: 'f1' });
  const r2 = await d.readPackage({ fileId: 'f2' });
  assert.deepEqual(calls, ['f1', 'f2']);
  assert.equal(r1.bytes.toString(), 'bytes-for-f1');
  assert.equal(r2.bytes.toString(), 'bytes-for-f2');
});

test('readPackage(handle): broker read failure is named "broker: ..." -- distinguishable from the fallback path', async () => {
  const corePropertiesSource = { readPackage: async () => ({ ok: false, detail: 'webdav 500' }) };
  const d = driver({ corePropertiesSource });
  const result = await d.readPackage({ fileId: 'f1' });
  assert.equal(result.ok, false);
  assert.match(result.detail, /^broker: package read failed \(webdav 500\)$/);
});

test('readPackage(handle): a broker that THROWS is caught and named "broker: ... threw"', async () => {
  const corePropertiesSource = { readPackage: async () => { throw new Error('ECONNRESET'); } };
  const d = driver({ corePropertiesSource });
  const result = await d.readPackage({ fileId: 'f1' });
  assert.equal(result.ok, false);
  assert.match(result.detail, /^broker: readPackage threw \(ECONNRESET\)$/);
});

// GH #480 U4b kor4 (pont 6): the detail names WHICH transport ran and WHY it fell back.
test('readPackage(handle): no corePropertiesSource at all -- falls back, and the detail names the reason ("no corePropertiesSource"), not just a generic failure', async () => {
  const d = driver();
  const result = await d.readPackage({ fileId: 'f1' });
  assert.equal(result.ok, false);
  assert.match(result.detail, /^document\.url-fallback \(no corePropertiesSource\):/);
});

test('readPackage(handle): corePropertiesSource present but the handle carries no fileId -- falls back, and the detail names THAT reason, not the other one; the broker is never called with a null id', async () => {
  let calls = 0;
  const corePropertiesSource = { readPackage: async () => { calls += 1; return { ok: true, bytes: Buffer.from('x') }; } };
  const d = driver({ corePropertiesSource });
  const result = await d.readPackage({ fileId: null });
  assert.equal(result.ok, false);
  assert.match(result.detail, /^document\.url-fallback \(no fileId on the handle\):/);
  assert.equal(calls, 0);
});

test('readPackage(handle): a handle argument that is missing entirely (undefined) is treated the same as "no fileId" -- never throws reading .fileId off it', async () => {
  const corePropertiesSource = { readPackage: async () => ({ ok: true, bytes: Buffer.from('x') }) };
  const d = driver({ corePropertiesSource });
  const result = await d.readPackage(undefined);
  assert.equal(result.ok, false);
  assert.match(result.detail, /^document\.url-fallback \(no fileId on the handle\):/);
});
