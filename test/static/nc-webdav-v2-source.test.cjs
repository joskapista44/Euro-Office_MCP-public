'use strict';

/**
 * GH #429 (internal tracker): offline tests for src/server/nc-webdav-v2-source.cjs -- the broker's
 * nc-webdav-broker-v2 'get' op client, by fileId, with the caller's own token. Mirrors
 * broker-config-source.cjs's own construction/token pattern (tested only indirectly, through
 * m11-3a-read-tools.test.cjs's fakeBroker) -- this file exercises the module directly.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { createNcWebdavV2Source, v2UrlOf } = require('../../src/server/nc-webdav-v2-source.cjs');

const BROKER = 'http://127.0.0.1:4321/api/euro-broker';
const TOKEN = 'tkn-abc123';

test('v2UrlOf: derives the v2 path on the SAME host, regardless of the broker URL\'s own path', () => {
  assert.equal(v2UrlOf('http://127.0.0.1:4321/api/euro-broker'), 'http://127.0.0.1:4321/api/nc-webdav-broker-v2');
  assert.equal(v2UrlOf('http://127.0.0.1:4321/'), 'http://127.0.0.1:4321/api/nc-webdav-broker-v2');
  assert.equal(v2UrlOf('http://127.0.0.1:4321'), 'http://127.0.0.1:4321/api/nc-webdav-broker-v2');
});

test('readPackage: a 200 answer with contentBase64 decodes to the exact original bytes', async () => {
  const original = Buffer.from('PK\x03\x04 fake zip bytes');
  const calls = [];
  const fetchImpl = async (url, init) => {
    calls.push({ url, body: JSON.parse(init.body), bearer: String(init.headers.Authorization).replace(/^Bearer /, '') });
    // the REAL broker shape (measured against src/web/nc-webdav-broker-v2.ts): the payload nests
    // under `result`, and `result.status` is the underlying NC webdav GET's own status.
    return { status: 200, json: async () => ({ ok: true, result: { status: 200, contentBase64: original.toString('base64'), size: original.length } }) };
  };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('12345');
  assert.equal(r.ok, true);
  assert.ok(r.bytes.equals(original));
  assert.equal(calls.length, 1);
  assert.equal(calls[0].url, v2UrlOf(BROKER));
  assert.deepEqual(calls[0].body, { op: 'get', instance: 'production', fileId: '12345' });
  assert.equal(calls[0].bearer, TOKEN);
  // the ONLY fields sent: no user/uid/requester/credential
  assert.deepEqual(Object.keys(calls[0].body).sort(), ['fileId', 'instance', 'op']);
});

test('readPackage: the OLD, top-level (non-nested) shape is refused, not silently accepted', async () => {
  // Before this fix, the client read contentBase64 at the TOP level and this shape passed --
  // which is wrong, since the real broker always nests it under `result`. A fixture built to the
  // wrong shape must now be told apart from the real one.
  const fetchImpl = async () => ({ status: 200, json: async () => ({ ok: true, contentBase64: Buffer.from('x').toString('base64'), size: 1 }) });
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('1');
  assert.equal(r.ok, false);
  assert.equal(r.code, 'BROKER_RESPONSE_INVALID');
});

test('readPackage: result.status !== 200 (the underlying NC webdav GET failed) is a named refusal, never silently decoded', async () => {
  const fetchImpl = async () => ({ status: 200, json: async () => ({ ok: true, result: { status: 404, contentBase64: Buffer.from('x').toString('base64'), size: 1 } }) });
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('1');
  assert.equal(r.ok, false);
  assert.equal(r.code, 'BROKER_RESPONSE_INVALID');
  assert.match(r.detail, /404/);
});

test('readPackage: a numeric fileId is coerced to a string before the call', async () => {
  const calls = [];
  const fetchImpl = async (url, init) => { calls.push(JSON.parse(init.body)); return { status: 200, json: async () => ({ ok: true, result: { status: 200, contentBase64: Buffer.from('x').toString('base64') } }) }; };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
  await src.readPackage(12345);
  assert.equal(calls[0].fileId, '12345');
  assert.equal(typeof calls[0].fileId, 'string');
});

test('readPackage: a malformed fileId is refused BEFORE any fetch', async () => {
  let called = false;
  const fetchImpl = async () => { called = true; return { status: 200, json: async () => ({}) }; };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
  for (const bad of ['not-a-number', '', null, undefined, '12.5', '-5']) {
    const r = await src.readPackage(bad);
    assert.equal(r.ok, false);
    assert.equal(r.code, 'BROKER_REQUEST_INVALID');
  }
  assert.equal(called, false, 'fileId validation refuses before any network call');
});

test('readPackage: a non-loopback brokerUrl is refused BEFORE any fetch (no new egress surface)', async () => {
  let called = false;
  const fetchImpl = async () => { called = true; return { status: 200, json: async () => ({}) }; };
  const src = createNcWebdavV2Source({ brokerUrl: 'https://not-loopback.example/api/euro-broker', readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('1');
  assert.equal(r.ok, false);
  assert.equal(r.code, 'BROKER_REQUEST_INVALID');
  assert.equal(called, false);
});

test('readPackage: the response status maps to the right refusal code -- 401/403/404/500/malformed', async () => {
  const cases = [
    [401, {}, 'CONTROLLED_ACCESS_ERROR'],
    [403, { code: 'NC_WEBDAV_V2_DENY_POLICY' }, 'ACCESS_DENIED'],
    [404, { code: 'NOT_FOUND' }, 'NOT_FOUND'],
    [502, {}, 'BROKER_UNAVAILABLE'],
    [200, { ok: true }, 'BROKER_RESPONSE_INVALID'], // 200 but no contentBase64 at all
  ];
  for (const [status, body, code] of cases) {
    const fetchImpl = async () => ({ status, json: async () => body });
    const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
    const r = await src.readPackage('1');
    assert.equal(r.ok, false, `status ${status}`);
    assert.equal(r.code, code, `status ${status}: ${JSON.stringify(r)}`);
  }
});

test('readPackage: no own token available -> CONTROLLED_ACCESS_ERROR, never a fetch', async () => {
  let called = false;
  const fetchImpl = async () => { called = true; return { status: 200, json: async () => ({}) }; };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => { throw new Error('no token file'); }, fetchImpl });
  const r = await src.readPackage('1');
  assert.equal(r.ok, false);
  assert.equal(r.code, 'CONTROLLED_ACCESS_ERROR');
  assert.equal(called, false);
});

test('readPackage: a thrown/timed-out fetch -> BROKER_UNAVAILABLE, never throws', async () => {
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl: async () => { throw new Error('ECONNREFUSED'); } });
  const r = await src.readPackage('1');
  assert.equal(r.ok, false);
  assert.equal(r.code, 'BROKER_UNAVAILABLE');
});

// U19: the HTTP route this module posts to never reads the body's
// `instance` field (nc-webdav-broker-v2.ts's own `callerInstanceId` -- "a HTTP-ut SOHA nem
// allitja"), so a non-production instance would have silently queried PRODUCTION with a fileId
// number that belongs to a DIFFERENT Nextcloud instance -- a cross-instance read, not a refusal.
test('readPackage: a non-production instance is refused NAMED, BEFORE any fetch (RED: the old code would have sent fileId to production regardless of instance)', async () => {
  let called = false;
  const fetchImpl = async () => { called = true; return { status: 200, json: async () => ({ ok: true, result: { status: 200, contentBase64: Buffer.from('x').toString('base64'), size: 1 } }) }; };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, instance: 'staging', readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('1');
  assert.equal(r.ok, false);
  assert.equal(r.code, 'BROKER_REQUEST_INVALID');
  assert.match(r.detail, /production-only/);
  assert.match(r.detail, /staging/);
  assert.equal(called, false, 'the instance-check must run BEFORE any fetch -- no cross-instance HTTP call ever leaves this process');
});

test('readPackage: the default instance (no `instance` passed at all) is still production -- the common case is BYTE-IDENTICAL, zero behaviour change', async () => {
  const original = Buffer.from('PK\x03\x04 unaffected');
  const calls = [];
  const fetchImpl = async (url, init) => { calls.push(JSON.parse(init.body)); return { status: 200, json: async () => ({ ok: true, result: { status: 200, contentBase64: original.toString('base64'), size: original.length } }) }; };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('999');
  assert.equal(r.ok, true);
  assert.ok(r.bytes.equals(original));
  assert.deepEqual(calls[0], { op: 'get', instance: 'production', fileId: '999' });
});

test('readPackage: instance explicitly set to \'production\' behaves exactly like the default (not just the omitted case)', async () => {
  const fetchImpl = async () => ({ status: 200, json: async () => ({ ok: true, result: { status: 200, contentBase64: Buffer.from('x').toString('base64'), size: 1 } }) });
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, instance: 'production', readToken: () => TOKEN, fetchImpl });
  const r = await src.readPackage('1');
  assert.equal(r.ok, true);
});
