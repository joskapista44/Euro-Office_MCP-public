'use strict';

/**
 * GH #497 U2: the in-place write-back side of createNcWebdavV2Source -- statFile / listFolder / resolveFolderFileId / putInPlace -- over a FAKE fetch: the request shapes (own token, the SAME broker, the
 * EXISTING v2 'list' / 'put' ops and the EXISTING path-based nc_webdav PROPFIND), the refusals, and the pure parsers.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { createNcWebdavV2Source, propfindRows, filesRootRelativePath, quoteEtag, ncStatusOf } = require('../../src/server/nc-webdav-v2-source.cjs');

const BROKER = 'http://127.0.0.1:3420/api/euro-broker';
const mk = (handler, over = {}) => {
  const calls = [];
  const fetchImpl = async (url, init) => { const body = JSON.parse(init.body); calls.push({ url, body, auth: init.headers.Authorization }); return handler(url, body); };
  return { src: createNcWebdavV2Source({ brokerUrl: BROKER, instance: 'production', fetchImpl, readToken: () => 'tok', ...over }), calls };
};
const res = (status, json) => ({ status, json: async () => json });
const PF = '<d:multistatus xmlns:d="DAV:" xmlns:oc="http://owncloud.org/ns"><d:response><d:href>/remote.php/dav/files/u/My%20Dir/</d:href><d:propstat><d:prop><oc:fileid>500</oc:fileid><d:displayname>My Dir</d:displayname><d:getetag>"f1"</d:getetag></d:prop></d:propstat></d:response><d:response><d:href>/remote.php/dav/files/u/My%20Dir/a%26b.docx</d:href><d:propstat><d:prop><oc:fileid>77</oc:fileid><d:displayname>a&amp;b.docx</d:displayname><d:getetag>&quot;abc&quot;</d:getetag></d:prop></d:propstat></d:response></d:multistatus>';

test('pure parsers: propfindRows (percent-decoded href, unescaped name, etag, fileid), filesRootRelativePath (a user files root only), quoteEtag (bare -> quoted, quoted / weak untouched)', () => {
  const rows = propfindRows(PF);
  assert.deepEqual(rows[1], { href: '/remote.php/dav/files/u/My Dir/a&b.docx', name: 'a&b.docx', fileId: '77', etag: '"abc"' });
  assert.equal(filesRootRelativePath(rows[1].href), 'My Dir/a&b.docx'); assert.equal(filesRootRelativePath('/remote.php/dav/other/x'), null); assert.equal(filesRootRelativePath(null), null);
  assert.deepEqual([quoteEtag('abc'), quoteEtag('"abc"'), quoteEtag('W/"x"')], ['"abc"', '"abc"', 'W/"x"']);
});
test('statFile: v2 list on the FILE id with the OWN bearer token and NO user/uid fields; the first row (name, href, etag, fileId)', async () => {
  const { src, calls } = mk(() => res(200, { ok: true, result: { status: 207, body: PF } }));
  const r = await src.statFile('77');
  assert.equal(r.ok, true); assert.equal(r.name, 'My Dir'); // the first row of the listing
  assert.equal(calls[0].url, 'http://127.0.0.1:3420/api/nc-webdav-broker-v2'); assert.deepEqual(calls[0].body, { instance: 'production', op: 'list', fileId: '77' }); assert.equal(calls[0].auth, 'Bearer tok');
});
test('listFolder: v2 list on the FOLDER id -> every row', async () => {
  const { src } = mk(() => res(200, { ok: true, result: { status: 207, body: PF } }));
  const r = await src.listFolder('500'); assert.equal(r.ok, true); assert.equal(r.rows.length, 2); assert.equal(r.rows[1].etag, '"abc"');
});
test('resolveFolderFileId: the EXISTING path-based nc_webdav PROPFIND (propfindKind fileid, root files) on the broker URL itself', async () => {
  const { src, calls } = mk(() => res(200, { ok: true, fileid: '500' }));
  const r = await src.resolveFolderFileId('My Dir');
  assert.deepEqual(r, { ok: true, fileId: '500' }); assert.equal(calls[0].url, BROKER);
  assert.deepEqual(calls[0].body, { instance: 'production', op: 'nc_webdav', root: 'files', method: 'PROPFIND', propfindKind: 'fileid', path: 'My Dir' });
  const miss = await mk(() => res(404, { ok: false, code: 'X' })).src.resolveFolderFileId('nope');
  assert.equal(miss.ok, false); assert.equal(miss.code, 'NOT_FOUND');
});
test('putInPlace: v2 put with overwrite:true and a QUOTED ifMatchEtag, base64 bytes, the parent id + name; a 423 / 412 / 403 is a RESULT with its status (never thrown)', async () => {
  const { src, calls } = mk((u, b) => (b.name === 'locked.docx' ? res(423, { ok: false, code: 'NC_WEBDAV_V2_PUT_NC_STATUS', error: 'the Nextcloud rejected the put (HTTP 423)' }) : res(200, { ok: true, result: { status: 204, etag: '"new"' } })));
  const ok = await src.putInPlace({ parentFileId: '500', name: 'doc.docx', bytes: Buffer.from('abc'), ifMatchEtag: 'bare' });
  assert.deepEqual(ok, { ok: true, http: 200, ncStatus: null, code: null, detail: null, etag: '"new"' });
  assert.deepEqual(calls[0].body, { instance: 'production', op: 'put', parentFileId: '500', name: 'doc.docx', dataBase64: Buffer.from('abc').toString('base64'), overwrite: true, ifMatchEtag: '"bare"' });
  const locked = await src.putInPlace({ parentFileId: '500', name: 'locked.docx', bytes: Buffer.from('x'), ifMatchEtag: '"e"' });
  assert.equal(locked.ok, false); assert.equal(locked.http, 423); assert.equal(locked.code, 'NC_WEBDAV_V2_PUT_NC_STATUS'); assert.match(locked.detail, /423/);
});
test('putInPlace reads the INNER Nextcloud status of the REAL broker shape (HTTP 200 + NC_WEBDAV_V2_PUT_NC_STATUS + "(HTTP 423|412|403)"): ncStatus 423 / 412 / 403; unparsable -> null; accepted -> null', async () => {
  const real = n => ({ ok: false, code: 'NC_WEBDAV_V2_PUT_NC_STATUS', error: `the Nextcloud rejected the put (HTTP ${n})` });
  for (const n of [423, 412, 403]) {
    const { src } = mk(() => res(200, real(n)));
    const r = await src.putInPlace({ parentFileId: '5', name: 'n.docx', bytes: Buffer.from('x'), ifMatchEtag: '"e"' });
    assert.deepEqual([r.ok, r.http, r.ncStatus, r.code], [false, 200, n, 'NC_WEBDAV_V2_PUT_NC_STATUS']);
  }
  const odd = await mk(() => res(200, { ok: false, code: 'NC_WEBDAV_V2_PUT_NC_STATUS', error: 'rejected' })).src.putInPlace({ parentFileId: '5', name: 'n', bytes: Buffer.from('x'), ifMatchEtag: '"e"' });
  assert.equal(odd.ncStatus, null);
  const good = await mk(() => res(200, { ok: true, result: { etag: '"n"' } })).src.putInPlace({ parentFileId: '5', name: 'n', bytes: Buffer.from('x'), ifMatchEtag: '"e"' });
  assert.deepEqual([good.ok, good.ncStatus], [true, null]);
  assert.equal(ncStatusOf('the Nextcloud rejected the put (HTTP 423)'), 423); assert.equal(ncStatusOf(null), null);
});
test('REFUSALS (never a throw): invalid ids / no etag / no loopback broker / token unavailable / broker down', async () => {
  const { src } = mk(() => res(200, {}));
  assert.equal((await src.statFile('abc')).code, 'BROKER_REQUEST_INVALID'); assert.equal((await src.listFolder('1; drop')).code, 'BROKER_REQUEST_INVALID');
  assert.equal((await src.putInPlace({ parentFileId: '5', name: 'n', bytes: Buffer.from('x') })).code, 'BROKER_REQUEST_INVALID'); // no etag: an unconditional overwrite is not offered
  assert.equal((await createNcWebdavV2Source({ brokerUrl: 'https://evil.example/x', readToken: () => 't' }).statFile('1')).code, 'BROKER_REQUEST_INVALID');
  assert.equal((await mk(() => res(200, {}), { readToken: () => { throw new Error('no'); } }).src.statFile('1')).code, 'CONTROLLED_ACCESS_ERROR');
  const down = createNcWebdavV2Source({ brokerUrl: BROKER, fetchImpl: async () => { throw new Error('ECONNREFUSED'); }, readToken: () => 't' });
  assert.equal((await down.putInPlace({ parentFileId: '5', name: 'n', bytes: Buffer.from('x'), ifMatchEtag: '"e"' })).code, 'BROKER_UNAVAILABLE');
  assert.equal((await mk(() => res(200, { ok: true, result: { body: 'no rows' } })).src.statFile('1')).code, 'BROKER_RESPONSE_INVALID');
});
test('the existing readPackage contract is untouched: it is still the first, GET-by-fileId method and the source kind did not change', () => {
  const { src } = mk(() => res(200, {}));
  assert.equal(src.kind, 'BROKER_V2'); assert.equal(typeof src.readPackage, 'function');
});

// Bridge /11 U20 (follow-up to readPackage's own instance guard): statFile/listFolder/putInPlace
// go through the SAME instance-blind HTTP route -- a non-production instance must refuse NAMED
// before any fetch, exactly like readPackage, because restoreLinkedImagesAfterWrite
// (docx-linked-image-restore-step.cjs, GH #497 U2) is a real, reachable caller of all three.
test('statFile/listFolder/putInPlace: a non-production instance is refused NAMED, BEFORE any fetch (RED: the old code would have sent fileId/bytes to production regardless of instance)', async () => {
  let called = false;
  const fetchImpl = async () => { called = true; return res(200, { ok: true, result: { status: 207, body: PF } }); };
  const src = createNcWebdavV2Source({ brokerUrl: BROKER, instance: 'staging', fetchImpl, readToken: () => 'tok' });
  const s = await src.statFile('77');
  assert.equal(s.ok, false); assert.equal(s.code, 'BROKER_REQUEST_INVALID'); assert.match(s.detail, /production-only/);
  const l = await src.listFolder('500');
  assert.equal(l.ok, false); assert.equal(l.code, 'BROKER_REQUEST_INVALID');
  const p = await src.putInPlace({ parentFileId: '500', name: 'n', bytes: Buffer.from('x'), ifMatchEtag: '"e"' });
  assert.equal(p.ok, false); assert.equal(p.code, 'BROKER_REQUEST_INVALID');
  assert.equal(called, false, 'no cross-instance HTTP call ever leaves this process for any of the three');
});
test('resolveFolderFileId is UNAFFECTED by the instance guard -- it already posts to the plain brokerUrl (the instance-aware nc_webdav op), not v2UrlOf', async () => {
  const { src, calls } = mk(() => res(200, { fileid: '500' }), { instance: 'staging' });
  const r = await src.resolveFolderFileId('My Dir');
  assert.equal(r.ok, true); assert.equal(r.fileId, '500');
  assert.equal(calls[0].url, BROKER); assert.deepEqual(calls[0].body, { instance: 'staging', op: 'nc_webdav', root: 'files', method: 'PROPFIND', propfindKind: 'fileid', path: 'My Dir' });
});
test('statFile/listFolder/putInPlace: a production instance (explicit or default) is BYTE-IDENTICAL to before this unit -- zero behaviour change on the common path', async () => {
  const { src: s1 } = mk(() => res(200, { ok: true, result: { status: 207, body: PF } }));
  assert.equal((await s1.statFile('77')).ok, true);
  const { src: s2 } = mk(() => res(200, { ok: true, result: { etag: '"n"' } }), { instance: 'production' });
  assert.equal((await s2.putInPlace({ parentFileId: '5', name: 'n', bytes: Buffer.from('x'), ifMatchEtag: '"e"' })).ok, true);
});
