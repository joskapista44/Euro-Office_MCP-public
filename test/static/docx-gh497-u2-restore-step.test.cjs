'use strict';
// R3b U8: createDocxWriteExecution (and its statement order) lives in docx-write-execution.cjs

/**
 * GH #497 U2: restoreLinkedImagesAfterWrite (src/server/docx-linked-image-restore-step.cjs) + applyLinkedImageRestore + the wiring order in createDocxWriteExecution. A fake broker source, an INJECTED clock and
 * sleep (no real waiting): the lock lifecycle, the time-out, the stale etag, the file that changed meanwhile, and every named NOT_RESTORED.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { restoreLinkedImagesAfterWrite } = require('../../src/server/docx-linked-image-restore-step.cjs');
const { applyLinkedImageRestore } = require('../../src/server/docx-write-tools.cjs');
const { writeZipEntries, readZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const blip = a => `<w:p><w:r><w:drawing><a:blip ${a}/></w:drawing></w:r></w:p>`;
const doc = (...a) => `<w:document><w:body><w:p><w:r><w:t>intro</w:t></w:r></w:p>${a.map(blip).join('')}</w:body></w:document>`;
const rels = (...t) => `<Relationships xmlns="p">${t.join('')}</Relationships>`;
const ext = (id, u) => `<Relationship Id="${id}" Type="${R}" Target="${u}" TargetMode="External"/>`;
const int = (id, t) => `<Relationship Id="${id}" Type="${R}" Target="${t}"/>`;
const PNG = Buffer.from([1, 2, 3, 4]);
const pkg = parts => writeZipEntries(new Map(Object.entries(parts).map(([k, v]) => [k, Buffer.isBuffer(v) ? v : Buffer.from(v)])));
const PRE = pkg({ 'word/document.xml': doc('r:link="rA"', 'r:link="rB"'), 'word/_rels/document.xml.rels': rels(ext('rA', 'https://e.invalid/a.png'), ext('rB', 'https://e.invalid/b.png')) });
const POST = (tag = 'x') => pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"').replace('intro', `intro ${tag}`), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png'), int('rId9', 'media/2.png')), 'word/media/1.png': PNG, 'word/media/2.png': PNG });
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

/** a fake source over one stored file; `script.putAnswers` = the HTTP statuses the put answers in turn (then 200 forever) */
function fakeSource(opts = {}) {
  const st = { stored: opts.stored || POST(), etag: opts.etag || '"e1"', calls: [], putAnswers: [...(opts.putAnswers || [])], puts: [] };
  const src = {
    st,
    async readPackage() { st.calls.push('readPackage'); return opts.readFail ? { ok: false, code: 'BROKER_UNAVAILABLE' } : { ok: true, bytes: st.stored }; },
    async statFile() { st.calls.push('statFile'); return opts.statFail ? { ok: false, code: 'NOT_FOUND' } : { ok: true, name: 'doc.docx', href: opts.href || '/remote.php/dav/files/u/Folder/doc.docx', etag: st.etag, fileId: '77' }; },
    async resolveFolderFileId(p) { st.calls.push(`resolveFolderFileId:${p}`); return opts.parentFail ? { ok: false, code: 'NOT_FOUND' } : { ok: true, fileId: '500' }; },
    async listFolder() { st.calls.push('listFolder'); if (opts.onList) opts.onList(st); return opts.listFail ? { ok: false, code: 'X' } : { ok: true, rows: [{ name: 'other.docx', fileId: '9', etag: '"z"' }, { name: 'doc.docx', fileId: opts.rowFileId || '77', etag: opts.noEtag ? null : st.etag }] }; },
    async putInPlace(a) {
      st.calls.push('putInPlace'); st.puts.push({ ...a, bytesSha: sha(a.bytes) });
      const http = st.putAnswers.length ? st.putAnswers.shift() : 200;
      if (http === 200 && a.ifMatchEtag === st.etag) { st.stored = opts.corruptStore ? Buffer.from(a.bytes.subarray(0, a.bytes.length - 3)) : a.bytes; return { ok: true, http: 200, ncStatus: null }; }
      // the REAL broker shape (LIVE prod): a Nextcloud refusal is broker HTTP 200 + code NC_WEBDAV_V2_PUT_NC_STATUS; the inner status is ncStatus (423 locked | 412 stale | 403 ...)
      if (opts.brokerLevelFailure) return { ok: false, http: opts.brokerLevelFailure, ncStatus: null, code: null };
      return { ok: false, http: 200, ncStatus: http === 200 ? 412 : http, code: 'NC_WEBDAV_V2_PUT_NC_STATUS' };
    },
  };
  return src;
}
const clock = () => { let t = 0; return { now: () => t, pause: async ms => { t += ms; } }; };
const run = (source, over = {}) => { const c = clock(); return restoreLinkedImagesAfterWrite({ source, fileId: '77', preBytes: PRE, persistenceState: 'FORCESAVE_CONFIRMED', ...c, ...over }); };

test('GREEN: the DS lock answers 423, 423, then lets go -> RESTORED in place, proven on the read-back; the fresh etag + the quoted/same bytes went on the accepted put', async () => {
  const s = fakeSource({ putAnswers: [423, 423] });
  const r = await run(s);
  assert.equal(r.status, 'RESTORED'); assert.equal(r.restoredImages, 2); assert.equal(r.linkedImages, 2); assert.deepEqual(r.statuses, [423, 423, 200]); assert.equal(r.attempts, 3); assert.equal(r.waitedMs, 4000);
  assert.equal(readZipEntries(s.st.stored).has('word/media/1.png'), false); assert.match(readZipEntries(s.st.stored).get('word/document.xml').toString(), /r:link="rA"/);
  assert.ok(s.st.calls.includes('resolveFolderFileId:Folder')); assert.equal(s.st.puts[0].parentFileId, '500'); assert.equal(s.st.puts[0].name, 'doc.docx'); assert.equal(s.st.puts[0].ifMatchEtag, '"e1"');
});
test('NEG: no linked image before the write -> null (NO extra step, no broker call at all); the write did not save -> null', async () => {
  const s = fakeSource();
  assert.equal(await run(s, { preBytes: POST() }), null); assert.equal(await run(s, { persistenceState: 'NOT_REQUIRED' }), null); assert.equal(await run(s, { preBytes: null }), null);
  assert.deepEqual(s.st.calls, []);
});
test('RED: a source without the write-back methods -> NOT_RESTORED RESTORE_SOURCE_UNAVAILABLE, with what the user is left with', async () => {
  const r = await run({ readPackage: async () => ({ ok: true, bytes: POST() }) });
  assert.equal(r.status, 'NOT_RESTORED'); assert.equal(r.code, 'RESTORE_SOURCE_UNAVAILABLE'); assert.match(r.imagesState, /embedded/);
});
test('RED: a shared / mounted file (href outside the requester\'s files root) -> OUTSIDE_PRINCIPAL_ROOT, nothing resolved or written', async () => {
  const s = fakeSource({ href: '/remote.php/dav/other/x/doc.docx' });
  const r = await run(s);
  assert.equal(r.code, 'OUTSIDE_PRINCIPAL_ROOT'); assert.equal(s.st.puts.length, 0); assert.ok(!s.st.calls.some(c => c.startsWith('resolveFolderFileId')));
});
test('RED: stat / parent resolution / listing failures are each a NAMED NOT_RESTORED, never a write', async () => {
  for (const [o, code] of [[{ statFail: true }, 'FILE_NOT_ADDRESSABLE'], [{ parentFail: true }, 'PARENT_UNRESOLVED'], [{ listFail: true }, 'PARENT_LIST_FAILED'], [{ readFail: true }, 'PACKAGE_READ_FAILED']]) {
    const s = fakeSource(o); const r = await run(s); assert.equal(r.status, 'NOT_RESTORED'); assert.equal(r.code, code); assert.equal(s.st.puts.length, 0);
  }
});
test('RED (the constraint): the folder + name must show the very SAME fileId -- another file under that name -> NAME_DOES_NOT_IDENTIFY_FILE and NOTHING is written; no etag -> NO_ETAG, no unconditional overwrite', async () => {
  const a = fakeSource({ rowFileId: '999' }); const ra = await run(a);
  assert.equal(ra.code, 'NAME_DOES_NOT_IDENTIFY_FILE'); assert.equal(a.st.puts.length, 0);
  const b = fakeSource({ noEtag: true }); const rb = await run(b);
  assert.equal(rb.code, 'NO_ETAG'); assert.equal(b.st.puts.length, 0);
});
test('RED: the lock never lets go -> LOCK_NOT_RELEASED at the cap (not beyond it), named, the images state stated; polled every 2 s', async () => {
  const s = fakeSource({ putAnswers: Array(200).fill(423) });
  const r = await run(s, { lockMaxMs: 10000 });
  assert.equal(r.status, 'NOT_RESTORED'); assert.equal(r.code, 'LOCK_NOT_RELEASED'); assert.equal(r.waitedMs, 10000); assert.equal(r.attempts, 6); assert.match(r.imagesState, /embedded/);
  assert.equal(s.st.stored.equals(POST()), true); // the stored file was never touched
});
test('RED: a refusal that is NOT the lock (403 / broker error) is NOT retried -> PUT_REFUSED with the status', async () => {
  const s = fakeSource({ putAnswers: [403] });
  const r = await run(s);
  assert.equal(r.code, 'PUT_REFUSED'); assert.match(r.reason, /broker HTTP 200 NC_WEBDAV_V2_PUT_NC_STATUS, Nextcloud HTTP 403/); assert.equal(s.st.puts.length, 1);
});
test('STALE: the file changed while we waited (a newer save, new etag) -> the package is RE-READ and the restore re-derived from the NEW bytes; the stale restored bytes are never put', async () => {
  let listCalls = 0;
  const s = fakeSource({ putAnswers: [423], onList: st => { listCalls += 1; if (listCalls === 2) { st.stored = POST('NEWER-SAVE'); st.etag = '"e2"'; } } });
  const r = await run(s);
  assert.equal(r.status, 'RESTORED');
  assert.equal(s.st.calls.filter(c => c === 'readPackage').length, 3); // 1st derive, 2nd derive after the etag changed, the read-back
  assert.equal(s.st.puts[0].ifMatchEtag, '"e1"'); assert.equal(s.st.puts[1].ifMatchEtag, '"e2"');
  assert.match(readZipEntries(s.st.stored).get('word/document.xml').toString(), /NEWER-SAVE/); // the newer save's text survived
});
test('RED: the read-back proves it -- stored bytes that are not the restored bytes -> READBACK_MISMATCH', async () => {
  const r = await run(fakeSource({ corruptStore: true }));
  assert.equal(r.status, 'NOT_RESTORED'); assert.equal(r.code, 'READBACK_MISMATCH');
});
test('NOT_NEEDED: every linked image is already a link in the saved package -> no write, named', async () => {
  const s = fakeSource({ stored: PRE });
  const r = await run(s);
  assert.equal(r.status, 'NOT_NEEDED'); assert.equal(s.st.puts.length, 0);
});
test('RED: the write changed the number of images -> NOT_RESTORED BLIP_SEQUENCE_CHANGED, nothing written', async () => {
  const s = fakeSource({ stored: pkg({ 'word/document.xml': doc('r:embed="rId8"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png')), 'word/media/1.png': PNG }) });
  const r = await run(s);
  assert.equal(r.code, 'BLIP_SEQUENCE_CHANGED'); assert.equal(s.st.puts.length, 0);
});
test('RED: an unexpected throw is caught -> RESTORE_STEP_THREW (the write is never failed by the restore step itself)', async () => {
  const s = fakeSource(); s.statFile = async () => { throw new Error('boom'); };
  const r = await run(s);
  assert.equal(r.status, 'NOT_RESTORED'); assert.equal(r.code, 'RESTORE_STEP_THREW'); assert.match(r.reason, /boom/);
});
test('applyLinkedImageRestore: RESTORED -> persistence.linkedImageRestore + a warning; NOT_RESTORED -> named warning (never silent); null -> untouched', () => {
  const receipt = { ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' }, warnings: Object.freeze(['w0']) };
  const a = applyLinkedImageRestore(receipt, { status: 'RESTORED', restoredImages: 2 });
  assert.deepEqual(a.warnings, ['w0', 'linked-images-restored:2']); assert.equal(a.persistence.linkedImageRestore.status, 'RESTORED'); assert.equal(a.ok, true);
  const b = applyLinkedImageRestore(receipt, { status: 'NOT_RESTORED', code: 'LOCK_NOT_RELEASED' });
  assert.deepEqual(b.warnings, ['w0', 'linked-images-not-restored:LOCK_NOT_RELEASED']);
  assert.equal(applyLinkedImageRestore(receipt, null), receipt);
});
test('WIRING ORDER: in createDocxWriteExecution the restore step runs AFTER the save verification and BEFORE the linked-image loss check (so the check reads the restored package)', () => {
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'server', 'docx-write-execution.cjs'), 'utf8');
  const body = src.slice(src.indexOf('function createDocxWriteExecution'));
  const iVerify = body.indexOf('runDocxStoredContentVerify({'); const iRestore = body.indexOf('restoreLinkedImagesAfterWrite({'); const iLoss = body.indexOf('runLinkedImageLossCheck({');
  assert.ok(iVerify > 0 && iRestore > iVerify && iLoss > iRestore, `order: verify ${iVerify}, restore ${iRestore}, loss ${iLoss}`);
});
test('a 412 (stale etag / the lock\'s other face) is retried with a FRESH etag exactly like a 423 -- never treated as a hard refusal', async () => {
  const s = fakeSource({ putAnswers: [412, 423] });
  const r = await run(s);
  assert.equal(r.status, 'RESTORED'); assert.deepEqual(r.statuses, [412, 423, 200]);
});

test('RED (the LIVE FAIL): the broker answers HTTP 200 for a Nextcloud refusal -- the retry decision reads the INNER Nextcloud status, so a 423 behind a 200 IS retried (the old code compared the broker HTTP code: 1 attempt, PUT_REFUSED)', async () => {
  const s = fakeSource({ putAnswers: [423, 423] });
  const r = await run(s);
  assert.equal(r.status, 'RESTORED'); assert.equal(r.attempts, 3); assert.deepEqual(r.statuses, [423, 423, 200]);
  assert.ok(s.st.puts.length === 3);
});
test('a broker-level failure (HTTP 502, no inner status) and an UNREADABLE inner status are NOT retried -> PUT_REFUSED, named ("Nextcloud status not readable (not retried)")', async () => {
  const a = fakeSource({ brokerLevelFailure: 502, putAnswers: [403] }); const ra = await run(a);
  assert.equal(ra.code, 'PUT_REFUSED'); assert.match(ra.reason, /broker HTTP 502.*Nextcloud status not readable \(not retried\)/); assert.equal(a.st.puts.length, 1);
  const b = fakeSource({}); b.putInPlace = async () => { b.st.puts.push(1); return { ok: false, http: 200, ncStatus: null, code: 'NC_WEBDAV_V2_PUT_NC_STATUS' }; };
  const rb = await run(b);
  assert.equal(rb.code, 'PUT_REFUSED'); assert.match(rb.reason, /not readable \(not retried\)/); assert.equal(b.st.puts.length, 1);
});

test('END TO END over the REAL broker source (fake fetch, the shape that failed LIVE): list / nc_webdav / get / put -- put answers HTTP 200 + NC_WEBDAV_V2_PUT_NC_STATUS "(HTTP 423)" twice, then accepts -> RESTORED', async () => {
  const { createNcWebdavV2Source } = require('../../src/server/nc-webdav-v2-source.cjs');
  let stored = POST(); let etag = 'e1'; let nPuts = 0;
  const row = (id, name, tag) => `<d:response><d:href>/remote.php/dav/files/u/Folder/${name}</d:href><d:propstat><d:prop><oc:fileid>${id}</oc:fileid><d:displayname>${name}</d:displayname><d:getetag>&quot;${tag}&quot;</d:getetag></d:prop></d:propstat></d:response>`;
  const fetchImpl = async (url, init) => {
    const b = JSON.parse(init.body); const j = o => ({ status: 200, json: async () => o });
    if (b.op === 'get') return j({ ok: true, result: { status: 200, contentBase64: stored.toString('base64'), size: stored.length } });
    if (b.op === 'nc_webdav') return j({ ok: true, fileid: '500' });
    if (b.op === 'list') return j({ ok: true, result: { status: 207, body: `<d:multistatus xmlns:d="DAV:" xmlns:oc="x">${b.fileId === '77' ? row(77, 'doc.docx', etag) : row(500, 'Folder', 'f') + row(77, 'doc.docx', etag)}</d:multistatus>` } });
    if (b.op === 'put') { nPuts += 1; if (nPuts <= 2) return j({ ok: false, code: 'NC_WEBDAV_V2_PUT_NC_STATUS', error: 'the Nextcloud rejected the put (HTTP 423)' }); stored = Buffer.from(b.dataBase64, 'base64'); etag = 'e2'; return j({ ok: true, result: { status: 204 } }); }
    return j({ ok: false });
  };
  const source = createNcWebdavV2Source({ brokerUrl: 'http://127.0.0.1:3420/api/euro-broker', fetchImpl, readToken: () => 't' });
  const c = clock();
  const r = await restoreLinkedImagesAfterWrite({ source, fileId: '77', preBytes: PRE, persistenceState: 'FORCESAVE_CONFIRMED', ...c });
  assert.equal(r.status, 'RESTORED'); assert.equal(r.attempts, 3); assert.deepEqual(r.statuses, [423, 423, 200]); assert.equal(nPuts, 3);
  assert.match(readZipEntries(stored).get('word/document.xml').toString(), /r:link="rA"/);
});

test('U2c: the read-back requires a CLEAN package -- a stored package with a NEW orphan media part (a leftover of the embedding) is NOT_RESTORED READBACK_PACKAGE_NOT_CLEAN, never RESTORED; the same package WITHOUT the leftover is RESTORED', async () => {
  const withStray = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png'), int('rId9', 'media/2.png')), 'word/media/1.png': PNG, 'word/media/2.png': PNG, 'word/media/stray.png': PNG });
  const bad = await run(fakeSource({ stored: withStray }));
  assert.equal(bad.status, 'NOT_RESTORED'); assert.equal(bad.code, 'READBACK_PACKAGE_NOT_CLEAN'); assert.match(bad.reason, /orphan media part\(s\) \[word\/media\/stray\.png\]/);
  const good = await run(fakeSource());
  assert.equal(good.status, 'RESTORED'); assert.deepEqual(good.removedFallbacks, []);
});
test('U2c: an orphan the PRE-write package already had is not held against the restore (only NEW leftovers count)', async () => {
  const pre = pkg({ 'word/document.xml': doc('r:link="rA"', 'r:link="rB"'), 'word/_rels/document.xml.rels': rels(ext('rA', 'https://e.invalid/a.png'), ext('rB', 'https://e.invalid/b.png')), 'word/media/old-orphan.png': PNG });
  const post = pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png'), int('rId9', 'media/2.png')), 'word/media/1.png': PNG, 'word/media/2.png': PNG, 'word/media/old-orphan.png': PNG });
  const r = await run(fakeSource({ stored: post }), { preBytes: pre });
  assert.equal(r.status, 'RESTORED');
});
