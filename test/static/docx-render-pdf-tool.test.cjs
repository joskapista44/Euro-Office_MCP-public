'use strict';

/**
 * GH #460 U2 (internal tracker) offline: `docx_render_pdf` -- schema/request validation, the
 * fileId -> ROUTE_II -> local-write pipeline, and every fail-closed answer, against a fake
 * broker (records every call), a fake ncSource (records every readPackage call) and a real
 * throwaway folder. Mirrors test/static/document-create-tool.test.cjs's own conventions
 * (fakeBroker shape, exact-code assertions, "nothing written on failure"). The LIVE half is
 * test/live/docx-gh460-render-pdf-product.live.cjs.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { SEEDS } = require('../../src/server/document-create-seeds.cjs');
const { createDocxRenderPdfTool, validateRequest } = require('../../src/server/docx-render-pdf-tool.cjs');

const BROKER = 'http://127.0.0.1:3420/api/euro-broker';
const DOCX_BYTES = SEEDS.docx();
const PDF_BYTES = Buffer.from('%PDF-1.4\n1 0 obj<</Type/Pages/Count 1>>endobj\n2 0 obj<</Type/Page>>endobj\n');

/** a fake broker for the ds_job (convert) calls: `answers(payload)` -> { status, body }; every
 * payload is recorded. The SAME shape document-create-tool.test.cjs's own fakeBroker uses. */
function fakeBroker(answers) {
  const calls = [];
  const fetchImpl = async (url, init) => {
    const payload = JSON.parse(init.body);
    calls.push({ url, auth: init.headers.Authorization, payload });
    const a = answers(payload, calls.length);
    return { status: a.status, json: async () => a.body };
  };
  return { calls, fetchImpl };
}

/** a fake nc-webdav-v2 source: `answer(fileId)` -> { ok:true, bytes } | refusal. Every call is recorded. */
function fakeNcSource(answer) {
  const calls = [];
  return { calls, readPackage: async fileId => { calls.push(fileId); return answer(fileId); } };
}

const converted = (body = {}) => ({ status: 200, body: { ok: true, outcome: 'kesz', documentBase64: PDF_BYTES.toString('base64'), ...body } });
const tool = (broker, nc, extra = {}) => createDocxRenderPdfTool({ brokerUrl: BROKER, fetchImpl: broker.fetchImpl, readToken: () => 'tok', ncSource: nc, ...extra });
const tmp = () => fs.mkdtempSync(path.join(os.tmpdir(), 'gh460u2-'));

test('validation: bad fileId, target shape, identity key or unknown field -> BAD_REQUEST before any call', async () => {
  const b = fakeBroker(() => assert.fail('no broker call expected'));
  const nc = fakeNcSource(() => assert.fail('no ncSource call expected'));
  const t = tool(b, nc);
  const bad = [
    null, [], {}, { fileId: '1' }, { target: { path: '/tmp/a.pdf' } },
    { fileId: '', target: { path: '/tmp/a.pdf' } },
    { fileId: '1.5', target: { path: '/tmp/a.pdf' } },
    { fileId: '-1', target: { path: '/tmp/a.pdf' } },
    { fileId: 'abc', target: { path: '/tmp/a.pdf' } },
    { fileId: '1', target: { path: '/tmp/a.docx' } },
    { fileId: '1', target: { path: 'rel/a.pdf' } },
    { fileId: '1', target: '/tmp/a.pdf' },
    { fileId: '1', target: { path: '/tmp/a.pdf', uid: 'someone' } },
    { fileId: '1', target: { path: '/tmp/a.pdf', kind: 'nextcloud' } },
    { fileId: '1', target: { path: '/tmp/a.pdf' }, requester: 'x' },
  ];
  for (const args of bad) {
    const r = await t.handler(args);
    assert.equal(r.ok, false, JSON.stringify(args));
    assert.equal(r.code, 'BAD_REQUEST', JSON.stringify(args));
    assert.equal(r.stage, 'VALIDATE', JSON.stringify(args));
  }
  assert.equal(b.calls.length, 0);
  assert.equal(nc.calls.length, 0);
});

test('validateRequest: the exported function matches the handler\'s own validation (direct, schema-style check)', () => {
  assert.deepEqual(validateRequest({ fileId: '42', target: { path: '/abs/x.pdf' } }), { ok: true, fileId: '42', target: { path: '/abs/x.pdf' } });
  assert.equal(validateRequest({ fileId: '42', target: { path: '/abs/x.pdf' } }).ok, true);
  assert.equal(validateRequest(42).code, 'BAD_REQUEST');
  assert.equal(validateRequest({ fileId: '42', target: { path: '/abs/x.PDF' } }).ok, true, 'extension match is case-insensitive, like document-create-tool.cjs\'s own pathProblem');
});

test('a readable docx fileId, converted and written: pageCount, the three sha256 fields, and engine named unobservable when the DS answer carries none', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const b = fakeBroker(() => converted());
    const nc = fakeNcSource(fileId => (fileId === '7' ? { ok: true, bytes: DOCX_BYTES } : assert.fail('wrong fileId')));
    const r = await tool(b, nc).handler({ fileId: '7', target: { path: target } });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(r.fileId, '7');
    assert.deepEqual(r.target, { path: target });
    assert.equal(r.pageCount, 1);
    assert.equal(r.pageCountUnavailable, undefined);
    const crypto = require('node:crypto');
    assert.equal(r.sourceSha256, crypto.createHash('sha256').update(DOCX_BYTES).digest('hex'));
    assert.equal(r.pdfSha256, crypto.createHash('sha256').update(PDF_BYTES).digest('hex'));
    assert.equal(typeof r.normalizedSha256, 'string');
    assert.equal(r.engine, 'unobservable');
    assert.deepEqual(fs.readFileSync(target), PDF_BYTES);
    assert.equal(nc.calls.length, 1);
    assert.equal(b.calls.length, 1);
    const job = b.calls[0].payload;
    assert.equal(job.op, 'ds_job');
    assert.equal(job.returnDoc, true);
    assert.match(job.script, /builder\.OpenFile\("__DOC_URL__"\)/);
    assert.match(job.script, /SaveFile\("pdf"/);
    assert.deepEqual(Buffer.from(job.documentBase64, 'base64'), DOCX_BYTES, 'the FETCHED docx bytes are sent, not a seed');
    assert.equal(b.calls[0].auth, 'Bearer tok');
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('engine: whatever the DS answer actually names, surfaced verbatim -- never guessed when present', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const b = fakeBroker(() => converted({ engine: 'onlyoffice-ds-8.3.1' }));
    const nc = fakeNcSource(() => ({ ok: true, bytes: DOCX_BYTES }));
    const r = await tool(b, nc).handler({ fileId: '7', target: { path: target } });
    assert.equal(r.ok, true);
    assert.equal(r.engine, 'onlyoffice-ds-8.3.1');
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('FETCH: a fileId the ncSource cannot read -> its own named refusal, no broker call, nothing written', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const b = fakeBroker(() => assert.fail('no broker call expected'));
    const nc = fakeNcSource(() => ({ ok: false, code: 'NOT_FOUND', detail: 'the file was not found' }));
    const r = await tool(b, nc).handler({ fileId: '999', target: { path: target } });
    assert.equal(r.ok, false);
    assert.equal(r.stage, 'FETCH');
    assert.equal(r.code, 'NOT_FOUND');
    assert.equal(b.calls.length, 0);
    assert.equal(fs.existsSync(target), false);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('FETCH: readable bytes that are NOT a docx package -> SOURCE_NOT_DOCX, no broker call, nothing written', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const b = fakeBroker(() => assert.fail('no broker call expected'));
    const cases = [Buffer.from('not a zip at all, long enough'), SEEDS.xlsx(), SEEDS.pptx()];
    for (const bytes of cases) {
      const nc = fakeNcSource(() => ({ ok: true, bytes }));
      const r = await tool(b, nc).handler({ fileId: '7', target: { path: target } });
      assert.equal(r.ok, false, bytes.length);
      assert.equal(r.stage, 'FETCH');
      assert.equal(r.code, 'SOURCE_NOT_DOCX');
    }
    assert.equal(b.calls.length, 0);
    assert.equal(fs.existsSync(target), false);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('CONVERT: the returned bytes decide, not the job flag -- no output or non-PDF bytes fail closed; nothing is written', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const nc = () => fakeNcSource(() => ({ ok: true, bytes: DOCX_BYTES }));
    const cases = [
      [{ status: 200, body: { ok: true, outcome: 'kesz' } }, 'DS_NO_OUTPUT'],
      [{ status: 200, body: { ok: true, documentBase64: Buffer.from('NOT A PDF AT ALL').toString('base64') } }, 'DS_OUTPUT_NOT_PDF'],
      [{ status: 403, body: { code: 'EURO_BROKER_DENY_PRINCIPAL' } }, 'CONTROLLED_ACCESS_ERROR'],
      [{ status: 500, body: { code: 'EURO_BROKER_JOB_FAILED' } }, 'BROKER_UNAVAILABLE'],
    ];
    for (const [answer, code] of cases) {
      const r = await tool(fakeBroker(() => answer), nc()).handler({ fileId: '7', target: { path: target } });
      assert.equal(r.code, code, JSON.stringify(answer));
      assert.equal(r.stage, 'CONVERT');
      assert.equal(fs.existsSync(target), false);
    }
    // POS control for the SAME gate: the broker's own ok:false/kind/detail on a PDF-shaped
    // response (GH #460 U1 review #ref pt.3) is still a success -- the header decides, not the job flag.
    const r = await tool(fakeBroker(() => ({ status: 200, body: { ok: false, kind: 'ismeretlen', detail: 'not OOXML', outcome: 'ok', documentBase64: PDF_BYTES.toString('base64') } })), nc())
      .handler({ fileId: '7', target: { path: target } });
    assert.equal(r.ok, true, JSON.stringify(r));
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('WRITE: an existing target path is refused before ANY call, and never replaced even if it appears mid-run', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    fs.writeFileSync(target, 'KEEP');
    const b = fakeBroker(() => assert.fail('no broker call for an existing target'));
    const nc = fakeNcSource(() => assert.fail('no fetch for an existing target'));
    const r = await tool(b, nc).handler({ fileId: '7', target: { path: target } });
    assert.equal(r.code, 'TARGET_EXISTS');
    assert.equal(r.stage, 'VALIDATE');
    assert.equal(fs.readFileSync(target, 'utf8'), 'KEEP');

    // the race: the precheck passed, but something else created the file before the write
    fs.rmSync(target);
    const racing = fakeBroker(() => converted());
    const nc2 = fakeNcSource(() => { fs.writeFileSync(target, 'OTHER'); return { ok: true, bytes: DOCX_BYTES }; });
    const r2 = await tool(racing, nc2).handler({ fileId: '7', target: { path: target } });
    assert.equal(r2.code, 'TARGET_EXISTS');
    assert.equal(r2.stage, 'WRITE');
    assert.equal(fs.readFileSync(target, 'utf8'), 'OTHER', 'exclusive create: never replaced');
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('no token -> the real (not overridden) ncSource refuses its own fetch, no network call', async () => {
  // deliberately NOT passing an ncSource override here: the real createNcWebdavV2Source the
  // factory builds internally must ALSO see the empty token, and refuse before its own fetch --
  // a stub ncSource would bypass that check entirely, which is why every other test above
  // injects one (it is testing THIS tool's logic, not nc-webdav-v2-source.cjs's own).
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const b = fakeBroker(() => assert.fail('no call'));
    const noToken = await tool(b, null, { readToken: () => '' }).handler({ fileId: '7', target: { path: target } });
    assert.equal(noToken.code, 'CONTROLLED_ACCESS_ERROR');
    assert.equal(noToken.stage, 'FETCH');
    assert.equal(b.calls.length, 0);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('no loopback broker -> refused before any ncSource or broker call', async () => {
  const dir = tmp();
  try {
    const target = path.join(dir, 'out.pdf');
    const b = fakeBroker(() => assert.fail('no call'));
    const nc = fakeNcSource(() => assert.fail('no call'));
    const remote = await tool(b, nc, { brokerUrl: 'https://broker.example/api' }).handler({ fileId: '7', target: { path: target } });
    assert.equal(remote.code, 'BROKER_REQUEST_INVALID');
    assert.equal(remote.stage, 'FETCH');
    assert.equal(b.calls.length, 0);
    assert.equal(nc.calls.length, 0);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});
