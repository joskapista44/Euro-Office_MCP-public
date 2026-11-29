'use strict';

/**
 * GH #461 + #435 U1 offline: src/server/pdf-poppler.cjs -- the argument-array / no-shell run, the named refusals (unavailable, timeout that
 * REALLY kills a child, non-zero exit), the private temp dir that is always removed. Real-poppler cases carry a NAMED skip when the host lacks poppler.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { createPoppler, TOOLS } = require('../../src/server/pdf-poppler.cjs');

const HAVE_PDFINFO = fs.existsSync('/usr/bin/pdfinfo');
const TINY_PDF = Buffer.from('%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>\nendobj\ntrailer\n<< /Size 4 /Root 1 0 R >>\n%%EOF\n', 'latin1');

/** a fake tool: an executable script in a private dir, wired through EURO_PDFINFO */
function fakeTool(body) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pdf-poppler-test-'));
  const file = path.join(dir, 'fake-tool.sh');
  fs.writeFileSync(file, `#!/bin/sh\n${body}\n`, { mode: 0o755 });
  return { dir, file, cleanup: () => fs.rmSync(dir, { recursive: true, force: true }) };
}

test('run: a tool outside the five poppler names is BAD_REQUEST and nothing is spawned', async () => {
  let spawned = 0;
  const p = createPoppler({ execFile: () => { spawned += 1; } });
  assert.equal((await p.run('rm', ['-rf', '/'])).code, 'BAD_REQUEST');
  assert.equal((await p.run('pdfinfo', 'not-an-array')).code, 'BAD_REQUEST');
  assert.equal((await p.run('pdfinfo', [1, 2])).code, 'BAD_REQUEST');
  assert.equal(spawned, 0);
  assert.deepEqual([...TOOLS], ['pdftoppm', 'pdftotext', 'pdfinfo', 'pdffonts', 'pdftohtml', 'pdftocairo', 'pdfimages']);
});

test('run: the arguments reach the child as an ARRAY (no shell): a shell metacharacter stays one literal argument', async () => {
  const t = fakeTool('printf "%s|" "$@"');
  try {
    const p = createPoppler({ env: { EURO_PDFINFO: t.file } });
    const r = await p.run('pdfinfo', ['a b', '$(id)', ';rm -rf x']);
    assert.equal(r.ok, true);
    assert.equal(r.stdout, 'a b|$(id)|;rm -rf x|');
  } finally { t.cleanup(); }
});

test('run: a missing binary is POPPLER_UNAVAILABLE, never an ok/empty answer', async () => {
  const p = createPoppler({ env: { EURO_PDFINFO: '/nonexistent/dir/pdfinfo' } });
  const r = await p.run('pdfinfo', ['x']);
  assert.equal(r.ok, false);
  assert.equal(r.code, 'POPPLER_UNAVAILABLE');
});

test('run: RED -- a child that outlives the timeout is KILLED and named RENDER_TIMEOUT (a real sleeping child, not a stub)', async () => {
  const t = fakeTool('sleep 30');
  try {
    const p = createPoppler({ env: { EURO_PDFINFO: t.file } });
    const t0 = Date.now();
    const r = await p.run('pdfinfo', [], { timeoutMs: 300 });
    assert.equal(r.code, 'RENDER_TIMEOUT');
    assert.ok(Date.now() - t0 < 5000, 'the call returned long before the child would have');
  } finally { t.cleanup(); }
});

test('run: a non-zero exit is POPPLER_FAILED with the status and a stderr excerpt (the caller maps it)', async () => {
  const t = fakeTool('echo boom >&2; exit 3');
  try {
    const r = await createPoppler({ env: { EURO_PDFINFO: t.file } }).run('pdfinfo', []);
    assert.equal(r.code, 'POPPLER_FAILED');
    assert.equal(r.status, 3);
    assert.match(r.stderr, /boom/);
  } finally { t.cleanup(); }
});

test('run: output over the cap is named POPPLER_FAILED, not a timeout', async () => {
  const p = createPoppler({ execFile: (_f, _a, _o, cb) => { const e = new Error('too much'); e.code = 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER'; e.killed = true; cb(e, '', ''); } });
  const r = await p.run('pdfinfo', []);
  assert.equal(r.code, 'POPPLER_FAILED');
  assert.match(r.reason, /cap/);
});

test('withTempPdf: the file holds the bytes, is private (0600 in a 0700 dir), and the dir is GONE after success AND after a throw', async () => {
  const p = createPoppler();
  let seen;
  await p.withTempPdf(TINY_PDF, file => { seen = file; assert.deepEqual(fs.readFileSync(file), TINY_PDF); assert.equal(fs.statSync(file).mode & 0o777, 0o600); assert.equal(fs.statSync(path.dirname(file)).mode & 0o777, 0o700); });
  assert.equal(fs.existsSync(path.dirname(seen)), false);
  await assert.rejects(p.withTempPdf(TINY_PDF, file => { seen = file; throw new Error('inside'); }), /inside/);
  assert.equal(fs.existsSync(path.dirname(seen)), false);
});

test('REAL pdfinfo on a generated PDF answers a page count', { skip: HAVE_PDFINFO ? false : 'SKIPPED: /usr/bin/pdfinfo is absent on this host (poppler not installed)' }, async () => {
  const p = createPoppler();
  const r = await p.withTempPdf(TINY_PDF, file => p.run('pdfinfo', [file]));
  assert.equal(r.ok, true);
  assert.match(r.stdout, /^Pages:\s+1$/m);
});
