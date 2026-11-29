'use strict';
// R3b U3: the DOCX WRITE tool no longer loads the XLSX WRITE implementation. Measured in a fresh process over the
// whole transitive graph, not by reading the import list: loading docx-write-tools.cjs and validating an allowlisted
// DOCX step loads neither write-tools.cjs nor any XLSX adapter. The cross-format refusal (an XLSX intent sent to the
// DOCX tool) still names it correctly -- that refusal is the one path that consults the XLSX intent catalogue, and it
// doubles as the positive control that the probe can see an XLSX module load at all.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const path = require('node:path');
const root = path.resolve(__dirname, '../..');

const probe = body => {
  const code = `const d=require('./src/server/docx-write-tools.cjs');const seen=()=>{const c=Object.keys(require.cache);return{writeTools:c.some(p=>p.endsWith('/src/server/write-tools.cjs')),xlsx:c.filter(p=>p.includes('/src/adapters/xlsx/')).length};};${body}`;
  const r = cp.spawnSync(process.execPath, ['-e', code], { cwd: root, encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  return JSON.parse(r.stdout);
};

test('R3b U3: loading the DOCX WRITE tool loads no XLSX WRITE implementation and no XLSX adapter', () => {
  assert.deepEqual(probe('process.stdout.write(JSON.stringify(seen()));'), { writeTools: false, xlsx: 0 });
});

test('R3b U3: validating an allowlisted DOCX step stays free of the XLSX graph', () => {
  const out = probe("const w=require('./src/server/docx-write-allowlist.cjs').DOCX_WRITE_ALLOWLIST;const r=d.validateDocxWriteRequest({fileId:'1',task:{steps:[{intent:w[0]}]}});process.stdout.write(JSON.stringify({code:r.code||null,...seen()}));");
  assert.equal(out.writeTools, false);
  assert.equal(out.xlsx, 0);
  assert.notEqual(out.code, 'REFUSED_CROSS_FORMAT');
});

test('R3b U3: the cross-format refusal is unchanged, and the probe sees the XLSX catalogue it consults (positive control)', () => {
  const out = probe("const r=d.validateDocxWriteRequest({fileId:'1',task:{steps:[{intent:'write_range'}]}});process.stdout.write(JSON.stringify({code:r.code,reason:r.reason,...seen()}));");
  assert.equal(out.code, 'REFUSED_CROSS_FORMAT');
  assert.equal(out.reason, 'step 0: write_range is an XLSX intent (this is the DOCX WRITE tool)');
  assert.ok(out.xlsx > 0, 'the probe must be able to see an XLSX module load');
  assert.equal(out.writeTools, false);
});

test('R3b U3: the DOCX WRITE tool takes its shared primitives from the shared modules, the same objects write-tools.cjs re-exports', () => {
  // R3b U8: the DOCX WRITE tool is four modules now -- the guard reads every one of them
  for (const f of ['docx-write-tools.cjs', 'docx-write-contract.cjs', 'docx-write-verify.cjs', 'docx-write-execution.cjs']) {
    const src = require('node:fs').readFileSync(path.join(root, 'src/server', f), 'utf8');
    assert.doesNotMatch(src, /require\(\s*['"]\.\/write-tools\.cjs['"]\s*\)/, f);
    assert.doesNotMatch(src, /\bW\./, f);
  }
  const write = require('../../src/server/write-tools.cjs');
  const shared = { ...require('../../src/server/write-contract.cjs'), ...require('../../src/server/write-result.cjs'), ...require('../../src/server/write-session.cjs') };
  for (const name of ['check', 'refuse', 'checkNamesDeep', 'toExecutorTask', 'MAX_STEPS', 'FILE_ID', 'ID', 'TASK_SCHEMA_KEYS', 'LINK_URL_PATTERN', 'mapExecutionResult', 'applyStoredContentVerify', 'WRITE_ERRORS', 'timingOf', 'productWriteDriver', 'warmSessionOptions', 'awaitKeyRotation']) {
    assert.strictEqual(write[name], shared[name], name);
  }
  assert.strictEqual(write.DOCX_WRITE_ALLOWLIST, require('../../src/server/docx-write-allowlist.cjs').DOCX_WRITE_ALLOWLIST);
});
