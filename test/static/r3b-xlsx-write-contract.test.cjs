'use strict';
// R3b U5: the XLSX WRITE contract lives in xlsx-write-contract.cjs; write-tools.cjs keeps the execution and re-exports
// every contract name with the same identity. The DOCX intent catalogue is loaded only by the cross-format refusal,
// so a normal XLSX call loads no DOCX module. The validation verdicts are pinned against R3a by a golden set
// (test/fixtures/r3b-write-validation-golden.json): real validateWriteRequest / validateDocxWriteRequest inputs
// recorded from the R3a WRITE test groups, the two smallest of every (tool, verdict, code, first intent) class.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname, '../..');
const contract = require('../../src/server/xlsx-write-contract.cjs');
const write = require('../../src/server/write-tools.cjs');
const docx = require('../../src/server/docx-write-tools.cjs');

test('R3b U5: write-tools.cjs re-exports every XLSX contract name with the same identity', () => {
  for (const name of ['FORMAT_RANGE_RELEASED_KEYS', 'TEMPORARY_BOUNDARY', 'STEP_SCHEMAS', 'CONSTRAINTS', 'SOLE_STEP', 'validateWriteRequest', 'inputSchema']) {
    assert.strictEqual(write[name], contract[name], name);
  }
  assert.strictEqual(require('../../src/server/read-contract.cjs').OPERATIONS, require('../../src/server/read-tools.cjs').OPERATIONS);
});

const probe = body => {
  const code = `const w=require('./src/server/write-tools.cjs');const docxLoaded=()=>Object.keys(require.cache).filter(p=>p.includes('/src/adapters/docx/')).length;${body}`;
  const r = cp.spawnSync(process.execPath, ['-e', code], { cwd: root, encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  return JSON.parse(r.stdout);
};

test('R3b U5: loading the XLSX WRITE tool and validating a released step load no DOCX module', () => {
  const out = probe("const a=docxLoaded();const v=w.validateWriteRequest({fileId:'1',task:{steps:[{intent:'write_range',sheet:'S',range:'A1',values:[[1]]}]}});process.stdout.write(JSON.stringify({a,ok:v.ok,b:docxLoaded()}));");
  assert.deepEqual(out, { a: 0, ok: true, b: 0 });
});

test('R3b U5: the cross-format refusal is unchanged and consults the DOCX catalogue lazily (positive control)', () => {
  const out = probe("const v=w.validateWriteRequest({fileId:'1',task:{steps:[{intent:'rewrite_paragraph'}]}});process.stdout.write(JSON.stringify({code:v.code,reason:v.reason,loaded:docxLoaded()}));");
  assert.equal(out.code, 'REFUSED_CROSS_FORMAT');
  assert.equal(out.reason, 'step 0: rewrite_paragraph is a DOCX intent (DOCX_WRITE_ACCEPTED is empty; docx_execute_task is withheld)');
  assert.ok(out.loaded > 0, 'the probe must be able to see the DOCX catalogue load');
});

test('R3b U5: every golden WRITE validation verdict is reproduced byte for byte (both tools, every class)', () => {
  const { cases } = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3b-write-validation-golden.json'), 'utf8'));
  const fn = { validateWriteRequest: write.validateWriteRequest, validateDocxWriteRequest: docx.validateDocxWriteRequest };
  const verdicts = new Set();
  for (const [i, c] of cases.entries()) {
    const got = JSON.stringify(fn[c.fn](...JSON.parse(JSON.stringify(c.args))));
    assert.equal(got, c.expected, `case ${i} ${c.fn}`);
    const v = JSON.parse(c.expected); verdicts.add(`${c.fn}:${v.ok ? 'ok' : v.code}`);
  }
  for (const v of ['validateWriteRequest:ok', 'validateDocxWriteRequest:ok', 'validateWriteRequest:REFUSED_COMPOSITION', 'validateWriteRequest:REFUSED_CROSS_FORMAT', 'validateDocxWriteRequest:REFUSED_CROSS_FORMAT', 'validateWriteRequest:REFUSED_TEMPORARY_BOUNDARY', 'validateWriteRequest:CREDENTIAL_FIELD', 'validateDocxWriteRequest:REQUESTER_OVERRIDE', 'validateWriteRequest:LIMIT']) assert.ok(verdicts.has(v), v);
});
