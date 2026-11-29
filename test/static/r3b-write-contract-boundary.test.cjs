'use strict';
// R3b U1: the format-neutral WRITE contract primitives live in write-contract.cjs. The legacy surfaces
// (write-tools.cjs, and through it docx-write-tools.cjs) must hand out the SAME objects, and the shared module
// must not pull in a WRITE implementation or a format adapter.
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const path = require('node:path');
const root = path.resolve(__dirname, '../..');
const contract = require('../../src/server/write-contract.cjs');
const write = require('../../src/server/write-tools.cjs');
const readContract = require('../../src/server/read-contract.cjs');
const readTools = require('../../src/server/read-tools.cjs');

const SHARED = ['MAX_STEPS', 'ID', 'WS_NON_C0', 'LINK_URL_PATTERN', 'check', 'refuse', 'ROUTE_FIELDS', 'checkNamesDeep', 'TASK_SCHEMA_KEYS', 'FILE_ID', 'toExecutorTask'];

test('R3b U1: every legacy write-tools export of a contract primitive is the shared object itself', () => {
  for (const name of SHARED) {
    assert.ok(Object.prototype.hasOwnProperty.call(contract, name), name);
    assert.strictEqual(write[name], contract[name], name);
  }
});

test('R3b U1: the shared contract module loads neither a WRITE implementation nor a format adapter', () => {
  const code = "require('./src/server/write-contract.cjs');process.stdout.write(JSON.stringify(Object.keys(require.cache).filter(p=>p.includes('/src/')).map(p=>p.split('/src/')[1])));";
  const r = cp.spawnSync(process.execPath, ['-e', code], { cwd: root, encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  const files = JSON.parse(r.stdout);
  assert.ok(files.includes('server/write-contract.cjs'));
  assert.deepEqual(files.filter(p => p.includes('adapters/')), []);
  assert.deepEqual(files.filter(p => /server\/(docx-)?write-tools\.cjs$/.test(p) || /server\/read-tools\.cjs$/.test(p)), []);
});

test('R3b U1: the security walk refuses with the SAME credential / requester field sets the READ contract uses', () => {
  // a field named by each set at depth, through the shared walk: the exact refusal code and path
  const cred = [...readContract.CREDENTIAL_FIELDS][0];
  const req = [...readContract.REQUESTER_FIELDS][0];
  assert.strictEqual(readTools.CREDENTIAL_FIELDS, readContract.CREDENTIAL_FIELDS);
  assert.deepEqual({ ...contract.checkNamesDeep({ task: { steps: [{ [cred]: 1 }] } }, 'args') }, { ok: false, stage: 'PRE_DISPATCH', code: 'CREDENTIAL_FIELD', reason: `credential-like field refused: args.task.steps[0].${cred}`, dispatched: false, wholeTask: true, path: `args.task.steps[0].${cred}` });
  assert.equal(contract.checkNamesDeep({ a: { [req]: 1 } }, 'args').code, 'REQUESTER_OVERRIDE');
  assert.equal(contract.checkNamesDeep({ a: [{ Broker_URL: 1 }] }, 'args').code, 'ROUTE_OVERRIDE');
  assert.equal(contract.checkNamesDeep({ a: [{ text: 'x' }] }, 'args'), null);
});
