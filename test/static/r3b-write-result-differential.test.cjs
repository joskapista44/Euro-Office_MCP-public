'use strict';
// R3b U2: the WRITE result / error mapping moved to write-result.cjs without changing a byte of its output.
// The golden cases (test/fixtures/r3b-write-result-golden.json) were captured on the R3a tree (ref): real inputs
// the WRITE test groups fed to mapExecutionResult / mapOpenFailure / failureOf / applyStoredContentVerify (the three
// smallest of every result class), plus synthetic branch cases (timingOf, open-failure shapes, every stored-content
// status, every tool name), each with the R3a output JSON-serialized. Both entry points must reproduce it exactly.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const result = require('../../src/server/write-result.cjs');
const write = require('../../src/server/write-tools.cjs');

const { cases } = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'r3b-write-result-golden.json'), 'utf8'));
const ser = v => { const seen = new WeakSet(); return JSON.stringify(v === undefined ? { __undefined: true } : v, (k, x) => { if (x === undefined) return { __undefined: true }; if (typeof x === 'function') return { __fn: true }; if (x && typeof x === 'object') { if (seen.has(x)) return { __cycle: true }; seen.add(x); } return x; }); };
const revive = v => JSON.parse(JSON.stringify(v), (k, x) => (x && typeof x === 'object' && x.__undefined === true ? undefined : x));
const run = (mod, c) => { try { return { ok: ser(mod[c.fn](...revive(c.args))) }; } catch (e) { return { threw: `${e && e.constructor && e.constructor.name}: ${e && e.message}` }; } };

test('R3b U2: the golden set covers every result branch the plan names', () => {
  const codes = new Set(cases.map(c => { try { return JSON.parse(c.expected.ok || 'null'); } catch { return null; } }).filter(o => o && typeof o === 'object').map(o => o.code));
  for (const code of [null, 'ACCESS_DENIED', 'TARGET_READ_ONLY', 'OPEN_FAILED', 'EXECUTION_FAILED', 'OPERATION_FAILED', 'REFUSED_PRE_MUTATION', 'STORAGE_WRITE_REJECTED', 'STORED_CONTENT_MISMATCH']) assert.ok(codes.has(code), String(code));
  const states = new Set(cases.filter(c => c.fn === 'mapExecutionResult' && c.expected.ok).map(c => { const o = JSON.parse(c.expected.ok); return o && o.persistence && o.persistence.state; }));
  for (const s of ['FORCESAVE_CONFIRMED', 'NOT_REQUIRED', 'UNCERTAIN_MAY_PERSIST', 'UNCERTAIN']) assert.ok(states.has(s), s);
  const stored = new Set(cases.filter(c => c.fn === 'applyStoredContentVerify' && c.expected.ok).map(c => { const o = JSON.parse(c.expected.ok); return o && o.persistence && o.persistence.storedContent && o.persistence.storedContent.status; }));
  for (const s of ['VERIFIED', 'MISMATCH', 'UNCERTAIN', 'NOT_APPLICABLE']) assert.ok(stored.has(s), s);
  for (const fn of ['mapExecutionResult', 'mapOpenFailure', 'failureOf', 'applyStoredContentVerify', 'timingOf']) assert.ok(cases.some(c => c.fn === fn), fn);
});

test('R3b U2: write-result.cjs reproduces every R3a output byte for byte', () => {
  for (const [i, c] of cases.entries()) assert.deepEqual(run(result, c), c.expected, `case ${i} ${c.fn}`);
});

test('R3b U2: the legacy write-tools.cjs entry point hands out the same functions and the same outputs', () => {
  for (const name of ['WRITE_ERRORS', 'BROKER_READ_ONLY', 'mapOpenFailure', 'failureOf', 'applyStoredContentVerify', 'mapExecutionResult', 'timingOf']) assert.strictEqual(write[name], result[name], name);
  for (const [i, c] of cases.entries()) assert.deepEqual(run(write, c), c.expected, `case ${i} ${c.fn}`);
});

test('R3b U2: the result module loads no WRITE implementation, no READ tool and no adapter', () => {
  const r = require('node:child_process').spawnSync(process.execPath, ['-e', "require('./src/server/write-result.cjs');process.stdout.write(JSON.stringify(Object.keys(require.cache).filter(p=>p.includes('/src/')).map(p=>p.split('/src/')[1])));"], { cwd: path.resolve(__dirname, '../..'), encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  assert.deepEqual(JSON.parse(r.stdout), ['server/write-result.cjs']);
});
