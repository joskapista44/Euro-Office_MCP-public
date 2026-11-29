'use strict';
// R3b U7: the step-intent classification (write-intent.cjs classifyIntent) and the request-validation stages
// (write-contract.cjs checkWriteEnvelope / step*Refusal / taskPlanRefusal) were extracted from intentRefusal /
// docxIntentRefusal and validateWriteRequest / validateDocxWriteRequest without changing a byte of their output.
// The golden (test/fixtures/r3b-u7-intent-validation-golden.json) was recorded on the accepted R3b U6 tree a2f1a494 by
// test/fakes/write-validation-replay.cjs: every case compares the full verdict JSON (key order kept), the validator's
// observable reads of the request (stage order) and the adapter planner calls; a second process replays the cases
// that need the reduced release allowlists (the NOT_ALLOWLISTED stage is unreachable with today's catalogues).
const test = require('node:test');
const assert = require('node:assert/strict');
const cp = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const root = path.resolve(__dirname, '..', '..');
const FIXTURE = path.join(__dirname, '..', 'fixtures', 'r3b-u7-intent-validation-golden.json');
const HELPER = path.join(__dirname, '..', 'fakes', 'write-validation-replay.cjs');
const { cases } = JSON.parse(fs.readFileSync(FIXTURE, 'utf8'));
const replay = (...flags) => {
  const r = cp.spawnSync(process.execPath, [HELPER, root, FIXTURE, ...flags], { encoding: 'utf8', maxBuffer: 256 * 1024 * 1024 });
  assert.equal(r.status, 0, r.stderr);
  return new Map(r.stdout.split('\n').filter(Boolean).map(l => { const d = JSON.parse(l); return [d.key, d]; }));
};
const verdictOf = c => { if (c.expected.res.threw) return 'THREW'; const v = JSON.parse(c.expected.res.ok); return v === null ? 'ALLOWLISTED' : v.ok ? 'OK' : v.code; };

test('R3b U7: the golden covers every intent stage, every validation code and the planner faults of both tools', () => {
  const seen = new Map();
  for (const c of cases) { const k = `${c.fn}${c.shrink ? '@shrink' : ''}`; if (!seen.has(k)) seen.set(k, new Set()); seen.get(k).add(verdictOf(c)); }
  const want = {
    intentRefusal: ['ALLOWLISTED', 'MALFORMED_TASK', 'REFUSED_TEMPORARY_BOUNDARY', 'REFUSED_CROSS_FORMAT', 'REFUSED_READ_OPERATION', 'REFUSED_UNKNOWN_INTENT'],
    'intentRefusal@shrink': ['REFUSED_NOT_ALLOWLISTED'],
    docxIntentRefusal: ['ALLOWLISTED', 'MALFORMED_TASK', 'REFUSED_CROSS_FORMAT', 'REFUSED_READ_OPERATION', 'REFUSED_UNKNOWN_INTENT'],
    'docxIntentRefusal@shrink': ['REFUSED_NOT_ALLOWLISTED'],
    validateWriteRequest: ['OK', 'INVALID_ARGS', 'CREDENTIAL_FIELD', 'REQUESTER_OVERRIDE', 'ROUTE_OVERRIDE', 'UNKNOWN_FIELD', 'MALFORMED_TASK', 'EMPTY_TASK', 'LIMIT',
      'REFUSED_TEMPORARY_BOUNDARY', 'REFUSED_CROSS_FORMAT', 'REFUSED_READ_OPERATION', 'REFUSED_UNKNOWN_INTENT', 'REFUSED_SHAPE', 'REFUSED_COMPOSITION', 'THREW'],
    validateDocxWriteRequest: ['OK', 'INVALID_ARGS', 'CREDENTIAL_FIELD', 'REQUESTER_OVERRIDE', 'ROUTE_OVERRIDE', 'UNKNOWN_FIELD', 'MALFORMED_TASK', 'EMPTY_TASK', 'LIMIT',
      'REFUSED_CROSS_FORMAT', 'REFUSED_READ_OPERATION', 'REFUSED_UNKNOWN_INTENT', 'REFUSED_SHAPE', 'REFUSED_COMPOSITION', 'THEME_FONT_NOT_SUPPORTED', 'THREW'],
  };
  for (const [k, codes] of Object.entries(want)) for (const code of codes) assert.ok(seen.get(k) && seen.get(k).has(code), `${k} golden has no ${code}`);
  // the precedence pair the two tools order differently: a task with a bad id AND a bad verifyStoredContent
  const pair = id => cases.filter(c => c.key.includes(`env:${id}`)).map(c => [c.fn, JSON.parse(c.expected.res.ok).reason]);
  assert.deepEqual(new Map(pair('bad-id+bad-verify (order differs per tool)')), new Map([
    ['validateWriteRequest', 'task.id must match ^[A-Za-z0-9_.-]{1,64}$'], ['validateDocxWriteRequest', 'task.verifyStoredContent must be a boolean']]));
});

for (const [label, flags] of [['the current allowlists', []], ['the reduced allowlists', ['--shrink']]]) {
  test(`R3b U7: every golden case under ${label} is byte-identical to R3b U6 (verdict, request reads, planner calls)`, () => {
    const want = cases.filter(c => !!c.shrink === flags.includes('--shrink'));
    const got = replay(...flags);
    assert.equal(got.size, want.length);
    for (const c of want) {
      const g = got.get(c.key);
      assert.ok(g, `${c.key} not replayed`);
      assert.equal(g.plainEqual, true, `${c.key}: the request Proxy changed the verdict`);
      assert.equal(JSON.stringify(g.res), JSON.stringify(c.expected.res), `${c.key}: verdict differs from U6`);
      assert.deepEqual(g.trace, c.expected.trace, `${c.key}: the validator reads the request in a different order than U6`);
      const plans = Array.isArray(c.expected.plans) ? g.plans : g.plansDigest;
      assert.equal(JSON.stringify(plans), JSON.stringify(c.expected.plans), `${c.key}: planner calls differ from U6`);
    }
  });
}

test('R3b U7: the shared modules load no format adapter, no WRITE tool and no READ tool', () => {
  const code = "const before=new Set(Object.keys(require.cache));require('./src/server/write-intent.cjs');require('./src/server/write-contract.cjs');"
    + "const loaded=Object.keys(require.cache).filter(p=>!before.has(p)).map(p=>p.slice(process.cwd().length+1));process.stdout.write(JSON.stringify(loaded));";
  const r = cp.spawnSync(process.execPath, ['-e', code], { cwd: root, encoding: 'utf8' });
  assert.equal(r.status, 0, r.stderr);
  const loaded = JSON.parse(r.stdout);
  assert.deepEqual(loaded.sort(), ['src/core/execution/plan.cjs', 'src/server/read-contract.cjs', 'src/server/write-contract.cjs', 'src/server/write-intent.cjs'].sort());
});
