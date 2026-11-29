'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { xlsxAdapter, planOperations, liveScope } = require('../../src/adapters/xlsx/adapter.cjs');
const validation = require('../../src/adapters/xlsx/families/validation.cjs');
const { createStore, createFakeXlsxDriver } = require('../fakes/fake-xlsx-driver.cjs');

/**
 * GH #432 (alice's own live finding #250022; a maintainer's LIVE reproduction + U1 measurement on prod,
 * card an internal branch): `listRule()` handed the
 * bridge a MANUALLY quoted formula1 (`"${literal}"`) -- the bridge's own Validation.Add() already
 * quotes a list-type formula1 for its own OOXML storage (U1, LIVE, direct engine call: Add(...,
 * 'a,b,c') stores the CORRECT, single-quoted `<xm:f>"a,b,c"</xm:f>`), so the manual quoting on top
 * of that doubled it: the stored rule read `"""a,b,c"""`, breaking 10 real-world files.
 * U1's own second finding: GetFormula1() does NOT normalize -- it returns exactly what was
 * written, in-session and after a reopen alike. That is why the OLD, broken code satisfied
 * itself: it wrote the quoted literal, and later read the SAME quoted literal back, matching its
 * own (also quoted) `want.formula1` -- `replace:true` on an ALREADY-broken rule was always
 * SATISFIED, never repairing it. This file is the dedicated regression test for the fix
 * (`listRule()`'s formula1 is now the bare literal) -- test (b)/(c) below are this card's own U2
 * points (b)/(c), modeled on gh96-set-validation-replace.test.cjs's own run()/rule()/book()/set().
 */

const book = () => [{ name: 'V', cells: { B2: { v: 'x' }, B3: { v: 'y' }, B4: { v: 'z' }, B5: { v: 'w' } } }];
const set = (range = 'B2:B5', extra = {}) => ({ id: 'gh432', steps: [{ intent: 'set_validation', sheet: 'V', range, type: 'list', alertStyle: 'stop', items: ['a', 'b'], ...extra }] });
const rule = (range, f1) => ({ kind: 'validation', type: 1, range, formula: f1, formula2: '', api: { type: 'xlValidateList', alertStyle: 'xlValidAlertStop', operator: 'xlBetween' } });

async function run(store, t, script = {}) {
  let n = 0;
  const driver = createFakeXlsxDriver(store, script);
  const options = { driver, fileId: 'disposable', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, xlsxAdapter, createExecutor(t, { observation: { live: liveScope(t) } }));
  return { result, driver, m: result.metrics };
}
const rules = store => store.durable.find(s => s.name === 'V').rules || [];

// ---- (a): listRule's own formula1 output is now the bare literal, never quoted ------------------

const step = (over = {}) => ({ intent: 'set_validation', id: 's', sheet: 'V', range: 'B2:B5', type: 'list', alertStyle: 'stop', ...over });

test('(a) listRule: formula1 for type list + items is the bare, comma-joined literal -- NOT manually quoted (the bridge does its own OOXML quoting)', () => {
  const r = validation.plan(step({ items: ['a', 'b', 'c'] }), 0);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.operation.want.formula1, 'a,b,c');
});

test('(a) NEG. KONTROLL: listRange stays untouched -- formula1 is still "=" + the absolute range, never quoted either way', () => {
  const r = validation.plan(step({ listRange: 'Z1:Z2' }), 0);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.operation.want.formula1, '=$Z$1:$Z$2');
});

// ---- (b): an EXISTING, pre-fix-broken rule ('"a,b"') is recognized as DIFFERENT -- replace:true repairs it ----

test('(b) replace:true over the TODAY-BROKEN stored shape (\'"a,b"\') -- NOT SATISFIED, APPLIED (Delete+Add), the stored rule is repaired to the bare literal', async () => {
  const b = book();
  b[0].rules = [rule('B2:B5', '"a,b"')]; // the EXACT shape GH #432 left behind in the 10 affected files
  const store = createStore(b);
  const { result, driver } = await run(store, set('B2:B5', { replace: true }));
  assert.equal(result.ok, true, JSON.stringify(result.execution.appliedOperations[0].evidence));
  assert.equal(result.execution.appliedOperations[0].status, OPERATION_STATUS.APPLIED, 'a broken existing rule must never read as SATISFIED -- that was GH #432 itself');
  assert.ok(driver.calls.dispatch > 0, 'the repair must actually dispatch a write, not silently pass');
  assert.deepEqual(rules(store).map(r => [r.range, r.formula]), [['B2:B5', 'a,b']], 'the repaired, stored rule carries the bare literal, never re-quoted');
  // a repeated replace:true is now SATISFIED (the repair landed): this is the 10-file release's own retry shape.
  const retry = await run(store, set('B2:B5', { replace: true }));
  assert.equal(retry.result.execution.appliedOperations[0].status, OPERATION_STATUS.SATISFIED);
  assert.equal(retry.m.commands, 0);
});

// ---- (c) NEG. KONTROLL: a CORRECT existing rule ('a,b') is SATISFIED -- proves (b) is not vacuously always-APPLY ----

test('(c) NEG. KONTROLL: replace:true over an ALREADY-CORRECT stored rule (\'a,b\', bare) -- SATISFIED, 0 dispatch, nothing rewritten', async () => {
  const b = book();
  b[0].rules = [rule('B2:B5', 'a,b')]; // the post-fix, correct shape
  const store = createStore(b);
  const { result, driver } = await run(store, set('B2:B5', { replace: true }));
  assert.equal(result.ok, true, JSON.stringify(result.execution.appliedOperations[0].evidence));
  assert.equal(result.execution.appliedOperations[0].status, OPERATION_STATUS.SATISFIED);
  assert.equal(driver.calls.dispatch, 0, 'an already-correct rule must not be gratuitously rewritten');
  assert.deepEqual(rules(store).map(r => [r.range, r.formula]), [['B2:B5', 'a,b']]);
});

// ---- the SAME distinction without `replace` at all: the plain refusal path must also tell them apart ----

test('without replace: a broken-stored (\'"a,b"\') exact rule refuses as exists-different (0 dispatch); a correct-stored (\'a,b\') one is SATISFIED', async () => {
  const broken = book(); broken[0].rules = [rule('B2:B5', '"a,b"')];
  const { result: r1, driver: d1 } = await run(createStore(broken), set('B2:B5'));
  assert.equal(r1.ok, false);
  assert.equal(d1.calls.dispatch, 0);
  assert.match(r1.execution.appliedOperations[0].evidence.evidence.reason, /xlsx-validation-exists-different/);

  const good = book(); good[0].rules = [rule('B2:B5', 'a,b')];
  const { result: r2 } = await run(createStore(good), set('B2:B5'));
  assert.equal(r2.ok, true, JSON.stringify(r2.execution.appliedOperations[0].evidence));
  assert.equal(r2.execution.appliedOperations[0].status, OPERATION_STATUS.SATISFIED);
});
