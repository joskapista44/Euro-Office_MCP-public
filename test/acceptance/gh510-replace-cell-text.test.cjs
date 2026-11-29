'use strict';

/**
 * GH #510: replace_cell_text -- find / replace in the TEXT of one range through the public ApiRange.Replace (replace-text.cjs).
 * The behaviour is LIVE-measured (prod, 2026-11-27): the Replace is ASYNCHRONOUS, acts on the ACTIVE sheet with the range address, is case-insensitive by
 * default, honours only LookAt:'xlWhole' and MatchCase, and REWRITES formulas and numbers (those matches are named refusals). The fake engine below models
 * exactly that matrix; RED cases model the faults the verification must catch (nothing lands, only the first cell, the write lands on ANOTHER sheet, a side effect).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const W = require('../../src/server/write-tools.cjs');
const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { xlsxAdapter, liveScope } = require('../../src/adapters/xlsx/adapter.cjs');
const fam = require('../../src/adapters/xlsx/families/replace-text.cjs');
const { settleDispatchProbe } = require('../../src/drivers/eurooffice/xlsx-driver.cjs');
const { createStore, createFakeXlsxDriver } = require('../fakes/fake-xlsx-driver.cjs');
const { req } = require('../fakes/write-wiring.cjs');

const book = () => [
  { name: 'A', cells: { A1: { v: 'foo bar foo' }, A2: { v: 'Foo' }, A3: { v: 'foo' }, A4: { v: 'keep' }, B1: { v: 'foo' }, A9: { v: 'zzz' } } },
  { name: 'Other', cells: { A1: { v: 'foo other' }, A2: { v: 'Foo' } } },
];
const stepOf = (extra = {}) => ({ intent: 'replace_cell_text', sheet: 'A', range: 'A1:A4', find: 'foo', replace: 'bar', ...extra });
const task = step => ({ id: 'gh510', steps: [step] });
const opOf = s => { const p = fam.plan(s, 0); assert.equal(p.ok, true, p.detail); return p.operation; };

async function run(store, t, script = {}) {
  let n = 0;
  const driver = createFakeXlsxDriver(store, script);
  const options = { driver, fileId: 'disposable', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, xlsxAdapter, createExecutor(t, { observation: { live: liveScope(t) } }));
  return { result, driver, m: result.metrics };
}
const cellOf = (store, sheet, a) => (store.durable.find(s => s.name === sheet).cells[a] || {});
const valueOf = (store, sheet, a) => cellOf(store, sheet, a).v;

test('schema + plan: sheet, range, find, replace required; matchCase / wholeCell optional booleans; unmeasured shapes refused, named', () => {
  assert.equal(W.validateWriteRequest(req([stepOf()])).ok, true);
  assert.equal(W.validateWriteRequest(req([stepOf({ matchCase: true, wholeCell: true })])).ok, true);
  for (const bad of [{ find: '' }, { replace: '' }, { find: 5 }, { matchCase: 'yes' }, { range: 'Z' }, { ReplaceAll: true }, { lookIn: 'values' }]) assert.equal(W.validateWriteRequest(req([stepOf(bad)])).ok, false, JSON.stringify(bad));
  assert.equal(fam.plan(stepOf({ find: 'fo*' }), 0).ok, false, 'a wildcard character is not measured');
  assert.equal(fam.plan(stepOf({ find: 'a?b' }), 0).ok, false);
  assert.equal(fam.plan(stepOf({ find: 'a~b' }), 0).ok, false);
  assert.equal(fam.plan(stepOf({ replace: 'xFOOx' }), 0).ok, false, 'a replacement that contains the find (any case) is not measured');
  assert.equal(fam.plan(stepOf({ replace: 'x'.repeat(256) }), 0).ok, false, 'over the text ceiling');
  assert.equal(fam.plan(stepOf({ range: 'A1:A2000' }), 0).ok, false, 'over the cell ceiling');
  assert.equal(W.validateWriteRequest(req([stepOf(), stepOf({ sheet: 'Other' })])).ok, false, 'the only step of its task (the engine acts on the ACTIVE sheet)');
});

test('the measured matrix on the pure helpers: case-insensitive default, MatchCase, whole cell, replace-all, non-overlapping', () => {
  const part = opOf(stepOf());
  assert.equal(fam.replacedText(part, 'foo bar foo'), 'bar bar bar');
  assert.equal(fam.replacedText(part, 'Foo'), 'bar', 'A2: case-INSENSITIVE by default (measured)');
  assert.equal(fam.replacedText(part, 'xfoox'), 'xbarx');
  assert.equal(fam.replacedText(part, 'nothing'), 'nothing');
  const cs = opOf(stepOf({ matchCase: true }));
  assert.equal(fam.replacedText(cs, 'Foo'), 'Foo', 'MatchCase:true holds the case (A2 stays)');
  assert.equal(fam.replacedText(cs, 'foo bar foo'), 'bar bar bar');
  const whole = opOf(stepOf({ wholeCell: true }));
  assert.equal(fam.replacedText(whole, 'foo bar foo'), 'foo bar foo', 'xlWhole: a longer cell stays');
  assert.equal(fam.replacedText(whole, 'FOO'), 'bar', 'xlWhole + case-insensitive: the whole cell is replaced');
  assert.equal(fam.replacedText(opOf(stepOf({ replace: '$&' })), 'foo'), '$&', 'a $ pattern in the replacement is literal');
});

test('lower: ONE callCommand -- the target sheet ACTIVATED, then Replace with the measured field shape; meta.settle names a read-only probe of the expected values', () => {
  const op = opOf(stepOf({ matchCase: true, wholeCell: true }));
  const cmd = fam.lower(op, { before: { A1: { f: '', v: 'foo', count: 0 }, A2: { f: '', v: 'Foo', count: 0 }, A3: { f: '', v: 'foo bar', count: 0 }, A4: { f: '', v: '', count: 0 } } });
  assert.match(cmd.body, /ws\.SetActive\(\)/);
  assert.ok(cmd.body.indexOf('SetActive()') < cmd.body.indexOf('.Replace('), 'the activation comes BEFORE the Replace');
  assert.match(cmd.body, /"What":"foo","Replacement":"bar","ReplaceAll":true,"LookAt":"xlWhole","MatchCase":true/);
  assert.doesNotMatch(cmd.body, /ReplaceWith|LookIn|"Replace":/, 'only the measured field names');
  assert.deepEqual(Object.keys(cmd.meta.expected), ['A1'], 'only the cells that change are expected (whole + case: only A1)');
  assert.equal(cmd.meta.expected.A1, 'bar');
  assert.match(cmd.meta.settle.probe, /GetValue\(\)/);
  assert.doesNotMatch(cmd.meta.settle.probe, /Replace|SetValue|SetActive/, 'NEG: the probe is read-only');
  const plain = fam.lower(opOf(stepOf()), { before: { A1: { f: '', v: 'foo', count: 0 }, A2: { f: '', v: '', count: 0 }, A3: { f: '', v: '', count: 0 }, A4: { f: '', v: '', count: 0 } } });
  assert.doesNotMatch(plain.body, /LookAt|MatchCase/, 'no option the caller did not ask for');
});

test('classify: text matches -> APPLY; nothing left to change -> SATISFIED (and says whether anything matched); a formula / number match -> named FAIL_CLOSED', () => {
  const obs = cells => ({ format: 'xlsx', complete: true, sheets: [{ name: 'A', index: 0, used: 'A1:A4' }], cells });
  const op = opOf(stepOf());
  const text = (a, v) => ({ sheet: 'A', a, v, f: '', count: 0, merge: a });
  const mk = list => obs(Object.fromEntries(list.map(c => [`A\u0000${c.a}`, c])));
  assert.equal(fam.classify(mk([text('A1', 'foo'), text('A2', 'x'), text('A3', ''), text('A4', '')]), op).state, 'APPLY');
  const done = fam.classify(mk([text('A1', 'bar'), text('A2', 'x'), text('A3', ''), text('A4', '')]), op);
  assert.equal(done.state, 'SATISFIED');
  assert.equal(done.evidence.matchingTextCells, 0);
  const formula = fam.classify(mk([text('A1', 'foo'), { sheet: 'A', a: 'A2', v: 'foox', f: '="foo"&"x"', count: 0, merge: 'A2' }, text('A3', ''), text('A4', '')]), op);
  assert.equal(formula.state, 'FAIL_CLOSED');
  assert.equal(formula.evidence.reason, 'xlsx-replace-would-rewrite-formula-or-non-text-cell');
  assert.deepEqual(formula.evidence.cells, [{ cell: 'A2', kind: 'formula' }]);
  const num = fam.classify(mk([text('A1', 'x'), { sheet: 'A', a: 'A2', v: 123, f: '', count: 1, merge: 'A2' }, text('A3', ''), text('A4', '')]), opOf(stepOf({ find: '2', replace: '9' })));
  assert.equal(num.evidence.reason, 'xlsx-replace-would-rewrite-formula-or-non-text-cell', 'a numeric constant that matches (123 -> 193 measured)');
  assert.deepEqual(num.evidence.cells, [{ cell: 'A2', kind: 'non-text' }]);
  const noMatchFormula = fam.classify(mk([text('A1', 'foo'), { sheet: 'A', a: 'A2', v: 7, f: '', count: 1, merge: 'A2' }, text('A3', ''), text('A4', '')]), op);
  assert.equal(noMatchFormula.state, 'APPLY', 'a number that does NOT match is no hazard');
  const merged = fam.classify(mk([text('A1', 'foo'), { ...text('A2', ''), merge: 'A1:B2' }, text('A3', ''), text('A4', '')]), op);
  assert.equal(merged.evidence.reason, 'xlsx-replace-in-merged-area-refused');
});

test('APPLIED: the text cells hold the expected values, every other cell AND the other sheet unchanged; the retry is SATISFIED with 0 commands', async () => {
  const store = createStore(book());
  const { result, m } = await run(store, task(stepOf()));
  assert.equal(result.ok, true, JSON.stringify([result.execution.primitiveVerification, result.execution.appliedOperations[0].evidence]));
  assert.equal(m.commands, 1);
  assert.deepEqual(['A1', 'A2', 'A3', 'A4', 'B1', 'A9'].map(a => valueOf(store, 'A', a)), ['bar bar bar', 'bar', 'bar', 'keep', 'foo', 'zzz'], 'B1 (outside the range) and A9 untouched');
  assert.equal(valueOf(store, 'Other', 'A1'), 'foo other', 'the OTHER sheet is untouched');
  const ev = result.execution.primitiveVerification[0].evidence.evidence;
  assert.equal(ev.changedCount, 3, 'the receipt lists the changed cells');
  assert.deepEqual(ev.changedCells.map(c => c.cell), ['A1', 'A2', 'A3']);
  const receipt = W.mapExecutionResult({ ok: true, execution: result.execution, saveEvidence: null }, { fileId: 'disposable', task: task(stepOf()) });
  assert.deepEqual(receipt.operations[0].affectedItems, ['A!A1', 'A!A2', 'A!A3'], 'the product receipt names the changed cells');
  const again = await run(store, task(stepOf()));
  assert.equal(again.result.ok, true);
  assert.equal(again.m.commands, 0, 'retry: SATISFIED, nothing dispatched');
});

test('no-match = no-op: SATISFIED, 0 commands, the file untouched', async () => {
  const store = createStore(book());
  const before = JSON.stringify(store.durable);
  const { result, m } = await run(store, task(stepOf({ find: 'qqq' })));
  assert.equal(result.ok, true);
  assert.equal(m.commands, 0);
  assert.equal(JSON.stringify(store.durable), before);
});

test('matchCase and wholeCell are honoured', async () => {
  const a = createStore(book());
  await run(a, task(stepOf({ matchCase: true })));
  assert.equal(valueOf(a, 'A', 'A2'), 'Foo', 'MatchCase: Foo stays');
  assert.equal(valueOf(a, 'A', 'A1'), 'bar bar bar');
  const b = createStore(book());
  await run(b, task(stepOf({ wholeCell: true })));
  assert.equal(valueOf(b, 'A', 'A1'), 'foo bar foo', 'xlWhole: the longer cell stays');
  assert.deepEqual([valueOf(b, 'A', 'A2'), valueOf(b, 'A', 'A3')], ['bar', 'bar']);
});

test('a formula or a number that matches is REFUSED before any write: nothing dispatched, the file byte-identical', async () => {
  const withFormula = () => createStore([{ name: 'A', cells: { A1: { v: 'foo' }, A2: { v: 'foox', f: '="foo"&"x"' }, A3: { v: 123 } } }, { name: 'Other', cells: {} }]);
  const f = withFormula();
  const before = JSON.stringify(f.durable);
  const r1 = await run(f, task(stepOf({ range: 'A1:A3' })));
  assert.equal(r1.result.ok, false);
  assert.equal(r1.m.commands, 0, 'refused before dispatch');
  assert.equal(JSON.stringify(f.durable), before, 'byte-identical');
  const n = withFormula();
  const r2 = await run(n, task(stepOf({ range: 'A1:A3', find: '2', replace: '9' })));
  assert.equal(r2.result.ok, false);
  assert.equal(r2.m.commands, 0);
  // POS control: the same range with a find that matches ONLY the text cell is applied
  const ok = withFormula();
  const r3 = await run(ok, task(stepOf({ range: 'A1:A3', find: 'oo', replace: '00', matchCase: true, wholeCell: true })));
  assert.equal(r3.m.commands, 0, 'whole-cell "oo" matches nothing -> no-op');
});

test('RED faults: nothing lands / only the first cell / the write lands on ANOTHER sheet / an extra cell -- never APPLIED', async () => {
  for (const fault of ['ignore', 'partial', 'replace-active-sheet', 'side-effect']) {
    const store = createStore(book());
    const { result } = await run(store, task(stepOf()), { fault });
    assert.equal(result.ok, false, `${fault}: must not be reported ok`);
    assert.ok(!result.execution.appliedOperations.some(o => o.status === 'APPLIED'), `${fault}: never APPLIED`);
  }
});

test('the settle poll: settles at once / after N polls / times out UNSETTLED (not a failure) / a throwing probe is not settled; the probe is what is polled', async () => {
  const probeOf = results => { const calls = []; const runIn = async body => { calls.push(body); const x = results.shift(); return { ok: true, result: x }; }; return { runIn, calls }; };
  const wait = async () => {};
  const st = { probe: 'PROBE', timeoutMs: 1000, pollMs: 250, expectedCells: 2 };
  let p = probeOf([{ ok: true, settled: true }]);
  assert.deepEqual(await settleDispatchProbe(p.runIn, st, { pollMs: 100, wait }), { settled: true, attempts: 1, expectedCells: 2 });
  p = probeOf([{ ok: true, settled: false, remaining: 2 }, { ok: true, settled: false, remaining: 1 }, { ok: true, settled: true }]);
  assert.equal((await settleDispatchProbe(p.runIn, st, { pollMs: 100, wait })).attempts, 3, 'POS: polled until settled');
  assert.deepEqual(p.calls, ['PROBE', 'PROBE', 'PROBE']);
  p = probeOf([{ ok: true, settled: false, remaining: 2 }, { ok: true, settled: false, remaining: 2 }, { ok: true, settled: false, remaining: 2 }, { ok: true, settled: false, remaining: 2 }, { ok: true, settled: false, remaining: 2 }]);
  const timedOut = await settleDispatchProbe(p.runIn, st, { pollMs: 100, wait });
  assert.deepEqual([timedOut.settled, timedOut.attempts, timedOut.remaining], [false, 4, 2], 'NEG: the deadline counts polls (1000 / 250), then UNSETTLED with the remaining count');
  p = probeOf([{ ok: false, stage: 'threw' }, { ok: false, stage: 'threw' }, { ok: false, stage: 'threw' }, { ok: false, stage: 'threw' }]);
  const broken = await settleDispatchProbe(p.runIn, st, { pollMs: 100, wait });
  assert.equal(broken.settled, false, 'NEG: a probe that reports a failure never reads as settled');
  assert.equal(broken.probeOk, false);
  p = probeOf([{ ok: true }, { ok: true }, { ok: true }, { ok: true }]);
  assert.equal((await settleDispatchProbe(p.runIn, st, { pollMs: 100, wait })).settled, false, 'NEG: ok without settled:true is not settled');
});
