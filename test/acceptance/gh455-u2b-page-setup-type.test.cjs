'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #455 U2b offline acceptance: set_page_setup `type` -- the break type of an EXISTING section (OOXML w:type of THAT section = how it BEGINS) -- through the TARGET path on the fake transport (the fake
 * models SetType on the ADDRESSED section only, as the LIVE U1b probe measured). Same shape as docx-w11-page-setup.test.cjs.
 */
const paragraphs = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }];
const store = sections => createStore(paragraphs(), { doc: { sections } });
const secs3 = (types = ['nextPage', 'nextPage', 'nextPage']) => types.map(type => ({ type }));
async function run(s, task, script = {}) {
  let t = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'u2b', steps });
const sps = (fields, index, of = 3) => ({ intent: 'set_page_setup', section: { index, of }, ...fields });
const typesOf = s => s.durableDoc.sections.map(q => q.type);
const reason = (x, i = 0) => { const e = x.appliedOperations[i].evidence; return (e && e.evidence && e.evidence.reason) || (e && e.reason); };

test('type: the MIDDLE section takes `continuous`, every other section keeps its own type; the retry is SATISFIED with 0 writes', async () => {
  const s = store(secs3(['nextPage', 'evenPage', 'oddPage']));
  const first = await run(s, task(sps({ type: 'continuous' }, 1)));
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(first.x.appliedOperations[0].status, OPERATION_STATUS.APPLIED);
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS') && first.x.preservationVerification.every(v => v.verdict === 'PASS') && first.x.wholeTaskVerification.verdict === 'PASS');
  assert.deepEqual(typesOf(s), ['nextPage', 'continuous', 'oddPage']);
  const second = await run(s, task(sps({ type: 'continuous' }, 1)));
  assert.equal(second.result.ok, true);
  assert.equal(second.x.appliedOperations[0].status, OPERATION_STATUS.SATISFIED);
  assert.deepEqual([second.m.writes, second.m.commands, second.driver.calls.forceSave], [0, 0, 0]);
});

test('type: the FIRST and the FINAL section, and every one of the four values (the round trip back to nextPage included)', async () => {
  for (const [index, type] of [[0, 'evenPage'], [2, 'oddPage'], [1, 'continuous'], [1, 'nextPage']]) {
    const s = store(secs3(['nextPage', 'nextPage', 'nextPage']));
    const before = typesOf(s).slice();
    const r = await run(s, task(sps({ type }, index)));
    assert.equal(r.result.editOk, true, `${index}/${type}: ${JSON.stringify(r.x.appliedOperations.map(e => [e.status, e.evidence]))}`);
    const want = before.slice(); want[index] = type;
    assert.deepEqual(typesOf(s), want, `${index}/${type}`);
  }
});

test('type + another field in ONE step: both land, the section count and the body are unchanged', async () => {
  const s = store(secs3());
  const r = await run(s, task(sps({ type: 'oddPage', startPageNumber: 7 }, 2)));
  assert.equal(r.result.editOk, true, JSON.stringify(r.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(s.durableDoc.sections[2].startPageNumber, 7);
  assert.deepEqual(typesOf(s), ['nextPage', 'nextPage', 'oddPage']);
  assert.deepEqual(s.durable.map(p => p.text), ['Body heading', 'Body first.']);
});

test('REFUSED before dispatch: an invalid value (the engine would swallow it), a non-string, and an unknown field -- the document is untouched', async () => {
  for (const bad of ['zzz', 'NextPage', 'next', 1, null, '']) {
    const p = planOperations(task(sps({ type: bad }, 1)));
    assert.equal(p.ok, false, JSON.stringify(bad));
    assert.match(JSON.stringify(p), /type must be one of nextPage \| evenPage \| oddPage \| continuous/, JSON.stringify(bad));
  }
  const s = store(secs3());
  const r = await run(s, task(sps({ type: 'zzz' }, 1)));
  assert.equal(r.result.ok, false); assert.equal(r.m.writes, 0); assert.deepEqual(typesOf(s), ['nextPage', 'nextPage', 'nextPage']);
  assert.equal(planOperations(task({ ...sps({ type: 'continuous' }, 1), kind: 'x' })).ok, false, 'an unknown field stays refused');
});

test('FAIL_CLOSED: a wrong live section count (descriptor `of`) and an UNREADABLE current type (the real driver\'s unread gap) are named, nothing is written', async () => {
  const s = store(secs3());
  const wrongOf = await run(s, task(sps({ type: 'continuous' }, 1, 2)));
  assert.equal(wrongOf.x.appliedOperations[0].status === OPERATION_STATUS.APPLIED, false);
  assert.equal(wrongOf.m.writes, 0);
  const noType = store([{}, {}, {}]);   // the fixture names no type: the observation carries none
  const r = await run(noType, task(sps({ type: 'continuous' }, 1)));
  assert.equal(r.x.appliedOperations[0].status === OPERATION_STATUS.APPLIED, false);
  assert.match(String(reason(r.x)), /page-setup-field-unobservable:type/);
  assert.equal(r.m.writes, 0);
});

test('NEG. CONTROL (RED): a write that ALSO moves ANOTHER section\'s type is caught by the preservation check (never a PASS)', async () => {
  const s = store(secs3(['nextPage', 'continuous', 'nextPage']));
  const r = await run(s, task(sps({ type: 'oddPage' }, 2)), { fault: 'ps-type-other-section' });
  assert.notEqual(r.result.editOk, true, 'collateral on another section must not be reported as a success');
  assert.ok(r.x.preservationVerification.some(v => v.verdict !== 'PASS'), JSON.stringify(r.x.preservationVerification));
});

test('NEG. CONTROL (RED): a write that did not take (the engine ignored SetType) is not APPLIED-and-OK', async () => {
  const s = store(secs3());
  const r = await run(s, task(sps({ type: 'continuous' }, 1)), { fault: 'ignore' });
  assert.notEqual(r.result.editOk, true);
  assert.deepEqual(typesOf(s), ['nextPage', 'nextPage', 'nextPage']);
});
