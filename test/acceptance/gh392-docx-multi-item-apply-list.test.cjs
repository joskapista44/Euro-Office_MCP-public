'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createReadTool } = require('../../src/server/read-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

/**
 * GH #392 (DOCX PU WRITE, the #391 follow-on): several `apply_list` steps, same type and level, in
 * ONE docx_execute_task call now grow ONE list (one numbering) across their paragraphs -- the gap
 * GH #391 U4's own refusal hint named ("each call currently starts its own list"). Offline only,
 * through the REAL product endpoint (docx_execute_task), not the adapter directly -- that was
 * exactly #391 U4's own first-draft mistake (comment #ref/#ref): the adapter's continuation
 * logic (families/list.cjs annotateTask) is necessary but not sufficient, since the SERVER gate
 * (docx-write-tools.cjs SOLO_INTENTS + deleteNotAlone) used to refuse more than one apply_list step
 * per task unconditionally, before the adapter is ever reached.
 *
 * Mechanism (two independent layers, matching the two kinds of fact each one can decide):
 *   SHAPE (static, no document access)   docx-write-tools.cjs `allApplyListSameTypeLevel` -- same
 *                                         intent, same type+level opens the SOLO_INTENTS exception.
 *                                         Mixed type/level or any OTHER intent stays refused here,
 *                                         PRE_DISPATCH, before a session even opens.
 *   ADJACENCY (live, needs the document)  families/list.cjs `continuationAdjacencyRefusal`, wired
 *                                         into `classify()` AFTER the existing SATISFIED/retry check
 *                                         (so a genuinely already-merged list retries SATISFIED, 0
 *                                         writes, without ever reaching this check) and into
 *                                         adapter.cjs's NEW `preflightDecisive` hook, so a violation
 *                                         refuses the WHOLE task with 0 dispatch (not just the
 *                                         offending step) -- checked against the task's own planning
 *                                         observation, taken once, before ANY step has dispatched.
 * The whole-task "every item shares one numId" proof and the per-step SATISFIED retry were ALREADY
 * implemented (list.cjs wholeTaskChecks' own `continueFromText` branch, classify()'s own terminal-
 * match check) -- this card only had to open the gate and add the one new fact neither existing
 * layer could decide (adjacency), the SAME way the family already decides level/type/removal facts.
 */

const FILE = '1303626';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const ITEMS = ['T6 item one', 'T6 item two', 'T6 item three'];
const doc = (extra = []) => [
  { text: 'GH392 intro', props: PLAIN },
  ...ITEMS.map(text => ({ text, props: PLAIN })),
  { text: 'GH392 closing', props: PLAIN },
  ...extra,
];
const al = (text, type, level) => ({ intent: 'apply_list', selector: { text }, type, ...(level === undefined ? {} : { level }) });
const req = steps => ({ fileId: FILE, task: { steps } });

function product(script = {}, paragraphs = doc()) {
  const store = createStore(paragraphs);
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true, ...script }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });
  const read = createReadTool('docx', { configSource, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(store, {}) });
  const numbering = async () => { const r = await read.handler({ fileId: FILE, operation: 'read_numbering' }); assert.equal(r.ok, true, JSON.stringify(r)); return Object.fromEntries(r.result.items.map(i => [i.text, i.numbering])); };
  return { store, tool, numbering, writes: () => store.saves, opens: () => drivers.reduce((n, d) => n + d.calls.open, 0) };
}

// ---- positive: three adjacent paragraphs, one task, one list -------------------------------------

test('GH #392: three adjacent apply_list steps (same type+level) in ONE task -- APPLIED, ONE shared numId, retry SATISFIED 0 writes', async () => {
  const p = product();
  const r = await p.tool.handler(req(ITEMS.map(text => al(text, 'bullet', 0))));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 400));
  assert.ok(r.operations.every(o => o.status === 'APPLIED'), JSON.stringify(r.operations.map(o => o.status)));
  assert.equal(p.writes(), 1);
  const n = await p.numbering();
  const numIds = ITEMS.map(t => n[t].numId);
  assert.ok(numIds.every(id => id && id === numIds[0]), `one shared numId, got ${JSON.stringify(numIds)}`);
  assert.ok(ITEMS.every(t => n[t].type === 'bullet'), JSON.stringify(n));

  // retry: already a shared, correct-type list -> SATISFIED, 0 further writes
  const retry = await p.tool.handler(req(ITEMS.map(text => al(text, 'bullet', 0))));
  assert.equal(retry.ok, true, JSON.stringify(retry).slice(0, 400));
  assert.ok(retry.operations.every(o => o.status === 'SATISFIED'), JSON.stringify(retry.operations.map(o => o.status)));
  assert.equal(p.writes(), 1, 'the retry writes nothing more');
});

test('GH #392: works for `numbered` too, and for level > 0', async () => {
  const p = product();
  const r = await p.tool.handler(req(ITEMS.map(text => al(text, 'numbered', 2))));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 400));
  const n = await p.numbering();
  const numIds = ITEMS.map(t => n[t].numId);
  assert.ok(numIds.every(id => id && id === numIds[0]));
  assert.ok(ITEMS.every(t => n[t].type === 'numbered' && n[t].level === 2));
});

// ---- NEG. KONTROLL: mixed type/level, mixed intent -- refused PRE_DISPATCH, 0 dispatch -----------

test('NEG. KONTROLL: mixed type across the apply_list steps -- refused PRE_DISPATCH, 0 dispatch (SOLO_INTENTS, unchanged shape check)', async () => {
  const p = product();
  const steps = [al(ITEMS[0], 'bullet', 0), al(ITEMS[1], 'numbered', 0), al(ITEMS[2], 'bullet', 0)];
  const v = D.validateDocxWriteRequest(req(steps));
  assert.equal(v.ok, false);
  assert.equal(v.stage, 'PRE_DISPATCH');
  assert.equal(v.dispatched, false);
  assert.match(v.reason, /must be the only step of its task/);
  const r = await p.tool.handler(req(steps));
  assert.equal(r.ok, false);
  assert.equal(p.writes(), 0);
});

test('NEG. KONTROLL: mixed level across the apply_list steps -- refused PRE_DISPATCH, 0 dispatch', () => {
  const v = D.validateDocxWriteRequest(req([al(ITEMS[0], 'bullet', 0), al(ITEMS[1], 'bullet', 1), al(ITEMS[2], 'bullet', 0)]));
  assert.equal(v.ok, false);
  assert.equal(v.dispatched, false);
  assert.match(v.reason, /must be the only step of its task/);
});

test('NEG. KONTROLL: apply_list mixed with ANY other intent -- refused PRE_DISPATCH, 0 dispatch (unchanged pre-#392 behaviour)', async () => {
  const p = product();
  const steps = [al(ITEMS[0], 'bullet', 0), al(ITEMS[1], 'bullet', 0), { intent: 'delete_paragraph', selector: { text: 'GH392 closing', before: ITEMS[2], after: '' } }];
  const r = await p.tool.handler(req(steps));
  assert.equal(r.ok, false);
  assert.match(r.reason, /must be the only step of its task/);
  assert.equal(p.writes(), 0);
});

// ---- NEG. KONTROLL: non-adjacent paragraphs -- live-only fact, refused via preflightDecisive, 0 dispatch (whole task) ----

test('NEG. KONTROLL: non-adjacent paragraphs (same type+level, but not next to each other) -- refused, 0 dispatch for the WHOLE task, named list-continuation-not-adjacent', async () => {
  const p = product({}, doc([{ text: 'GH392 extra between', props: PLAIN }]));
  // ITEMS[0] and ITEMS[1] are adjacent; ITEMS[2] is adjacent to ITEMS[1] in THIS fixture too (doc()
  // keeps all three adjacent) -- so swap in a target from AFTER "closing" to break adjacency for
  // the chain's last link.
  const steps = [al(ITEMS[0], 'bullet', 0), al(ITEMS[1], 'bullet', 0), al('GH392 extra between', 'bullet', 0)];
  const r = await p.tool.handler(req(steps));
  assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
  assert.match(JSON.stringify(r), /list-continuation-not-adjacent/);
  assert.equal(p.writes(), 0, 'the WHOLE task is refused -- even step 1/2, which would individually have applied cleanly, dispatches nothing');
  assert.equal(r.operations.filter(o => o.status === 'APPLIED').length, 0);
});

test('NEG. KONTROLL: the FIRST continuation link itself non-adjacent -- same refusal, same 0 dispatch', async () => {
  const p = product({}, doc([{ text: 'GH392 far item', props: PLAIN }]));
  const steps = [al(ITEMS[0], 'bullet', 0), al('GH392 far item', 'bullet', 0)];
  const r = await p.tool.handler(req(steps));
  assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
  assert.match(JSON.stringify(r), /list-continuation-not-adjacent/);
  assert.equal(p.writes(), 0);
});

// ---- unit-level: continuationAdjacencyRefusal directly, both the preflight and the real-turn shape ----

test('list.cjs continuationAdjacencyRefusal: adjacent plain paragraphs (preflight shape) -> ok (null)', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const { continuationAdjacencyRefusal } = require('../../src/adapters/docx/families/list.cjs');
  const { htmlOf } = require('../fakes/fake-docx-driver.cjs');
  const d = doc();
  const primary = normalizeInventory({ html: htmlOf(d), paragraphs: d });
  assert.equal(continuationAdjacencyRefusal(primary, ITEMS[0], ITEMS[1]), null);
  assert.equal(continuationAdjacencyRefusal(primary, ITEMS[0], 'GH392 closing'), 'list-continuation-not-adjacent');
  assert.equal(continuationAdjacencyRefusal(primary, 'nope', ITEMS[1]), 'list-continuation-not-adjacent');
});

test('list.cjs continuationAdjacencyRefusal: continueFromText already merged into a list (real-turn shape) -> ok (null) when the current target is the block right after that list', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const { continuationAdjacencyRefusal } = require('../../src/adapters/docx/families/list.cjs');
  const { htmlOf } = require('../fakes/fake-docx-driver.cjs');
  const d = [
    { text: 'GH392 intro', props: PLAIN },
    { text: ITEMS[0], props: PLAIN, list: { type: 'bullet', level: 0, numId: 'n1' } },
    { text: ITEMS[1], props: PLAIN },
    { text: 'GH392 closing', props: PLAIN },
  ];
  const primary = normalizeInventory({ html: htmlOf(d), paragraphs: d });
  assert.equal(continuationAdjacencyRefusal(primary, ITEMS[0], ITEMS[1]), null);
});
