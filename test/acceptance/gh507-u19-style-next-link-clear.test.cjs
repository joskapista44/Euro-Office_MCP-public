'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createReadTool } = require('../../src/server/read-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');
const { lower, plan } = require('../../src/adapters/docx/families/style-definition.cjs');

/**
 * GH #507 U19: modify_style `next` / `link` = `null` -- the word /19 Bridge WRITE docx.style.nextLink.clear/v1 (owner GO
 * the owner, internal tracker/#ref; measured: the LIVE technique probe test/live/docx-gh507-style-next-link-clear-
 * technique-probe.live.cjs found CLEARS_AND_PERSISTS on both fields, #ref). Offline on the fake: the fake models the
 * Bridge clear on the /19 runtime (the ONLY one this list covers today -- nothing below it); on every earlier runtime
 * (including /5, where write/v1 is already proven) a clear is refused before any dispatch -- the two capabilities have
 * SEPARATE runtime gates, on purpose (write/v1's own semantics never change).
 */
const FILE = '1300295';
const V5 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/5';
const V19 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/19';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const cfg = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
const req = steps => ({ fileId: FILE, task: { steps } });
const STYLES = { Normal: { text: {}, paragraph: {} }, 'Body Plain': { text: {}, paragraph: {}, next: 'Heading 1', link: 'Body Char' },
  'Heading 1': { text: { bold: true }, paragraph: {} }, 'Body Char': { type: 'character', text: {}, paragraph: {} } };

function product(script = { runtime: V19 }) {
  const store = createStore([{ text: 'Body', props: PLAIN }], { doc: { styles: JSON.parse(JSON.stringify(STYLES)) } });
  const createDriver = () => createFakeDocxDriver(store, { saveObserver: true, ...script });
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const tool = D.createDocxWriteTool({ configSource: cfg, gate: createSessionGate(), runtime, createDriver });
  const read = createReadTool('docx', { configSource: cfg, loadPlaywright: () => ({ ok: true }), createDriver: () => createFakeDocxDriver(store, script) });
  const readStyle = async name => { const r = await read.handler({ fileId: FILE, operation: 'read_styles', names: [name] }); return r.result.styles[0]; };
  return { store, tool, readStyle, writes: () => store.saves };
}

test('GH #507 U19: next null -> APPLIED on /19, cleared and re-read as null; a retry is SATISFIED with 0 writes', async () => {
  const p = product();
  const r = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', next: null }]));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 600));
  assert.equal(r.operations[0].status, 'APPLIED');
  assert.equal((await p.readStyle('Body Plain')).identity.nextName, null);
  const saves = p.writes();
  const again = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', next: null }]));
  assert.equal(again.ok, true); assert.equal(again.noOp, true); assert.equal(p.writes(), saves);
});

test('GH #507 U19: link null -> BOTH sides cleared (the partner found from its OWN pre-clear link, not a caller-supplied name)', async () => {
  const p = product();
  const r = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', link: null }]));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 600));
  assert.equal((await p.readStyle('Body Plain')).identity.linkName, null);
  assert.equal((await p.readStyle('Body Char')).identity.linkName, null, 'the partner is cleared too, server-side');
  const saves = p.writes();
  const again = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', link: null }]));
  assert.equal(again.ok, true); assert.equal(again.noOp, true); assert.equal(p.writes(), saves);
});

test('GH #507 U19: next and link can mix set + clear in one call (the combined gate -- both /4 and /19 run, every other field byte-identical)', async () => {
  const p = product();
  const r = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', next: null, link: 'Body Char' }]));
  assert.equal(r.ok, true, JSON.stringify(r).slice(0, 600));
  assert.equal((await p.readStyle('Body Plain')).identity.nextName, null, 'next cleared');
  assert.equal((await p.readStyle('Body Plain')).identity.linkName, 'Body Char', 'link re-set (already was Body Char, re-set as no-change is also fine)');
});

test('GH #507 U19: on /5 (write/v1 proven, clear/v1 NOT) a clear is refused before any dispatch -- the two gates are separate', async () => {
  const p = product({ runtime: V5 });
  const r = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', next: null }]));
  assert.notEqual(r.ok, true);
  assert.match(JSON.stringify(r), /docx-style-next-link-bridge-clear-runtime-not-proven/);
  assert.equal((await p.readStyle('Body Plain')).identity.nextName, 'Heading 1', 'untouched');
  // the SET path on the SAME runtime still works -- write/v1's own gate is unaffected
  const ok = await p.tool.handler(req([{ intent: 'modify_style', name: 'Body Plain', next: 'Normal' }]));
  assert.equal(ok.ok, true);
});

test('GH #507 U19 schema / plan: a blank-string next/link is still refused (null is the ONLY clear spelling); null is accepted', async () => {
  const p = product();
  for (const step of [{ intent: 'define_style', name: 'X1', next: null }, { intent: 'modify_style', name: 'Body Plain', next: '' }]) {
    const r = await p.tool.handler(req([step]));
    assert.notEqual(r.ok, true, JSON.stringify(step));
  }
  assert.equal(plan({ intent: 'define_style', name: 'X1', next: null }, 0).ok, false, 'define_style never offers next/link, clear included');
  assert.equal(plan({ intent: 'modify_style', name: 'Body Plain', next: null }, 0).ok, true);
  assert.equal(plan({ intent: 'modify_style', name: 'Body Plain', link: null }, 0).ok, true);
});

test('GH #507 U19 command body (vm): the clear gate runs BEFORE any public setter -- a gate refusal writes nothing; a mixed set+clear call dispatches BOTH clients', () => {
  const opClear = plan({ intent: 'modify_style', name: 'Body Plain', next: null }, 0).operation;
  const cmdClear = lower(opClear, { kind: 'style_definition', name: 'Body Plain', action: 'modify', fields: opClear.fields, styleNextLinkClearBridge: true });
  assert.equal(cmdClear.meta.bridgeStyleNextLinkClear, true);
  assert.equal(cmdClear.meta.bridgeStyleNextLink, undefined, 'a pure clear never sets the write flag');
  const run = (cmd, gates) => {
    const style = { GetName: () => 'Body Plain', GetTextPr: () => null, GetParaPr: () => null };
    const ctx = { Api: { GetDocument: () => ({ GetStyle: () => style }) }, ...gates };
    const r = vm.runInNewContext(`(function(){ ${cmd.body} })()`, ctx);
    return r === undefined ? undefined : JSON.parse(JSON.stringify(r));
  };
  const refused = run(cmdClear, { __eoS19Gate: () => ({ ok: false, reason: 'PATCH_VERSION_MISMATCH' }), __eoS19Clear: () => { throw new Error('must not clear'); } });
  assert.deepEqual(refused, { ok: false, stage: 'bridge-clear-gate', reason: 'PATCH_VERSION_MISMATCH', mutation: 'NONE' });
  const ok = run(cmdClear, { __eoS19Gate: () => ({ ok: true, bridge: {} }), __eoS19Clear: (b, args) => (args.field === 'next' && args.style === 'Body Plain' && !('target' in args) ? { ok: true } : { ok: false }) });
  assert.deepEqual(ok, { ok: true });

  const opMix = plan({ intent: 'modify_style', name: 'Body Plain', next: null, link: 'Body Char' }, 0).operation;
  const cmdMix = lower(opMix, { kind: 'style_definition', name: 'Body Plain', action: 'modify', fields: opMix.fields, styleNextLinkBridge: true, styleNextLinkClearBridge: true });
  assert.equal(cmdMix.meta.bridgeStyleNextLink, true); assert.equal(cmdMix.meta.bridgeStyleNextLinkClear, true);
  const seen = [];
  const mixed = run(cmdMix, {
    __eoS4Gate: () => ({ ok: true, bridge: { tag: 's4' } }), __eoS4Write: (b, args) => { seen.push(['write', JSON.parse(JSON.stringify(args))]); return { ok: true }; },
    __eoS19Gate: () => ({ ok: true, bridge: { tag: 's19' } }), __eoS19Clear: (b, args) => { seen.push(['clear', JSON.parse(JSON.stringify(args))]); return { ok: true }; },
  });
  assert.deepEqual(mixed, { ok: true });
  assert.deepEqual(seen, [['clear', { style: 'Body Plain', field: 'next' }], ['write', { style: 'Body Plain', field: 'link', target: 'Body Char' }]]);
});
