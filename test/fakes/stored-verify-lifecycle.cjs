'use strict';

/**
 * R3b U6: the post-save stored-content verify lifecycle, driven against ONE tree root so the SAME scenarios can be
 * recorded on the accepted R3b U1-U5 tree and replayed on a later one (test/fixtures/r3b-u6-stored-verify-lifecycle-golden.json).
 *
 * Two layers, both using the tree's OWN modules and fakes:
 *   direct(root)  -- calls runStoredContentVerify (XLSX, module-private: exposed by a load-time export hook, the module
 *                    text is otherwise unchanged) and runDocxStoredContentVerify directly, with a counting clock that also
 *                    advances on every gate / driver event, so overheadMs, the number and position of now() calls, the
 *                    gate/driver call order and the forwarded driver options are all part of the recorded output.
 *   product(root) -- the real WRITE tools (createWriteTool('xlsx') / createDocxWriteTool) with the fake transports and
 *                    faults injected into the verify's own lease / driver (lease #2 / driver #2).
 */
const path = require('node:path');
const Module = require('node:module');

const FILE = '1303626';
const OLD = 'GH76 OLD paragraph.';
const NEW = 'GH76 NEW paragraph.';
const P = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const DOC = (second = OLD) => [{ text: 'Heading', level: 1, props: P }, { text: second, props: P }, { text: 'Closing.', props: P }];

// the gate a verifier sees: logs enter / track / release by lease ordinal and injects faults on one lease
function loggedGate(createSessionGate, log, f = {}) {
  const g = createSessionGate(); let k = 0;
  return {
    max: g.max, active: g.active,
    tryEnter() {
      k += 1; const me = k;
      if (f.refuseAt === me) { log(`gate.enter#${me}:refused`); return null; }
      const l = g.tryEnter(); if (!l) { log(`gate.enter#${me}:busy`); return null; }
      log(`gate.enter#${me}`);
      return {
        get driver() { return l.driver; },
        track(d) { log(`lease#${me}.track(d${d && d.__ord})`); if (f.trackThrowsAt === me) throw new Error('track boom'); l.track(d); },
        release() { log(`lease#${me}.release`); l.release(); if (f.releaseThrowsAt === me) throw new Error('release boom'); },
      };
    },
    shutdown(o) { log('gate.shutdown'); return g.shutdown(o); },
  };
}

// a driver proxy: logs every method call; `faults[name]` = throw | reject | notok | null, or `<mode>@<n>` for the n-th call only
function loggedDriver(d, ord, log, faults = {}, before = null) {
  const cnt = {};
  return new Proxy(d, { get(t, prop) {
    if (prop === '__ord') return ord;
    const v = t[prop];
    if (typeof v !== 'function') return v;
    return (...args) => {
      const name = String(prop); log(`d${ord}.${name}`);
      if (before) before(ord, name);
      cnt[name] = (cnt[name] || 0) + 1;
      let f = faults[name];
      if (typeof f === 'string' && f.includes('@')) { const [mode, at] = f.split('@'); f = cnt[name] === Number(at) ? mode : null; }
      if (f === 'throw') throw new Error(`d${ord}.${name} sync boom`);
      if (f === 'reject') return Promise.reject(new Error(`d${ord}.${name} async boom`));
      if (f === 'notok') return Promise.resolve({ ok: false, detail: `d${ord}.${name} refused` });
      if (f === 'null') return Promise.resolve(null);
      return v.apply(t, args);
    };
  } });
}
const errText = e => `${e && e.constructor && e.constructor.name}: ${e && e.message}`;

/** The two verifiers of `root`, real module scope. Must run before anything in this process requires write-tools.cjs. */
function loadVerifiers(root) {
  const target = path.join(root, 'src/server/write-tools.cjs');
  const orig = Module.prototype._compile;
  Module.prototype._compile = function compile(content, filename) {
    return orig.call(this, filename === target ? `${content}\n;module.exports.__runStoredContentVerify = runStoredContentVerify;\n` : content, filename);
  };
  try {
    const xlsx = require(target).__runStoredContentVerify;
    const docx = require(path.join(root, 'src/server/docx-write-tools.cjs')).runDocxStoredContentVerify;
    if (typeof xlsx !== 'function') throw new Error('write-tools.cjs was loaded before the export hook (require order)');
    return { xlsx, docx };
  } finally { Module.prototype._compile = orig; }
}

const DIRECT = [
  { id: 'opt-out', verify: false },
  { id: 'not-applicable', state: 'EDITOR_CLEAN' },
  { id: 'not-applicable-no-state', state: null },
  { id: 'verified' },
  { id: 'verified-no-preservation', preservation: null },
  { id: 'verified-two-targets', two: true },
  { id: 'mismatch', stored: 'other' },
  { id: 'targets-empty', noTargets: true },
  { id: 'key-not-rotated', config: 'stuck' },
  { id: 'key-config-throws', config: 'throws' },
  { id: 'lease-refused', gate: { refuseAt: 1 } },
  { id: 'track-throws', gate: { trackThrowsAt: 1 } },
  { id: 'release-throws', gate: { releaseThrowsAt: 1 } },
  { id: 'release-throws-after-open-failed', gate: { releaseThrowsAt: 1 }, faults: { open: 'notok' } },
  { id: 'create-driver-throws', createThrows: true },
  { id: 'open-notok', faults: { open: 'notok' } },
  { id: 'open-null', faults: { open: 'null' } },
  { id: 'open-throws-sync', faults: { open: 'throw' } },
  { id: 'open-rejects', faults: { open: 'reject' } },
  { id: 'read-notok', faults: { readLive: 'notok' } },
  { id: 'read-rejects', faults: { readLive: 'reject' } },
  { id: 'read-partial-second-notok', two: true, faults: { readLive: 'notok@2' } },
  // an exception inside the format-specific READ callback (readOnce itself never throws): the task's fileId getter
  // starts throwing once the verify driver has opened
  { id: 'read-callback-throws', readThrows: true },
  { id: 'read-callback-throws-and-close-rejects', readThrows: true, faults: { close: 'reject' } },
  { id: 'close-rejects', faults: { close: 'reject' } },
  { id: 'close-throws-sync', faults: { close: 'throw' } },
  { id: 'close-notok', faults: { close: 'notok' } },
  { id: 'read-rejects-and-close-rejects', faults: { readLive: 'reject', close: 'reject' } },
];

async function direct(root, verifiers = loadVerifiers(root)) {
  const R = p => require(path.join(root, p));
  const { createSessionGate } = R('src/server/session-gate.cjs');
  const X = R('test/fakes/fake-xlsx-driver.cjs');
  const Dk = R('test/fakes/fake-docx-driver.cjs');
  const W = R('test/fakes/write-wiring.cjs');
  const out = [];
  for (const format of ['xlsx', 'docx']) for (const sc of DIRECT) {
    const events = []; let c = 0;
    const log = e => { events.push(`${c}:${e}`); c += 1; };
    const now = () => { const t = c; c += 1; return t; };
    const gate = loggedGate(createSessionGate, log, sc.gate || {});
    const LP = () => ({ ok: false });
    let store;
    if (format === 'xlsx') {
      const b = W.book();
      if (!sc.stored) { b[0].cells.A1 = { v: 'hello' }; b[1].cells.B2 = { v: 'x' }; } else b[0].cells.A1 = { v: sc.stored };
      store = X.createStore(b);
    } else store = Dk.createStore(sc.stored ? DOC(OLD) : (sc.two ? [{ text: NEW, props: P }, { text: 'Closing two.', props: P }] : DOC(NEW)));
    const createDriver = (fmt, opts) => {
      log(`createDriver(${fmt}){${Object.keys(opts || {}).sort().join(',')}} t=${opts && opts.timeoutMs}/${opts && opts.commandTimeoutMs} cfg=${opts && opts.configSource === cs} lp=${opts && opts.loadPlaywright === LP}`);
      if (sc.createThrows) throw new Error('createDriver boom');
      const d = fmt === 'xlsx' ? X.createFakeXlsxDriver(store, {}) : Dk.createFakeDocxDriver(store, {});
      return loggedDriver(d, 1, log, sc.faults || {});
    };
    const cs = { kind: 'BROKER', async getEditorConfig() { log('cfg'); if (sc.config === 'throws') throw new Error('cfg down'); return { document: { key: sc.config === 'stuck' ? 'K1' : 'K2' } }; } };
    const xsteps = sc.noTargets ? [{ intent: 'format_range', id: 'f', sheet: 'Budget', range: 'A1', format: { fill: '#FFC000' } }]
      : [{ intent: 'write_range', id: 's', sheet: 'Budget', range: 'A1:A1', values: [['hello']] }, ...(sc.two ? [{ intent: 'write_range', id: 's2', sheet: 'K', range: 'B2:B2', values: [['x']] }] : [])];
    const dsteps = sc.noTargets ? [{ intent: 'delete_paragraph', selector: { text: 'Closing.' } }]
      : [{ intent: 'rewrite_paragraph', selector: { text: OLD }, text: NEW }, ...(sc.two ? [{ intent: 'rewrite_paragraph', selector: { text: 'Closing.' }, text: 'Closing two.' }] : [])];
    const v = { task: { id: 't', steps: format === 'xlsx' ? xsteps : dsteps, verifyStoredContent: sc.verify === undefined ? true : sc.verify } };
    Object.defineProperty(v, 'fileId', { enumerable: true, get() { if (sc.readThrows && events.some(e => e.endsWith(':d1.open'))) throw new Error('read callback boom'); return FILE; } });
    const r = { persistence: sc.state === null ? {} : { state: sc.state || 'FORCESAVE_CONFIRMED' }, ...(sc.preservation === null ? {} : { preservation: { scope: 'FULL', notProven: ['inherited'] } }) };
    const keyRotation = { timeoutMs: 4, pollMs: 1, now, wait: async ms => log(`wait(${ms})`) };
    let result, threw = null;
    try { result = await verifiers[format]({ v, r, preKey: 'K1', configSource: cs, createDriver, loadPlaywright: LP, gate, now, keyRotation, timeoutMs: 111, commandTimeoutMs: 222 }); } catch (e) { threw = errText(e); }
    out.push({ layer: 'direct', format, id: sc.id, threw, result: result === undefined ? '<undefined>' : result, events, gateActive: gate.active() });
  }
  return out;
}

// product layer
const PRODUCT = [
  { id: 'opt-out-absent', verify: 'absent' },
  { id: 'opt-out-false', verify: false },
  { id: 'verified' },
  { id: 'verified-two-steps', steps: 'two' },
  { id: 'verified-bold-preservation', steps: 'bold' },
  { id: 'verified-formula', steps: 'formula' },
  { id: 'mismatch', corrupt: true },
  { id: 'not-applicable-retry', retry: true },
  { id: 'not-applicable-save-unconfirmed', xscript: { forceSaveUnconfirmed: 'fake-unconfirmed' }, dscript: { saveObserver: false } },
  // GH #513: a failed WRITE open with verifyStoredContent:true used to throw a TypeError in run*StoredContentVerify (the
  // OPEN_FAILED receipt carries no persistence); it now returns the structured OPEN_FAILED receipt, storedContent NOT_APPLICABLE
  { id: 'write-open-failed-with-verify', script: { openFails: true } },
  { id: 'targets-empty', steps: 'formatOnly' },
  { id: 'key-not-rotated', config: 'stuck' },
  { id: 'key-config-throws', cfgThrowAfter: 1 },
  { id: 'lease-refused', gate: { refuseAt: 2 } },
  { id: 'track-throws', gate: { trackThrowsAt: 2 } },
  { id: 'release-throws', gate: { releaseThrowsAt: 2 } },
  { id: 'release-throws-after-open-failed', gate: { releaseThrowsAt: 2 }, faults: { 2: { open: 'notok' } } },
  { id: 'create-driver-throws', createThrowsAt: 2 },
  { id: 'open-notok', faults: { 2: { open: 'notok' } } },
  { id: 'open-null', faults: { 2: { open: 'null' } } },
  { id: 'open-throws-sync', faults: { 2: { open: 'throw' } } },
  { id: 'open-rejects', faults: { 2: { open: 'reject' } } },
  { id: 'read-notok', faults: { 2: { readLive: 'notok' } } },
  { id: 'read-null', faults: { 2: { readLive: 'null' } } },
  { id: 'read-rejects', faults: { 2: { readLive: 'reject' } } },
  { id: 'read-throws-sync', faults: { 2: { readLive: 'throw' } } },
  { id: 'read-partial-second-notok', steps: 'two', faults: { 2: { readLive: 'notok@2' } } },
  { id: 'close-rejects', faults: { 2: { close: 'reject' } } },
  { id: 'close-throws-sync', faults: { 2: { close: 'throw' } } },
  { id: 'close-notok', faults: { 2: { close: 'notok' } } },
  { id: 'read-rejects-and-close-rejects', faults: { 2: { readLive: 'reject', close: 'reject' } } },
  { id: 'shutdown-during-verify-open', shutdownDuringVerifyOpen: true },
];
const TIMING = /(Ms|ms|At|elapsed|duration)$/;
function mask(v, k) {
  if (typeof v === 'number' && k && TIMING.test(k)) return '<t>';
  if (Array.isArray(v)) return v.map(x => mask(x));
  if (v && typeof v === 'object') { const o = {}; for (const kk of Object.keys(v)) o[kk] = kk === 'timing' ? '<timing>' : mask(v[kk], kk); return o; }
  return v;
}

async function product(root) {
  const R = p => require(path.join(root, p));
  const { createSessionGate } = R('src/server/session-gate.cjs');
  const X = R('test/fakes/fake-xlsx-driver.cjs');
  const Dk = R('test/fakes/fake-docx-driver.cjs');
  const W = R('test/fakes/write-wiring.cjs');
  const { createWriteTool } = R('src/server/write-tools.cjs');
  const D = R('src/server/docx-write-tools.cjs');
  const { normalizeInventory } = R('src/adapters/docx/inventory.cjs');
  const sel = target => { const b = normalizeInventory({ html: Dk.htmlOf(DOC()), paragraphs: DOC() }).blocks.find(x => x.text === target); return { text: target, kind: b.kind, before: b.locator.context.before, after: b.locator.context.after }; };
  const XW = (extra = {}) => ({ intent: 'write_range', id: 's', sheet: 'Budget', range: 'A1:A1', values: [['hello']], ...extra });
  const steps = {
    xlsx: { one: () => [XW()], two: () => [XW(), XW({ id: 's2', sheet: 'K', range: 'B2:B2', values: [['x']] })], formula: () => [XW({ values: undefined, formulas: [['=1+1']] })],
      formatOnly: () => [{ intent: 'format_range', id: 'f', sheet: 'Budget', range: 'A1', format: { fill: '#FFC000' } }] },
    docx: { one: () => [{ intent: 'rewrite_paragraph', selector: sel(OLD), text: NEW }], bold: () => [{ intent: 'rewrite_paragraph', selector: sel(OLD), text: NEW, expectedPreservation: { bold: false } }],
      formatOnly: () => [{ intent: 'delete_paragraph', selector: sel('Closing.') }] },
  };
  // deterministic bounded key poll: a counting clock and a no-op wait, so the number of polls never depends on wall time
  const FAST = () => { let c = 0; return { timeoutMs: 6, pollMs: 1, now: () => (c += 1), wait: async () => {} }; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const out = [];
  for (const format of ['xlsx', 'docx']) for (const sc of PRODUCT) {
    const mk = steps[format][sc.steps || 'one'];
    if (!mk) continue;
    const events = []; const log = e => events.push(e);
    const store = format === 'xlsx' ? X.createStore(W.book()) : Dk.createStore(DOC());
    const gate = loggedGate(createSessionGate, log, sc.gate || {});
    let n = 0;
    const before = (ord, name) => {
      if (ord !== 2 || name !== 'open') return;
      if (sc.corrupt && format === 'xlsx') store.durable.find(x => x.name === 'Budget').cells.A1 = { v: 'CORRUPTED' };
      if (sc.corrupt && format === 'docx') { const p = store.durable.find(x => x.text === NEW); if (p) p.text = 'CORRUPTED.'; }
      if (sc.shutdownDuringVerifyOpen) gate.shutdown({ timeoutMs: 50 }).then(x => log(`shutdown.done:${x.sessions}:${x.cleanup}`));
    };
    const script = { ...(sc.script || {}), ...((format === 'xlsx' ? sc.xscript : sc.dscript) || {}) };
    const createDriver = fmt => {
      n += 1; log(`createDriver#${n}(${fmt})`);
      if (sc.createThrowsAt === n) throw new Error('createDriver boom');
      const d = fmt === 'xlsx' ? X.createFakeXlsxDriver(store, script) : Dk.createFakeDocxDriver(store, { saveObserver: true, ...script });
      return loggedDriver(d, n, log, (sc.faults || {})[n] || {}, before);
    };
    let k = 0;
    const configSource = sc.config === 'stuck' ? { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'K1' } }; } }
      : { kind: 'BROKER', async getEditorConfig() { k += 1; if (k > (sc.cfgThrowAfter || Infinity)) { log('cfg.throw'); throw new Error('cfg down'); } return { document: { key: k === 1 ? 'K1' : 'K2' } }; } };
    let t = 0;
    const tool = format === 'xlsx'
      ? createWriteTool('xlsx', { configSource, gate, runtime, createDriver, session: { ready: { wait: async () => {} }, persistence: { wait: async () => {} }, now: () => (t += 1), keyRotation: FAST() } })
      : D.createDocxWriteTool({ configSource, gate, runtime, createDriver, reuse: null, keyRotation: FAST() });
    const task = { id: 't', steps: mk(), ...(sc.verify === 'absent' ? {} : { verifyStoredContent: sc.verify === undefined ? true : sc.verify }) };
    if (sc.retry) { const first = await tool.handler({ fileId: FILE, task: { id: 't', steps: mk() } }); log(`retry.first.ok=${first.ok}`); }
    let result = null, threw = null;
    try { result = await tool.handler({ fileId: FILE, task }); } catch (e) { threw = errText(e); }
    if (sc.shutdownDuringVerifyOpen) await new Promise(res => setTimeout(res, 60)); // the shutdown's own settle line
    out.push({ layer: 'product', format, id: sc.id, threw, result: mask(result), events, saves: store.saves });
  }
  return out;
}

module.exports = { loadVerifiers, direct, product, DIRECT, PRODUCT };
