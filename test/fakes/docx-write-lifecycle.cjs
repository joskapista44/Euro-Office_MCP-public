'use strict';

/**
 * R3b U8: the DOCX WRITE execution lifecycle driven against ONE tree root, so the same scenarios can be recorded on the
 * accepted R3b U7 tree and replayed after docx-write-tools.cjs is split (test/fixtures/r3b-u8-docx-write-lifecycle-golden.json).
 *
 * Every scenario runs the real docx_execute_task handler (createDocxWriteTool: validation -> admission -> pre-write
 * census and stored-target resolution -> session -> save -> every post-save stage) on test/fakes/fake-docx-driver.cjs and
 * records, in order: every gate / lease / driver / config-source / package-source call, the counting clock at each of
 * them (Date.now is replaced by a counter for the scenario, and every recorded event also advances it, so every timing
 * field of the receipt is tied to the event order), the full receipt JSON or the thrown error, and the store's saves.
 * Faults are injected at the named lifecycle points (lease refusal / track / release, driver creation / open / dispatch /
 * save / close per driver ordinal, package read per call ordinal, key rotation).
 * freshSessions(root): the reject / accept-all and the pending-revision fresh-session verifies called directly (below).
 */
const path = require('node:path');

const FILE = '1303627';
const P = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const OLD = 'U8 OLD paragraph.'; const NEW = 'U8 NEW paragraph.';
const docXml = start => `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p><w:sectPr>${start ? `<w:pgNumType w:start="${start}"/>` : ''}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`;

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

const REWRITE = 'rewrite'; const PAGE = 'page';
const SCENARIOS = [
  { id: 'rewrite-ok', task: REWRITE },
  { id: 'rewrite-verify-verified', task: REWRITE, verify: true },
  { id: 'rewrite-verify-mismatch', task: REWRITE, verify: true, corruptAtVerifyOpen: true },
  { id: 'rewrite-verify-preservation-mismatch', task: REWRITE, verify: true, preserveBold: true },
  { id: 'rewrite-verify-key-not-rotated', task: REWRITE, verify: true, stuckKey: true },
  { id: 'rewrite-verify-config-throws', task: REWRITE, verify: true, configThrows: true },
  { id: 'rewrite-verify-read-notok', task: REWRITE, verify: true, faults: { 2: { readLive: 'notok' } } },
  { id: 'rewrite-verify-read-rejects', task: REWRITE, verify: true, faults: { 2: { readLive: 'reject' } } },
  { id: 'rewrite-verify-open-notok', task: REWRITE, verify: true, faults: { 2: { open: 'notok' } } },
  { id: 'rewrite-verify-lease-refused', task: REWRITE, verify: true, gate: { refuseAt: 2 } },
  { id: 'rewrite-verify-close-rejects', task: REWRITE, verify: true, faults: { 2: { close: 'reject' } } },
  { id: 'gate-refused', task: REWRITE, gate: { refuseAt: 1 } },
  { id: 'lease-track-throws', task: REWRITE, gate: { trackThrowsAt: 1 } },
  { id: 'lease-release-throws', task: REWRITE, gate: { releaseThrowsAt: 1 } },
  { id: 'driver-create-throws', task: REWRITE, createThrowsAt: 1 },
  { id: 'driver-open-notok', task: REWRITE, faults: { 1: { open: 'notok' } } },
  { id: 'driver-open-throws', task: REWRITE, faults: { 1: { open: 'throw' } } },
  // pre-existing (round 16, not fixed): a failed WRITE open with verifyStoredContent:true throws a TypeError
  { id: 'driver-open-notok-with-verify', task: REWRITE, verify: true, faults: { 1: { open: 'notok' } } },
  { id: 'dispatch-notok', task: REWRITE, faults: { 1: { dispatch: 'notok' } } },
  { id: 'dispatch-throws', task: REWRITE, faults: { 1: { dispatch: 'throw' } } },
  { id: 'save-notok', task: REWRITE, faults: { 1: { forceSave: 'notok' } } },
  { id: 'save-rejects', task: REWRITE, faults: { 1: { forceSave: 'reject' } } },
  { id: 'save-unobserved-editor-clean', task: REWRITE, script: { saveObserver: false } },
  { id: 'close-notok', task: REWRITE, faults: { 1: { close: 'notok' } } },
  { id: 'close-rejects', task: REWRITE, faults: { 1: { close: 'reject' } } },
  { id: 'prewrite-package-throws', task: REWRITE, pkg: { 1: 'throw' } },
  { id: 'prewrite-package-notok', task: REWRITE, pkg: { 1: 'notok' } },
  { id: 'validation-refused', task: 'bad' },
  { id: 'page-setup-ok', task: PAGE },
  { id: 'page-setup-verify', task: PAGE, verify: true },
  { id: 'page-setup-stored-mismatch', task: PAGE, storedStart: 3 },
  { id: 'page-setup-postsave-package-throws', task: PAGE, pkg: { 2: 'throw' } },
  { id: 'page-setup-postsave-package-notok', task: PAGE, pkg: { 2: 'notok' } },
  { id: 'page-setup-prewrite-package-throws', task: PAGE, pkg: { 1: 'throw' } },
  { id: 'page-setup-noop-retry', task: PAGE, retry: true },
  { id: 'page-setup-dispatch-notok', task: PAGE, faults: { 1: { dispatch: 'notok' } } },
  { id: 'page-setup-timeouts-forwarded', task: PAGE, timeouts: true },
  // the linked-image path: a pre-write package with two external (linked) images -- the census, the post-save restore
  // (no write-back source | an in-place restore with an etag-guarded put and a read-back) and the loss check
  { id: 'linked-image-restore-source-unavailable', task: REWRITE, linked: 'unavailable' },
  { id: 'linked-image-restored-in-place', task: REWRITE, linked: 'restore' },
  { id: 'linked-image-restore-put-refused-then-ok', task: REWRITE, linked: 'restore', putAnswers: [412] },
  { id: 'linked-image-restore-list-fails', task: REWRITE, linked: 'restore', listFails: true },
];

// the gh497 restore-step fixture shape: PRE holds two linked (TargetMode="External") images, POST the engine's embedded copies
function linkedPackages(writeZipEntries) {
  const RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
  const blip = a => `<w:p><w:r><w:drawing><a:blip ${a}/></w:drawing></w:r></w:p>`;
  const doc = (...a) => `<w:document><w:body><w:p><w:r><w:t>intro</w:t></w:r></w:p>${a.map(blip).join('')}</w:body></w:document>`;
  const rels = (...t) => `<Relationships xmlns="p">${t.join('')}</Relationships>`;
  const ext = (id, u) => `<Relationship Id="${id}" Type="${RT}" Target="${u}" TargetMode="External"/>`;
  const int = (id, t) => `<Relationship Id="${id}" Type="${RT}" Target="${t}"/>`;
  const PNG = Buffer.from([1, 2, 3, 4]);
  const pkg = parts => writeZipEntries(new Map(Object.entries(parts).map(([k, v]) => [k, Buffer.isBuffer(v) ? v : Buffer.from(v)])));
  return {
    PRE: pkg({ 'word/document.xml': doc('r:link="rA"', 'r:link="rB"'), 'word/_rels/document.xml.rels': rels(ext('rA', 'https://e.invalid/a.png'), ext('rB', 'https://e.invalid/b.png')) }),
    POST: pkg({ 'word/document.xml': doc('r:embed="rId8"', 'r:embed="rId9"'), 'word/_rels/document.xml.rels': rels(int('rId8', 'media/1.png'), int('rId9', 'media/2.png')), 'word/media/1.png': PNG, 'word/media/2.png': PNG }),
  };
}
// a logged package source: the pre-write read answers PRE, every later read the stored package (POST until a put lands)
function linkedSource(sc, log, P) {
  let pk = 0; let stored = P.POST; const etag = '"e1"'; const answers = [...(sc.putAnswers || [])];
  const src = { async readPackage(fileId) { pk += 1; log(`pkg#${pk}(${fileId})`); return { ok: true, bytes: pk === 1 ? P.PRE : stored }; } };
  if (sc.linked !== 'restore') return src;
  return Object.assign(src, {
    async statFile(fileId) { log(`stat(${fileId})`); return { ok: true, name: 'doc.docx', href: '/remote.php/dav/files/u/Folder/doc.docx', etag, fileId }; },
    async resolveFolderFileId(p) { log(`resolveFolder(${p})`); return { ok: true, fileId: '500' }; },
    async listFolder(id) { log(`list(${id})`); return sc.listFails ? { ok: false, code: 'X' } : { ok: true, rows: [{ name: 'doc.docx', fileId: FILE, etag }] }; },
    async putInPlace(a) {
      const http = answers.length ? answers.shift() : 200; log(`put(${a.name},${a.ifMatchEtag})->${http}`);
      if (http === 200 && a.ifMatchEtag === etag) { stored = a.bytes; return { ok: true, http: 200, ncStatus: null }; }
      return { ok: false, http: 200, ncStatus: http, code: 'NC_WEBDAV_V2_PUT_NC_STATUS' };
    },
  });
}

async function run(root) {
  const R = p => require(path.join(root, p));
  const { createStore, createFakeDocxDriver } = R('test/fakes/fake-docx-driver.cjs');
  const D = R('src/server/docx-write-tools.cjs');
  const { createSessionGate } = R('src/server/session-gate.cjs');
  const { zipParts } = R('src/server/document-create-seeds.cjs');
  const { writeZipEntries } = R('src/adapters/docx/linked-image-restore.cjs');
  const linkedPkgs = linkedPackages(writeZipEntries);
  const realNow = Date.now;
  const out = [];
  for (const sc of SCENARIOS) {
    const events = []; let c = 0;
    const log = e => { c += 1; events.push(`${c}:${e}`); };
    Date.now = () => { c += 1; return 1800000000000 + c; };
    try {
      const store = createStore([{ text: 'U8 Heading', level: 1, props: P }, { text: OLD, props: P }, { text: 'Closing.', props: P }]);
      const gate = loggedGate(createSessionGate, log, sc.gate || {});
      let n = 0;
      const before = (ord, name) => {
        if (sc.corruptAtVerifyOpen && ord === 2 && name === 'open') { const p = store.durable.find(x => x.text === NEW); if (p) p.text = 'CORRUPTED.'; }
      };
      const createDriver = (fmt, opts) => {
        n += 1;
        log(`createDriver#${n}(${fmt}){${Object.keys(opts || {}).sort().join(',')}}${sc.timeouts ? ` t=${opts && opts.timeoutMs}/${opts && opts.commandTimeoutMs}` : ''}`);
        if (sc.createThrowsAt === n) throw new Error('createDriver boom');
        return loggedDriver(createFakeDocxDriver(store, { saveObserver: true, ...(sc.script || {}) }), n, log, (sc.faults || {})[n] || {}, before);
      };
      let k = 0;
      const configSource = { kind: 'BROKER', async getEditorConfig() {
        k += 1; log(`cfg#${k}`);
        if (sc.configThrows && k > 1) throw new Error('cfg down');
        return { document: { key: sc.stuckKey || k === 1 ? 'K1' : 'K2' } };
      } };
      let pk = 0;
      const corePropertiesSource = sc.linked ? linkedSource(sc, log, linkedPkgs) : { async readPackage(fileId) {
        pk += 1; log(`pkg#${pk}(${fileId})`);
        const f = (sc.pkg || {})[pk];
        if (f === 'throw') throw new Error('package read boom');
        if (f === 'notok') return { ok: false, detail: 'package read refused' };
        return { ok: true, bytes: zipParts({ '[Content_Types].xml': 'x', '_rels/.rels': 'x', 'word/document.xml': docXml(store.saves > 0 ? (sc.storedStart || 7) : 0) }) };
      } };
      const runtime = { check: () => { log('runtime.check'); return { ok: true }; }, load: () => ({ ok: false, detail: 'unused' }) };
      const keyRotation = { timeoutMs: 4, pollMs: 1, now: () => Date.now(), wait: async ms => log(`wait(${ms})`) };
      const tool = D.createDocxWriteTool({ configSource, gate, runtime, createDriver, reuse: null, keyRotation, corePropertiesSource,
        ...(sc.timeouts ? { timeoutMs: 111, commandTimeoutMs: 222 } : {}) });
      const steps = sc.task === REWRITE ? [{ intent: 'rewrite_paragraph', selector: { text: OLD }, text: NEW, ...(sc.preserveBold ? { expectedPreservation: { bold: true } } : {}) }]
        : sc.task === PAGE ? [{ intent: 'set_page_setup', section: { index: 0, of: 1 }, startPageNumber: 7 }]
          : [{ intent: 'no_such_intent' }];
      const args = { fileId: FILE, task: { id: 't', steps, ...(sc.verify ? { verifyStoredContent: true } : {}) } };
      if (sc.retry) { const first = await tool.handler(args); log(`retry.first.ok=${first.ok}`); }
      let result; let threw = null;
      try { result = await tool.handler(args); } catch (e) { threw = errText(e); }
      out.push({ id: sc.id, threw, result: result === undefined ? '<undefined>' : result, events, saves: store.saves, gateActive: gate.active() });
    } finally { Date.now = realNow; }
  }
  return out;
}

// ---- the two fresh-session lifecycles, called directly (the fake transport's trackChanges feeds a real
// read_tracked_changes): the reject / accept-all verify and the pending-revision preservation verify, each followed by
// its own receipt merge. A counting clock is the `now` of the call and advances on every gate / driver event.
const CHANGE = (i, type = 'TextAdd') => ({ type, author: `A${i}`, authorSeq: i, date: `2026-01-0${(i % 9) + 1}T00:00:00Z`, reviewedElement: 'nonexistent', value: 'x' });
const BULK = [
  { id: 'reject-none', steps: [{ intent: 'rewrite_paragraph' }], applied: [] },
  { id: 'reject-not-applied', steps: [{ intent: 'reject_all_changes', expectedCount: 1 }], applied: [['s0', 'FAILED']] },
  { id: 'reject-verified', steps: [{ intent: 'reject_all_changes', expectedCount: 1 }], applied: [['s0', 'APPLIED']], pending: 0 },
  { id: 'reject-mismatch', steps: [{ intent: 'reject_all_changes', expectedCount: 1 }], applied: [['s0', 'APPLIED']], pending: 2 },
  { id: 'accept-deferred-verified', steps: [{ intent: 'accept_all_changes', expectedCount: 1 }], applied: [['s0', 'APPLIED', 'fresh-session-pending']], pending: 0 },
  { id: 'accept-deferred-mismatch', steps: [{ intent: 'accept_all_changes', expectedCount: 1 }], applied: [['s0', 'APPLIED', 'fresh-session-pending']], pending: 1 },
  { id: 'accept-not-deferred', steps: [{ intent: 'accept_all_changes', expectedCount: 1 }], applied: [['s0', 'APPLIED']], pending: 1 },
  { id: 'reject-lease-refused', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], gate: { refuseAt: 1 } },
  { id: 'reject-gate-throws', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], gateThrows: true },
  { id: 'reject-track-throws', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], gate: { trackThrowsAt: 1 } },
  { id: 'reject-release-throws', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], gate: { releaseThrowsAt: 1 }, pending: 0 },
  { id: 'reject-create-throws', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], createThrows: true },
  { id: 'reject-open-notok', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], faults: { open: 'notok' } },
  { id: 'reject-open-throws', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], faults: { open: 'throw' } },
  { id: 'reject-read-notok', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], faults: { readLive: 'notok' } },
  { id: 'reject-read-rejects', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], faults: { readLive: 'reject' } },
  { id: 'reject-close-rejects', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], pending: 0, faults: { close: 'reject' } },
  { id: 'reject-close-throws-sync', steps: [{ intent: 'reject_all_changes' }], applied: [['s0', 'APPLIED']], pending: 0, faults: { close: 'throw' } },
];
const PEND = [
  { id: 'pending-not-exempt', steps: [{ intent: 'rewrite_paragraph' }] },
  { id: 'pending-no-target', steps: [{ intent: 'set_page_setup' }], before: null },
  { id: 'pending-not-confirmed', before: [0, 1], state: 'EDITOR_CLEAN' },
  { id: 'pending-no-prekey', before: [0, 1], preKey: null },
  { id: 'pending-key-not-rotated', before: [0, 1], stuck: true },
  { id: 'pending-rotation-throws', before: [0, 1], rotationThrows: true },
  { id: 'pending-verified', before: [0, 1], fresh: [1, 0] },
  { id: 'pending-mismatch-added', before: [0], fresh: [0, 1] },
  { id: 'pending-mismatch-missing', before: [0, 1, 2], fresh: [2] },
  { id: 'pending-lease-refused', before: [0], gate: { refuseAt: 1 } },
  { id: 'pending-gate-throws', before: [0], gateThrows: true },
  { id: 'pending-create-throws', before: [0], createThrows: true },
  { id: 'pending-open-notok', before: [0], faults: { open: 'notok' } },
  { id: 'pending-read-notok', before: [0], faults: { readLive: 'notok' } },
  { id: 'pending-close-rejects', before: [0], fresh: [0], faults: { close: 'reject' } },
  { id: 'pending-close-throws-sync', before: [0], fresh: [0], faults: { close: 'throw' } },
  { id: 'pending-release-throws', before: [0], fresh: [0], gate: { releaseThrowsAt: 1 } },
];
async function freshSessions(root) {
  const R = p => require(path.join(root, p));
  const { createStore, createFakeDocxDriver } = R('test/fakes/fake-docx-driver.cjs');
  const D = R('src/server/docx-write-tools.cjs');
  const { createSessionGate } = R('src/server/session-gate.cjs');
  const { revisionSignatureOf } = R('src/adapters/docx/families/doc-level-revision-exemption.cjs');
  const { readOnce, FORMATS, validateReadRequest } = R('src/server/read-tools.cjs');
  // the BEFORE signatures, read through the SAME real read_tracked_changes path the verify uses (outside the event log)
  const signaturesOf = async idx => {
    const changes = idx.map(i => CHANGE(i));
    const d = createFakeDocxDriver(createStore([{ text: 'Only paragraph.', props: {} }]), { trackChanges: { trackModeOn: changes.length > 0, pendingRevisionCount: changes.length, allChanges: changes } });
    await d.open({ fileId: FILE, operation: 'READ' });
    const read = await readOnce(FORMATS.docx, d, validateReadRequest('docx', { fileId: FILE, operation: 'read_tracked_changes' }), 'docx');
    await d.close();
    return read.result.changes.map(revisionSignatureOf);
  };
  const baseReceipt = () => ({ ok: true, stage: 'EXECUTED', code: undefined, operations: [{ id: 's0', status: 'APPLIED', semanticsNotProven: ['prior'] }], persistence: { state: 'FORCESAVE_CONFIRMED', reason: 'forcesave-confirmed' } });
  const out = [];
  const frame = (sc, kind) => {
    const events = []; let c = 0;
    const log = e => { c += 1; events.push(`${c}:${e}`); };
    const now = () => { c += 1; return c; };
    const g = loggedGate(createSessionGate, log, sc.gate || {});
    const gate = sc.gateThrows ? { ...g, tryEnter() { log('gate.enter#1:throws'); throw new Error('gate boom'); } } : g;
    const createDriver = (fmt, opts) => {
      log(`createDriver(${fmt}){${Object.keys(opts || {}).sort().join(',')}}`);
      if (sc.createThrows) throw new Error('createDriver boom');
      const changes = (kind === 'bulk' ? Array.from({ length: sc.pending || 0 }, (_, i) => CHANGE(i)) : (sc.fresh || []).map(i => CHANGE(i)));
      const store = createStore([{ text: 'Only paragraph.', props: {} }]);
      return loggedDriver(createFakeDocxDriver(store, { trackChanges: { trackModeOn: changes.length > 0, pendingRevisionCount: changes.length, allChanges: changes } }), 1, log, sc.faults || {});
    };
    return { events, log, now, gate, createDriver, get c() { return c; } };
  };
  for (const sc of BULK) {
    const f = frame(sc, 'bulk');
    const final = { execution: { appliedOperations: sc.applied.map(([operationId, status, by]) => ({ operationId, status, ...(by ? { evidence: { evidence: { verifiedBy: by } } } : {}) })) } };
    let res, threw = null, receipt = null;
    try { res = await D.runRejectAllFreshSessionVerify({ v: { fileId: FILE, task: { steps: sc.steps } }, final, configSource: { kind: 'FAKE' }, createDriver: f.createDriver, loadPlaywright: null, gate: f.gate, now: f.now }); receipt = D.applyFreshSessionVerify(baseReceipt(), res); } catch (e) { threw = errText(e); }
    out.push({ layer: 'fresh-session-bulk', id: sc.id, threw, result: res === undefined ? '<undefined>' : res, receipt, events: f.events, gateActive: f.gate.active ? f.gate.active() : null });
  }
  for (const sc of PEND) {
    const f = frame(sc, 'pending');
    const steps = sc.steps || [{ intent: 'set_page_setup', section: { index: 0, of: 1 }, startPageNumber: 7 }];
    const sigs = sc.before === null ? null : await signaturesOf(sc.before || []);
    const final = { execution: { appliedOperations: [{ operationId: 's0', status: 'APPLIED' }],
      preservationVerification: sigs ? [{ evidence: { operationId: 's0', evidence: { pendingRevisionPreservation: { beforeSignatures: sigs } } } }] : [] } };
    let k = 0;
    const configSource = { kind: 'BROKER', async getEditorConfig() { k += 1; f.log(`cfg#${k}`); if (sc.rotationThrows) throw new Error('cfg down'); return { document: { key: sc.stuck ? 'K1' : 'K2' } }; } };
    const keyRotation = sc.rotationThrows ? { timeoutMs: 3, pollMs: 1, now: f.now, wait: async () => { throw new Error('wait boom'); } } : { timeoutMs: 3, pollMs: 1, now: f.now, wait: async ms => f.log(`wait(${ms})`) };
    const r = { ...baseReceipt(), persistence: { state: sc.state || 'FORCESAVE_CONFIRMED' } };
    let res, threw = null, receipt = null;
    try { res = await D.runPendingRevisionFreshSessionVerify({ v: { fileId: FILE, task: { steps } }, r, final, preKey: sc.preKey === null ? null : 'K1', configSource, createDriver: f.createDriver, loadPlaywright: null, gate: f.gate, now: f.now, keyRotation }); receipt = D.applyPendingRevisionFreshSession(r, res); } catch (e) { threw = errText(e); }
    out.push({ layer: 'fresh-session-pending', id: sc.id, threw, result: res === undefined ? '<undefined>' : res, receipt, events: f.events, gateActive: f.gate.active ? f.gate.active() : null });
  }
  return out;
}

module.exports = { run, freshSessions, SCENARIOS, BULK, PEND };
