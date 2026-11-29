'use strict';

/**
 * M11.3a.1 / M11.5e.4 -- B21 the DOCX section VARIANT STATE read, CUT OVER (owner: M11.5 continuous mandate, card
 * a4e91e93 #ref) from the internal getters (ApiSection.Section.Get_TitlePage / IsEvenAndOdd) to the word /3 Bridge
 * READ capability docx.section.variantState.read/v1:
 *   A  the product READ opts out (readLive { includeSectionVariantState: false }) -> the Bridge is never called,
 *      and the accepted READ projections are byte-identical;
 *   C  without the opt-out the shared readLive is unchanged: on the verified (/3) runtime the WRITE family still gets
 *      the state;
 *   G  runtime gate: on a runtime without the capability (/1, /2, or fully unknown) the Bridge is never called
 *      (UNAVAILABLE:runtime-not-verified);
 *   H  three states (true | false | UNAVAILABLE:<why>); the header/footer WRITE family refuses an unknown state before
 *      dispatch and never counts unknown-before == unknown-after as preserved.
 * The generated query bodies run against an in-memory Api whose bridge counts every read() call.
 */

const test = require('node:test');
const { after } = test;
const assert = require('node:assert/strict');

const docx = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { BRIDGE_CAPABILITIES } = require('../../src/drivers/eurooffice/ds-bridge.cjs');
const { HANDSHAKE_BODY } = require('../../src/core/runtime-identity.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const { createReadTool } = require('../../src/server/read-tools.cjs');
const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

const FILE = '1302148';
// DS9346 (owner D5=B, VALTAS, docs/DS9346-RUNTIME-RETIREMENT.md): the historical word /1, /2, /3 (9.3.4.60)
// identities are all retired. VERIFIED_PATCH / VERIFIED_PATCH_V2 keep naming an actual, now-off-list revision
// (NEGATIVE examples below). VERIFIED_PATCH_ACCEPTED is the single ACCEPTED patch -- 9.3.5.0/5 since the GH #292 S4
// D-state (9.3.5.0/3 and /4 are now NEGATIVE examples too); the byte-identical B21 handler is proven by
// docx-b21-read-handler-identity.test.cjs.
const VERIFIED_PATCH = 'euro-office-bridge-word-v1/9.3.4.60/1';
const VERIFIED_PATCH_V2 = 'euro-office-bridge-word-v1/9.3.4.60/2';
const VERIFIED_PATCH_ACCEPTED = 'euro-office-bridge-word-v1/9.3.5.0/5';
const CAP = BRIDGE_CAPABILITIES.DOCX_SECTION_VARIANT_STATE_READ;
const HTML = '<h1>Budget</h1><p>Hello world</p><table><tr><td>a</td></tr></table>';

/**
 * An in-memory Word Api: one paragraph, one section with a header part; the bridge's read() is counted. The capability
 * is advertised ONLY when `patchVersion` is /3 and `mode !== 'capability-missing'` -- matching the real /2 vs /3 blocks.
 */
function wordApi(spy, { patchVersion = VERIFIED_PATCH, mode = 'ok', sections = [{ titlePage: true, evenAndOdd: false }] } = {}) {
  // the paragraph/run format readers the query touches answer null (unread) -- the format read is not under test here
  const getters = o => new Proxy(o, { get: (t, k) => (k in t ? t[k] : (typeof k === 'string' && /^(Get|Is)/.test(k) ? () => null : undefined)) });
  const pr = () => getters({});
  const rng = () => getters({ GetTextPr: pr });
  const run = getters({ GetClassType: () => 'run', GetText: () => 'Head', GetRange: rng });
  const headerPara = getters({ GetClassType: () => 'paragraph', GetText: () => 'Head', GetElementsCount: () => 1, GetElement: () => run, GetRange: rng, GetParaPr: pr, GetTextPr: pr });
  const header = { GetElementsCount: () => 1, GetElement: () => headerPara };
  const section = { GetHeader: v => (v === 'default' ? header : null), GetFooter: () => null };
  const paragraph = { GetClassType: () => 'paragraph', GetText: () => 'Hello world', GetElementsCount: () => 0, GetElement: () => null };
  const doc = { GetElementsCount: () => 1, GetElement: i => (i === 0 ? paragraph : null), GetAllTables: () => [], Search: () => [], GetSections: () => [section],
    GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null };
  const hasCap = patchVersion === VERIFIED_PATCH_ACCEPTED && mode !== 'capability-missing';
  // DS9346: documentServerVersion tracks the patch -- 9.3.5 for the accepted VERIFIED_PATCH_ACCEPTED, 9.3.4 for the
  // retired historical identities (which must now also fail at the RUNTIME level, not just the patch level).
  const manifest = { bridgeVersion: '1.0.0', documentServerVersion: patchVersion === VERIFIED_PATCH_ACCEPTED ? '9.3.5' : '9.3.4', patchVersion, capabilities: hasCap ? [{ id: CAP.id, version: 1, kind: 'READ', format: 'DOCX', mutation: 'NO' }] : [] };
  const read = (capabilityId, args) => {
    spy.reads += 1;
    if (mode === 'throw') throw new Error('bridge-boom');
    if (mode === 'refuse') return { ok: false, reason: 'section-out-of-range' };
    if (mode === 'malformed') return { ok: true, value: { titlePage: 'yes', evenAndOdd: false } };
    const s = sections[args.section];
    return s ? { ok: true, value: { titlePage: s.titlePage, evenAndOdd: s.evenAndOdd } } : { ok: false, reason: 'section-out-of-range' };
  };
  return { GetDocument: () => doc, GetEuroOfficeBridge: () => ({ manifest: () => manifest, read }) };
}

const run = (Api, body) => new Function('Api', body)(Api); // eslint-disable-line no-new-func

// ---- the generated body itself -------------------------------------------------------------------------------------

test('the generated body: on word /3 it calls the Bridge READ ONCE per section; opt-out / gated bodies call it 0 times and do not even name the capability id', () => {
  const spy = { reads: 0 };
  const r = run(wordApi(spy, { patchVersion: VERIFIED_PATCH_ACCEPTED }), docx.propertyQuery());
  assert.equal(spy.reads, 1, 'one Bridge read per section carries BOTH flags');
  assert.deepEqual([r.document.sections[0].titlePage, r.document.sections[0].evenAndOdd], [true, false]);
  for (const reason of ['not-requested', 'runtime-not-verified']) {
    const s0 = { reads: 0 };
    const body = docx.propertyQuery({ sectionVariantState: false, sectionVariantUnavailable: reason });
    assert.equal(body.includes(CAP.id), false, `${reason}: the body does not even name the capability`);
    const x = run(wordApi(s0, { patchVersion: VERIFIED_PATCH_ACCEPTED }), body);
    assert.equal(s0.reads, 0, reason);
    assert.deepEqual([x.document.sections[0].titlePage, x.document.sections[0].evenAndOdd], [`UNAVAILABLE:${reason}`, `UNAVAILABLE:${reason}`]);
    assert.equal(x.document.sections[0].header.default.paras[0].text, 'Head', 'the PUBLIC header read is untouched');
  }
  assert.equal(docx.PROPERTY_QUERY, docx.propertyQuery(), 'the exported constant stays the default body');
});

test('any Bridge failure (capability missing, explicit refusal, a thrown read, or a malformed shape) is UNAVAILABLE:bridge-unavailable on BOTH flags, never null or a guessed boolean', () => {
  for (const mode of ['capability-missing', 'refuse', 'throw', 'malformed']) {
    const spy = { reads: 0 };
    const sec = run(wordApi(spy, { patchVersion: VERIFIED_PATCH_ACCEPTED, mode }), docx.propertyQuery()).document.sections[0];
    assert.deepEqual([sec.titlePage, sec.evenAndOdd], ['UNAVAILABLE:bridge-unavailable', 'UNAVAILABLE:bridge-unavailable'], mode);
  }
  const inv = normalizeInventory({ html: HTML, paragraphs: [], document: { sections: [{ header: {}, footer: {} }] } });
  assert.deepEqual([inv.document.sections[0].titlePage, inv.document.sections[0].evenAndOdd], ['UNAVAILABLE:unread', 'UNAVAILABLE:unread'], 'absent -> UNAVAILABLE, not null');
});

// ---- the real driver ---------------------------------------------------------------------------------------------------

function editor(apiOpts) {
  const spy = { reads: 0 };
  const Api = wordApi(spy, apiOpts);
  const ctl = { wsHandler: null, ws: null };
  const frame = {
    url: () => 'https://ds.example/9.3.4-x/web-apps/apps/documenteditor/main/index.html',
    evaluate: async (fn, arg) => {
      if (arg && typeof arg.body === 'string') {
        try { return { ok: true, outcome: 'command-completed', result: run(Api, arg.body) ?? null }; } catch (err) { return { ok: false, outcome: 'call-threw', error: String(err) }; }
      }
      const src = String(fn);
      if (src.includes('asc_isDocumentCanSave')) return { ok: true, canSave: false };
      if (src.includes('pluginMethod_GetFileHTML() ||')) return HTML;
      return true;
    },
  };
  const ws = url => ({ url: () => url, handlers: {}, on(ev, cb) { this.handlers[ev] = cb; }, emit(ev, payload) { if (this.handlers[ev]) this.handlers[ev]({ payload }); } });
  const page = {
    on(ev, cb) { if (ev === 'websocket') ctl.wsHandler = cb; }, waitForFunction: async () => {}, waitForTimeout: async () => {}, frames: () => [frame],
    goto: async () => { ctl.ws = ws(`wss://ds.example/9.3.4-x/doc/42/c/?shardkey=KEY-${FILE}&EIO=4&transport=websocket`); ctl.wsHandler(ctl.ws); ctl.ws.emit('framereceived', `42${JSON.stringify(['message', { type: 'auth', result: 1 }])}`); },
    evaluate: async () => ({ ok: true, detail: 'requestClose-called' }),
  };
  const browser = { newPage: async () => page, close: async () => { if (ctl.ws && ctl.ws.handlers.close) ctl.ws.handlers.close(); } };
  return { spy, loadPlaywright: () => ({ ok: true, pw: { chromium: { launch: async () => browser } } }) };
}

const configSource = { kind: 'BROKER', getEditorConfig: async ({ fileId }) => ({ document: { fileType: 'docx', key: `KEY-${fileId}`, referenceData: { fileKey: fileId } }, documentServerUrl: 'https://ds.example/' }) };
const drivers = [];
after(async () => { for (const d of drivers) await d.close().catch(() => null); });

async function liveRead(apiOpts, request) {
  const ed = editor(apiOpts);
  const d = docx.createEuroOfficeDocxDriver({ configSource, loadPlaywright: ed.loadPlaywright, pollMs: 5, closeAckTimeoutMs: 200, timeoutMs: 2000 });
  drivers.push(d);
  const o = await d.open({ fileId: FILE, operation: 'READ' });
  assert.equal(o.ok, true, JSON.stringify(o));
  const r = request === undefined ? await d.readLive() : await d.readLive(null, request);
  await d.close();
  drivers.pop();
  return { r, spy: ed.spy, inv: r.ok ? normalizeInventory(r.payload) : null };
}

test('the handshake precondition: the fake serves manifests the handshake can parse; B21 is proven on word /5, /6, /7 and /8', () => {
  assert.equal(run(wordApi({ reads: 0 }), HANDSHAKE_BODY) !== undefined, true);
  // DS9346: the historical word /3 (9.3.4.60) chain this list used to carry is retired -- the accepted
  // entries are 9.3.5.0/5 (GH #292 S4 D-state) and, byte-identical, 9.3.5.0/6 (GH #378 U2b-2 review fix
  // #ref: the four pre-existing capability lists widen on the SAME byte-identity warrant GH #378's
  // own capability used), proven by docx-b21-read-handler-identity.test.cjs + docx-gh378-bridge-runtime-widen.test.cjs
  // GH #292 S4 COMPAT: word /4 = /3 + the next / link WRITE, every /3 handler byte-identical (docx-b21-read-handler-identity.test.cjs)
  // GH #292 S4 D-state: /5 and /6 are the accepted entries (/3 and /4 retired with their DS rollback points)
  // GH #428 B6: /7 widens the SAME five pre-existing lists onto a third entry (compatibility-only
  // release), byte-identity proven by docx-gh378-bridge-runtime-widen.test.cjs's own widening
  // warrant + (GH #428 B7) docx-gh428-protection-bridge-handler.test.cjs + docx-gh428-bridge-runtime-widen.test.cjs
  // GH #470 (card comment #ref): /8 widens the SAME six pre-existing lists onto a fourth entry
  // (the rev8-candidate adds exactly one NEW capability, every earlier handler byte-identical by
  // build-rev8.py's own additive-substitution construction), proven by
  // docx-gh470-runtime8-capability-widening.test.cjs.
  // GH #486 U2a: /9 widens the SAME six pre-existing lists onto a fifth
  // entry (build-rev9.py extends docx.hyperlink.remove.write/v1's own handler only; a difflib
  // opcode diff against the rev8 input confirms every other handler is byte-identical), proven by
  // docx-gh428-bridge-runtime-widen.test.cjs's updated widening assertions.
  // GH #485 U3 Unit C (owner GO for development): /10 widens the SAME six pre-existing lists
  // onto a sixth entry (build-rev10.py adds exactly one NEW capability, every earlier handler
  // byte-identical by construction), proven by docx-gh378-bridge-runtime-widen.test.cjs /
  // docx-gh428-bridge-runtime-widen.test.cjs's updated widening assertions.
  // GH #488: /11 widens the SAME six pre-existing lists onto a seventh entry (build-rev11.py adds
  // FOUR new capabilities, every earlier handler byte-identical by its own additive-substitution
  // construction against a SHA-pinned /10 input), proven by docx-gh470-runtime8-capability-
  // widening.test.cjs's generic export scan.
  // GH #443 U2: /12 widens the SAME six pre-existing lists onto an eighth entry (build-rev12.py
  // adds exactly ONE new capability, docx.shape.lineEnds.write/v1, every earlier handler
  // byte-identical by its own additive-substitution construction against a SHA-pinned /11 input),
  // proven by docx-gh470-runtime8-capability-widening.test.cjs's generic export scan.
  // GH #424 WRITE: /14 widens onto this list too -- build-rev14.py adds exactly ONE new
  // capability, docx.section.pageNumbering.write/v1, every earlier handler byte-identical
  // against a SHA-pinned /13 input, the SAME warrant every prior widening used.
  // GH #441 U-AF2: /17 widens the SAME pre-existing lists onto a further entry (build-rev17.py
  // adds exactly ONE new capability, docx.shape.textbox.autofit.write/v1, every earlier handler
  // byte-identical by its own additive-substitution construction against a SHA-pinned /16 input),
  // proven by docx-gh470-runtime8-capability-widening.test.cjs's generic export scan.
  // GH #453 D U2: /18 widens the SAME pre-existing lists onto a further entry (build-rev18.py adds
  // exactly ONE new capability, docx.chart.data.write/v1, every earlier handler byte-identical),
  // proven by the SAME generic export scan.
  // GH #507 U19: /19 widens the SAME pre-existing lists onto a further entry (build-rev19.py adds
  // docx.style.nextLink.clear/v1 and fixes two unrelated numbering handlers -- GH #508 -- every
  // OTHER handler, including this one, byte-identical by its own additive-substitution
  // construction against a SHA-pinned /18 input), proven by the SAME generic export scan.
  assert.deepEqual([...docx.B21_BRIDGE_READ_RUNTIMES], [`9.3.5|${VERIFIED_PATCH_ACCEPTED}`, '9.3.5|euro-office-bridge-word-v1/9.3.5.0/6', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/7', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/9', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/10', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/11', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/12', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/13', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/14', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/15', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/16', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/17', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/18', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/19']);
  assert.ok(Object.isFrozen(docx.B21_BRIDGE_READ_RUNTIMES));
});

test('SHARED DEFAULT UNCHANGED: readLive() on word /3 reads the Bridge once and the WRITE family gets a known state', async () => {
  const { r, spy, inv } = await liveRead({ patchVersion: VERIFIED_PATCH_ACCEPTED });
  assert.equal(r.ok, true, r.detail);
  assert.equal(r.payload.runtime.internalGate.sectionVariant, true);
  assert.equal(spy.reads, 1);
  assert.deepEqual([inv.document.sections[0].titlePage, inv.document.sections[0].evenAndOdd], [true, false]);
});

test('RUNTIME GATE: without the B21 Bridge READ capability (word /1, word /2, or a fully unknown runtime) readLive() never calls the Bridge for it -> UNAVAILABLE:runtime-not-verified', async () => {
  for (const [label, patchVersion] of [['word /1 (no B21 capability)', VERIFIED_PATCH], ['word /2 (no B21 capability)', VERIFIED_PATCH_V2], ['fully unknown', 'euro-office-bridge-word-v1/9.3.4.60/4']]) {
    const { r, spy, inv } = await liveRead({ patchVersion });
    assert.equal(r.ok, true, r.detail);
    assert.equal(r.payload.runtime.internalGate.sectionVariant, false, label);
    assert.equal(spy.reads, 0, label);
    assert.deepEqual([inv.document.sections[0].titlePage, inv.document.sections[0].evenAndOdd], ['UNAVAILABLE:runtime-not-verified', 'UNAVAILABLE:runtime-not-verified'], label);
  }
});

test('OPT-OUT: readLive({ includeSectionVariantState: false }) on word /3 calls the Bridge 0 times', async () => {
  const { r, spy, inv } = await liveRead({ patchVersion: VERIFIED_PATCH_ACCEPTED }, { includeSectionVariantState: false });
  assert.equal(r.ok, true, r.detail);
  assert.equal(spy.reads, 0);
  assert.equal(inv.document.sections[0].titlePage, 'UNAVAILABLE:not-requested');
  assert.equal(inv.document.sections[0].header.default.paras[0].text, 'Head');
});

test('PRODUCT READ: the six accepted DOCX operations call the Bridge READ 0 times, with output IDENTICAL to a default-read projection (on word /3, where the control DOES read it)', async () => {
  const OPS = ['read_text', 'read_formatting', 'read_tables', 'read_headers_footers', 'read_page_setup', 'read_bookmarks'];
  const tool = (forceDefault, spies) => createReadTool('docx', { configSource, loadPlaywright: () => ({ ok: true }), createDriver: () => {
    const ed = editor({ patchVersion: VERIFIED_PATCH_ACCEPTED });
    spies.push(ed.spy);
    const d = docx.createEuroOfficeDocxDriver({ configSource, loadPlaywright: ed.loadPlaywright, pollMs: 5, closeAckTimeoutMs: 200, timeoutMs: 2000 });
    if (forceDefault) { const real = d.readLive.bind(d); d.readLive = () => real(); } // the control: the shared default read
    drivers.push(d);
    return d;
  } });
  const productSpies = [];
  const controlSpies = [];
  for (const op of OPS) {
    const p = await tool(false, productSpies).handler({ fileId: FILE, operation: op });
    const c = await tool(true, controlSpies).handler({ fileId: FILE, operation: op });
    assert.equal(p.ok, true, JSON.stringify(p));
    assert.deepEqual(p.result, c.result, `${op}: READ_OUTPUT_PARITY`);
  }
  assert.deepEqual(productSpies.map(s => s.reads), [0, 0, 0, 0, 0, 0], 'ACCEPTED_DOCX_BRIDGE_READS=0');
  assert.deepEqual(controlSpies.map(s => s.reads), [1, 1, 1, 1, 1, 1], 'positive control: the default read does call the Bridge, once');
});

// ---- the WRITE family: unknown -> fail closed ------------------------------------------------------------------------

const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const part = (...texts) => ({ paras: texts.map(t => ({ text: t, props: { ...PLAIN }, alignment: 'left' })) });
const sec = h => ({ header: { default: null, even: null, title: null, ...h }, footer: { default: null, even: null, title: null }, titlePage: false });

async function hfRun(script) {
  const s = createStore([{ text: 'Body first.', props: { ...PLAIN } }], { doc: { sections: [sec({ default: part('Old') })], evenAndOdd: false } });
  let t = 0;
  const driver = createFakeDocxDriver(s, script);
  const result = await withSession({ driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } },
    docxAdapter, createExecutor({ id: 'b21', steps: [{ intent: 'edit_header', section: { index: 0, of: 1 }, text: 'New', variant: 'default' }] }));
  return { result, x: result.execution, m: result.metrics };
}

test('UNKNOWN STATE -> REFUSE before dispatch: a default-variant header edit with an unavailable section state writes nothing', async () => {
  const known = await hfRun({});
  assert.equal(known.x.appliedOperations[0].status, OPERATION_STATUS.APPLIED, 'positive control: a known state still edits');
  const { x, m } = await hfRun({ flagsUnreadable: true });
  assert.equal(x.appliedOperations[0].status, OPERATION_STATUS.FAILED);
  assert.deepEqual([m.writes, m.commands], [0, 0]);
  assert.match(JSON.stringify(x.appliedOperations[0].evidence), /section-variant-state-unavailable-section-0/);
});

test('PRESERVATION: unknown-before == unknown-after is NOT preserved; a real false == false is', () => {
  const op = { variant: 'default', sectionIndex: 0 };
  const u = 'UNAVAILABLE:runtime-not-verified';
  assert.deepEqual(hf.flagChanges([{ titlePage: u, evenAndOdd: u }], [{ titlePage: u, evenAndOdd: u }], op), ['0:titlePage-unknown', '0:evenAndOdd-unknown']);
  assert.deepEqual(hf.flagChanges([{ titlePage: false, evenAndOdd: false }], [{ titlePage: false, evenAndOdd: false }], op), []);
});

// ---- WRITE-path dispatch gate -----------------------------------------------------------------------------------------

test('WRITE RUNTIME GATE: a title/even command carries bridgeSectionVariantRead and the driver refuses it off word /3, before anything is sent; default carries neither flag', () => {
  const target = v => ({ kind: 'section_part', sectionIndex: 0, sectionCount: 1, part: 'header', variant: v, create: false, activate: false });
  for (const v of ['title', 'even']) {
    const cmd = hf.lower({ intent: 'edit_header', text: 'x' }, target(v));
    assert.equal(cmd.meta.bridgeSectionVariantRead, true);
    for (const runtime of [`9.3.4|${VERIFIED_PATCH}`, `9.3.4|${VERIFIED_PATCH_V2}`, '9.3.4|euro-office-bridge-word-v1/9.3.4.60/4', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/3', '9.3.5|euro-office-bridge-word-v1/9.3.5.0/4', null]) {
      const refused = docx.internalWriteRefusal(cmd, runtime);
      assert.deepEqual([refused.ok, refused.dispatched, refused.outcome, refused.proven], [false, false, 'b21-bridge-read-runtime-not-proven', [...docx.B21_BRIDGE_READ_RUNTIMES]], String(runtime));
    }
    assert.equal(docx.internalWriteRefusal(cmd, `9.3.5|${VERIFIED_PATCH_ACCEPTED}`), null, 'the accepted 9.3.5.0/5 runtime: let through');
  }
  const d = hf.lower({ intent: 'edit_header', text: 'x' }, target('default'));
  assert.equal(d.meta.bridgeSectionVariantRead, undefined);
  assert.equal(d.meta.internal, undefined);
});
