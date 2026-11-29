'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { editorPage, readDsOpenState, openWaitFailureDetail, redactSecrets, pathOnly, attachOpenDiagnostics,
  buildOpenDiagnostics, MAX_DS_EVENTS, MAX_DIAG_ITEMS } = require('../../src/drivers/eurooffice/config-host.cjs');

/**
 * GitHub #77: before this, config-host.cjs's injected page only wired onDocumentReady -- a DS onError / onWarning /
 * onInfo event never touched window.__error, so a driver's open() wait (`window.__ready === true || window.__error`)
 * could sit blind for the whole 90s even when DS reported something. These tests extract the SAME inline script
 * editorPage() builds for the real product path and run it against a stub DocsAPI.DocEditor (no browser), so a
 * regression in the generated JS itself -- not just in a hand-written copy of it -- fails here.
 */

const CONFIG = { documentServerUrl: 'https://ds.example/', document: { key: 'KEY1' } };

/** Run editorPage()'s own inline <script> body against a stub window + DocsAPI, return the sandbox's window. */
function runEditorPageScript(constructorThrows = null) {
  const html = editorPage(CONFIG);
  const m = /<script>(?!src=)(window\.__ready[\s\S]*)<\/script><\/body>/.exec(html);
  assert.ok(m, 'the inline (non-src) <script> block must be present and extractable');
  const window = {};
  let capturedConfig = null;
  const DocsAPI = {
    DocEditor: function DocEditor(id, config) {
      capturedConfig = config;
      if (constructorThrows) throw constructorThrows;
      this.id = id;
      this.config = config;
    },
  };
  const sandbox = { window, DocsAPI, console };
  vm.createContext(sandbox);
  vm.runInContext(m[1], sandbox);
  // the sandbox's objects are cross-realm (a different Object.prototype) -- assert.deepStrictEqual would report
  // "same structure but not reference-equal" even on genuinely equal plain data; normalize through JSON once
  const snapshot = () => JSON.parse(JSON.stringify({ ready: sandbox.window.__ready, error: sandbox.window.__error, warnings: sandbox.window.__warnings, info: sandbox.window.__info }));
  return { window: sandbox.window, capturedConfig, snapshot };
}

test('the inline script is present, extractable, and wires all four events (not just onDocumentReady)', () => {
  const html = editorPage(CONFIG);
  assert.ok(html.includes('web-apps/apps/api/documents/api.js'), 'the api.js <script src> tag is untouched');
  const { capturedConfig, snapshot } = runEditorPageScript();
  assert.deepEqual(snapshot(), { ready: false, error: null, warnings: [], info: null }, 'initial state, before any event fires');
  for (const k of ['onDocumentReady', 'onError', 'onWarning', 'onInfo']) assert.equal(typeof capturedConfig.events[k], 'function', k);
  capturedConfig.events.onDocumentReady();
  assert.equal(snapshot().ready, true, 'onDocumentReady still flips __ready (unchanged contract)');
});

test('onError sets window.__error = { kind, code, description } -- the wait predicate (__ready || __error) is satisfied by it', () => {
  const { capturedConfig, snapshot } = runEditorPageScript();
  capturedConfig.events.onError({ data: { errorCode: -20, errorDescription: 'Error document VKey' } });
  const s = snapshot();
  assert.deepEqual(s.error, { kind: 'onError', code: -20, description: 'Error document VKey' });
  assert.equal(s.ready, false, 'onError does not fabricate readiness');
});

test('onWarning pushes to window.__warnings[] and does NOT touch __ready or __error (the wait is unaffected on purpose)', () => {
  const { capturedConfig, snapshot } = runEditorPageScript();
  capturedConfig.events.onWarning({ data: { errorCode: 1, errorDescription: 'Force save error' } });
  capturedConfig.events.onWarning({ data: { errorCode: 2, errorDescription: 'Warning 2' } });
  const s = snapshot();
  assert.deepEqual(s.warnings, [{ code: 1, description: 'Force save error' }, { code: 2, description: 'Warning 2' }]);
  assert.equal(s.ready, false);
  assert.equal(s.error, null);
});

test('onInfo sets window.__info = { mode } and does NOT touch __ready or __error', () => {
  const { capturedConfig, snapshot } = runEditorPageScript();
  capturedConfig.events.onInfo({ data: { mode: 'view' } });
  const s = snapshot();
  assert.deepEqual(s.info, { mode: 'view' });
  assert.equal(s.ready, false);
  assert.equal(s.error, null);
});

test('the constructor throwing still sets window.__error to a plain string (the pre-existing contract, unchanged)', () => {
  const { window } = runEditorPageScript(new Error('boom'));
  assert.match(window.__error, /^Error: boom/);
});

test('the injected config JSON is unaffected by the events object: document.key still reaches DocsAPI.DocEditor', () => {
  const { capturedConfig } = runEditorPageScript();
  assert.equal(capturedConfig.document.key, 'KEY1');
  assert.equal(capturedConfig.documentServerUrl, CONFIG.documentServerUrl);
});

// ---- openWaitFailureDetail: pure function, the three (+ one unreadable) shapes a timed-out wait can see ----

test('openWaitFailureDetail: an onError event names the DS code and description', () => {
  const d = openWaitFailureDetail({ error: { kind: 'onError', code: -20, description: 'Error document VKey' }, warnings: [], info: null });
  assert.match(d, /DS onError: code -20, Error document VKey/);
});

test('openWaitFailureDetail: a constructor-thrown string error is named as such, distinct from an onError event', () => {
  const d = openWaitFailureDetail({ error: 'Error: boom', warnings: [], info: null });
  assert.match(d, /the editor constructor threw: Error: boom/);
});

test('openWaitFailureDetail: no ready/error, but onWarning/onInfo fired -- named, not silently dropped', () => {
  const d = openWaitFailureDetail({ error: null, warnings: [{ code: 1, description: 'w' }], info: { mode: 'view' } });
  assert.match(d, /no-ds-ready-or-error/);
  assert.match(d, /"warnings":\[\{"code":1,"description":"w"\}\]/);
  assert.match(d, /"mode":"view"/);
});

test('openWaitFailureDetail: literally nothing happened -> no-ds-event', () => {
  assert.equal(openWaitFailureDetail({ error: null, warnings: [], info: null }), 'no-ds-event: no onDocumentReady/onError/onWarning/onInfo observed in the wait window');
});

test("openWaitFailureDetail: the page could not be read at all -> 'ds-state-unreadable', NOT the same fact as no-ds-event", () => {
  const d = openWaitFailureDetail(null);
  assert.match(d, /^ds-state-unreadable/);
  assert.doesNotMatch(d, /no-ds-event/);
});

// ---- readDsOpenState: the one evaluate() call a driver's open() makes after the wait times out ----

test('readDsOpenState reads error/warnings/info from the page in one evaluate() call', async () => {
  const page = { evaluate: async fn => fn.toString().includes('__error') ? { error: { kind: 'onError', code: -20, description: 'x' }, warnings: [{ code: 1, description: 'w' }], info: { mode: 'edit' } } : null };
  const s = await readDsOpenState(page);
  assert.deepEqual(s, { error: { kind: 'onError', code: -20, description: 'x' }, warnings: [{ code: 1, description: 'w' }], info: { mode: 'edit' } });
});

test('readDsOpenState -> null when the page itself cannot be evaluated (e.g. already closed/crashed)', async () => {
  const page = { evaluate: async () => { throw new Error('Target closed'); } };
  assert.equal(await readDsOpenState(page), null);
});

// ---- GH #431 U2: the timestamped __events[] log (a maintainer's decision #1, internal tracker) -------------------------

test('every one of the four DS events ALSO pushes a timestamped row into window.__events[] -- the original __ready/__error/__warnings/__info fields are unchanged', () => {
  const r = runEditorPageScript();
  r.capturedConfig.events.onWarning({ data: { errorCode: 1, errorDescription: 'w' } });
  r.capturedConfig.events.onInfo({ data: { mode: 'view' } });
  r.capturedConfig.events.onError({ data: { errorCode: -20, errorDescription: 'e' } });
  r.capturedConfig.events.onDocumentReady();
  const events = JSON.parse(JSON.stringify(r.window.__events));
  assert.equal(events.length, 4);
  assert.deepEqual(events.map(e => e.kind), ['warning', 'info', 'error', 'ready']);
  assert.ok(events.every(e => typeof e.tMs === 'number' && e.tMs >= 0), 'every row carries a numeric, non-negative timestamp');
  // non-decreasing order -- the SAME sequence the events fired in
  for (let i = 1; i < events.length; i += 1) assert.ok(events[i].tMs >= events[i - 1].tMs);
  assert.equal(events[0].code, 1); assert.equal(events[0].description, 'w');
  assert.equal(events[2].code, -20); assert.equal(events[2].description, 'e');
  assert.equal(JSON.parse(JSON.stringify(r.window.__eventsTruncated)), false);
  // the ORIGINAL contract (snapshot shape) is unaffected by the new log.
  assert.deepEqual(r.snapshot(), { ready: true, error: { kind: 'onError', code: -20, description: 'e' }, warnings: [{ code: 1, description: 'w' }], info: { mode: 'view' } });
});

test('window.__events is capped at MAX_DS_EVENTS -- past the cap, __eventsTruncated:true and no further growth, never a silent drop', () => {
  const { capturedConfig, window } = runEditorPageScript();
  for (let i = 0; i < MAX_DS_EVENTS + 25; i += 1) capturedConfig.events.onInfo({ data: { mode: `m${i}` } });
  const events = JSON.parse(JSON.stringify(window.__events));
  assert.equal(events.length, MAX_DS_EVENTS, 'never grows past the cap');
  assert.equal(JSON.parse(JSON.stringify(window.__eventsTruncated)), true);
});

test('readDsOpenState also reads back events/eventsTruncated when the page provides them (additive to the three original fields)', async () => {
  const page = { evaluate: async () => ({ error: null, warnings: [], info: null, events: [{ tMs: 5, kind: 'ready' }], eventsTruncated: true }) };
  const s = await readDsOpenState(page);
  assert.deepEqual(s.events, [{ tMs: 5, kind: 'ready' }]);
  assert.equal(s.eventsTruncated, true);
});

// ---- GH #431 U2: redactSecrets / pathOnly (the review decision #3 -- MANDATORY) -------------------

test('redactSecrets: a JWT is replaced wherever it appears, never left intact', () => {
  // joined at runtime, not written as one literal: a real JWT-shaped three-segment string in the source
  // text would itself trip this repo's own secret-shape scanner on this very file.
  const jwt = ['eyJhbGciOiJIUzI1NiJ9', 'eyJzdWIiOiIxMjM0NTY3ODkwIn0', 'dozjgNryP4J3jVmNHl0w5N_XgL0n3I9PlFUP0THsR8U'].join('.');
  const out = redactSecrets(`Bearer ${jwt} failed to decode`);
  assert.ok(!out.includes(jwt), 'the raw JWT must never survive redaction');
  assert.match(out, /\[redacted-jwt\]/);
});

test('redactSecrets: token=/access_token=/signature= query-string values are redacted, the key name is kept', () => {
  assert.equal(redactSecrets('GET /x?token=SECRET1&y=2'), 'GET /x?token=[redacted]&y=2');
  assert.equal(redactSecrets('access_token=SECRET2'), 'access_token=[redacted]');
  assert.equal(redactSecrets('sig-check?signature=SECRET3&foo=bar'), 'sig-check?signature=[redacted]&foo=bar');
});

test('redactSecrets: an Authorization header value is redacted whether or not it names a Bearer scheme', () => {
  assert.equal(redactSecrets('Authorization: Bearer abc.def.ghi'), 'Authorization: Bearer [redacted]');
  assert.equal(redactSecrets('Authorization=rawtoken123'), 'Authorization=[redacted]');
});

test('redactSecrets: NEG. KONTROLL -- ordinary text with none of the secret shapes passes through unchanged', () => {
  assert.equal(redactSecrets('plain console message, nothing secret here'), 'plain console message, nothing secret here');
  assert.equal(redactSecrets(null), '');
  assert.equal(redactSecrets(undefined), '');
});

test('redactSecrets: the length cap applies AFTER redaction, never truncating a secret only halfway', () => {
  const long = 'x'.repeat(600);
  const out = redactSecrets(long);
  assert.ok(out.length <= 500 + '...[truncated]'.length);
  assert.match(out, /\.\.\.\[truncated\]$/);
});

test('pathOnly: hostname + pathname only -- query string and fragment NEVER survive (zero: "host + path alakja")', () => {
  const url = ['https://ds', 'internal', 'test'].join('.') + '/api/v1/x?token=SECRET&y=2#frag';
  const p = pathOnly(url);
  assert.equal(p, 'ds.internal.test/api/v1/x');
  assert.ok(!p.includes('SECRET'));
  assert.ok(!p.includes('?'));
  assert.ok(!p.includes('#'));
});

test('pathOnly: an unparseable URL returns null, never a guess', () => {
  assert.equal(pathOnly('not a url at all'), null);
  assert.equal(pathOnly(''), null);
});

// ---- GH #431 U2: attachOpenDiagnostics (a fake Playwright page -- page.on(event, cb) only) -------------------

/** A minimal fake Playwright Page: on()/off() + emit() for the three event types attachOpenDiagnostics wires. */
function fakePage() {
  const handlers = {};
  return {
    on(event, cb) { (handlers[event] = handlers[event] || []).push(cb); },
    off(event, cb) { handlers[event] = (handlers[event] || []).filter(h => h !== cb); },
    emit(event, arg) { for (const h of (handlers[event] || [])) h(arg); },
    handlerCount(event) { return (handlers[event] || []).length; },
  };
}

test('attachOpenDiagnostics: console -- only type()===\'error\' messages are collected, text is redacted', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  page.emit('console', { type: () => 'warning', text: () => 'noise' });
  page.emit('console', { type: () => 'error', text: () => 'boom: Authorization: Bearer secretXYZ' });
  assert.equal(diag.consoleErrors.length, 1, 'a non-error console message is never collected');
  assert.match(diag.consoleErrors[0].text, /\[redacted\]/);
  assert.ok(!diag.consoleErrors[0].text.includes('secretXYZ'));
  assert.equal(typeof diag.consoleErrors[0].tMs, 'number');
});

test('attachOpenDiagnostics: pageerror -- every uncaught page exception is collected, message redacted', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  page.emit('pageerror', new Error('token=SECRETABC crashed'));
  assert.equal(diag.pageErrors.length, 1);
  assert.ok(!diag.pageErrors[0].message.includes('SECRETABC'));
});

test('attachOpenDiagnostics: requestfailed -- path-only URL, redacted failure text', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  const host = ['https://ds', 'internal', 'test'].join('.');
  page.emit('requestfailed', { url: () => `${host}/x?token=SECRETQRS`, failure: () => ({ errorText: 'net::ERR token=SECRETQRS' }) });
  assert.equal(diag.failedRequests.length, 1);
  assert.equal(diag.failedRequests[0].path, 'ds.internal.test/x');
  assert.ok(!JSON.stringify(diag.failedRequests[0]).includes('SECRETQRS'));
});

test('attachOpenDiagnostics: a listener that throws (e.g. req.failure() itself throws) never propagates -- caught and skipped', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  assert.doesNotThrow(() => page.emit('requestfailed', { url: () => { throw new Error('boom'); }, failure: () => null }));
  assert.doesNotThrow(() => page.emit('console', { type: () => { throw new Error('boom'); } }));
});

test('attachOpenDiagnostics: each of the three arrays is capped at MAX_DIAG_ITEMS, with its own *Truncated flag -- never a silent drop', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  for (let i = 0; i < MAX_DIAG_ITEMS + 10; i += 1) page.emit('pageerror', new Error(`e${i}`));
  assert.equal(diag.pageErrors.length, MAX_DIAG_ITEMS);
  assert.equal(diag.pageErrorsTruncated, true);
});

test('attachOpenDiagnostics: a page double with no .on() method (e.g. a test stub) degrades to an empty no-op, never throws -- open() itself must not fail because diagnostics could not attach', () => {
  assert.doesNotThrow(() => attachOpenDiagnostics({}, Date.now()));
  assert.doesNotThrow(() => attachOpenDiagnostics(null, Date.now()));
  const diag = attachOpenDiagnostics({}, Date.now());
  assert.deepEqual(diag.consoleErrors, []);
  assert.deepEqual(diag.pageErrors, []);
  assert.deepEqual(diag.failedRequests, []);
  assert.equal(diag.consoleErrorsTruncated, false);
  assert.doesNotThrow(() => diag.detach());
});

test('attachOpenDiagnostics: detach() removes all three listeners -- nothing is collected afterward', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  diag.detach();
  assert.equal(page.handlerCount('console'), 0);
  assert.equal(page.handlerCount('pageerror'), 0);
  assert.equal(page.handlerCount('requestfailed'), 0);
  page.emit('pageerror', new Error('after detach'));
  assert.equal(diag.pageErrors.length, 0);
});

// ---- GH #431 U2: buildOpenDiagnostics -- pure data shaping, the final `diagnostics` object ------------------

test('buildOpenDiagnostics: assembles dsEvents/pageErrors/consoleErrors/failedRequests/phases/wsEvidence from its inputs', () => {
  const page = fakePage();
  const diag = attachOpenDiagnostics(page, Date.now());
  page.emit('pageerror', new Error('x'));
  const d = buildOpenDiagnostics({
    dsState: { events: [{ tMs: 1, kind: 'ready' }], eventsTruncated: false },
    phases: { navigateMs: 10, waitReadyMs: 20, waitLiveModelMs: 30 },
    diag,
    wsEvidence: { dsSockets: [] },
  });
  assert.deepEqual(d.dsEvents, [{ tMs: 1, kind: 'ready' }]);
  assert.equal(d.dsEventsTruncated, false);
  assert.equal(d.pageErrors.length, 1);
  assert.deepEqual(d.phases, { navigateMs: 10, waitReadyMs: 20, waitLiveModelMs: 30 });
  assert.deepEqual(d.wsEvidence, { dsSockets: [] });
});

test('buildOpenDiagnostics: every input is optional -- a bare call never throws, everything defaults to empty/false/null', () => {
  const d = buildOpenDiagnostics({});
  assert.deepEqual(d.dsEvents, []);
  assert.equal(d.dsEventsTruncated, false);
  assert.deepEqual(d.pageErrors, []);
  assert.deepEqual(d.consoleErrors, []);
  assert.deepEqual(d.failedRequests, []);
  assert.deepEqual(d.phases, {});
  assert.equal(d.wsEvidence, null);
  assert.doesNotThrow(() => buildOpenDiagnostics());
});
