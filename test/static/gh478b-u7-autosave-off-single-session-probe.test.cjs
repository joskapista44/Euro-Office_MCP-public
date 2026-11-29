'use strict';

/**
 * GH #478b U7 point 2: offline-only checks on
 * test/live/gh478b-u7-autosave-off-single-session-probe.live.cjs -- the harness itself needs a
 * real DS session + a real browser and is NOT run here. Covers `pageFromBrowser` and
 * `injectAutoSaveGap`'s own error/success branches, mocked at the Playwright boundary (a fake
 * Browser/Frame), since the real in-page `autoSaveGap` write can only run inside a real editor.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/gh478b-u7-autosave-off-single-session-probe.live.cjs';
const skip = needsPrivate('test/live/gh478b-u7-autosave-off-single-session-probe.live.cjs', 'test/live/xlsx-w1-write-range.live.cjs', 'test/live/docx-rewrite.live.cjs');

test('the harness module loads without throwing -- every require resolves', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
  const h = require(HARNESS);
  for (const name of ['loadedWithCapturedBrowser', 'pageFromBrowser', 'injectAutoSaveGap', 'round', 'runInEditorCommand', 'API_SAVE_BODY', 'roundWithApiSave', 'callAscSaveViaFrame', 'callApiSaveViaFrame', 'roundWithAscSave', 'roundWithApiSaveViaFrame', 'injectAutoSaveGapDocx', 'roundDocx']) {
    assert.notEqual(h[name], undefined, name);
  }
});

function fakeBrowser(contexts) {
  return { contexts: () => contexts };
}
function fakeContext(pages) {
  return { pages: () => pages };
}
function fakePage(frames) {
  return { frames: () => frames };
}
function fakeFrame(url, evaluateImpl) {
  return { url: () => url, evaluate: evaluateImpl };
}

// ---- pageFromBrowser ---------------------------------------------------------------------------

test('pageFromBrowser: the default context\'s own page (what browser.newPage() created)', { skip }, () => {
  const h = require(HARNESS);
  const page = fakePage([]);
  const browser = fakeBrowser([fakeContext([page])]);
  assert.equal(h.pageFromBrowser(browser), page);
});

test('pageFromBrowser: no contexts at all -- null, never a guessed page -- contrasts the found case above', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.pageFromBrowser(fakeBrowser([])), null);
});

test('pageFromBrowser: a context with no pages is skipped, a LATER context with one is found', { skip }, () => {
  const h = require(HARNESS);
  const page = fakePage([]);
  const browser = fakeBrowser([fakeContext([]), fakeContext([page])]);
  assert.equal(h.pageFromBrowser(browser), page);
});

// ---- injectAutoSaveGap --------------------------------------------------------------------------

test('injectAutoSaveGap: success -- before/after both read back from the SAME in-page call, never assumed from the call succeeding', { skip }, async () => {
  const h = require(HARNESS);
  // emulate Playwright's own frame.evaluate(fn, arg) contract: calls fn(arg) WITH `window`
  // available in fn's own closure (fn itself is `injectAutoSaveGap`'s literal callback, which
  // reads `window.editor` -- never redefined here, just given a `window` to read).
  const realEvaluate = async (fn, arg) => {
    global.window = { editor: { autoSaveGap: 300 } };
    try { return fn(arg); } finally { delete global.window; }
  };
  const frame = { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
  const page = fakePage([frame]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.injectAutoSaveGap(browser, 0);
  assert.equal(r.ok, true);
  assert.equal(r.before, 300);
  assert.equal(r.after, 0);
});

test('injectAutoSaveGap: no page on the browser at all -- a named refusal, never a throw', { skip }, async () => {
  const h = require(HARNESS);
  const r = await h.injectAutoSaveGap(fakeBrowser([]), 0);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'no-page-found-on-captured-browser');
});

test('injectAutoSaveGap: a page with no spreadsheeteditor frame -- a named refusal, contrasts the no-page case above', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/documenteditor/main.html', async () => ({}))]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.injectAutoSaveGap(browser, 0);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'no-spreadsheet-frame-found');
});

test('injectAutoSaveGap: a throwing frame.evaluate() (e.g. a detached frame) is absorbed, never crashes the round', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/spreadsheeteditor/main.html', async () => { throw new Error('detached'); })]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.injectAutoSaveGap(browser, 0);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'detached');
});

// ---- runInEditorCommand / API_SAVE_BODY (a maintainer's own #ref LIVE-measurement ask) ---------------

test('API_SAVE_BODY is a syntactically valid function body (new Function(body) does not throw)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new Function(h.API_SAVE_BODY));
});

/** emulates Playwright's frame.evaluate(fn, {body, limit}) contract -- `fn` IS
 * runInEditorCommand's own literal callback, which builds `new Function(src)` and calls
 * `e.callCommand(builtFn, true, cb)`. The mock controls what `callCommand` itself does. */
function mockCallCommandFrame(callCommandImpl) {
  const realEvaluate = async (fn, arg) => {
    global.window = { editor: { callCommand: callCommandImpl } };
    try { return await fn(arg); } finally { delete global.window; }
  };
  return { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
}

test('runInEditorCommand: success -- the built function\'s own return value comes back as `result`', { skip }, async () => {
  const h = require(HARNESS);
  const frame = mockCallCommandFrame((fn, flag, cb) => cb(fn()));
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.runInEditorCommand(browser, 'return { called: true, returned: true };');
  assert.equal(r.ok, true);
  assert.deepEqual(r.result, { called: true, returned: true });
});

test('runInEditorCommand: API_SAVE_BODY itself, run through the SAME mock -- Api undefined names the gap, never throws', { skip }, async () => {
  const h = require(HARNESS);
  const frame = mockCallCommandFrame((fn, flag, cb) => cb(fn()));
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  // `Api` is not defined in this mock's global scope -- the body's own `typeof Api === 'undefined'`
  // guard must catch this, not throw a ReferenceError up through callCommand.
  const r = await h.runInEditorCommand(browser, h.API_SAVE_BODY);
  assert.equal(r.ok, true);
  assert.deepEqual(r.result, { called: false, detail: 'Api.Save-not-a-function' });
});

test('runInEditorCommand: no callCommand on the editor object -- a named refusal, contrasts the success case above', { skip }, async () => {
  const h = require(HARNESS);
  const realEvaluate = async (fn, arg) => { global.window = { editor: {} }; try { return await fn(arg); } finally { delete global.window; } };
  const frame = { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.runInEditorCommand(browser, 'return 1;');
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'callcommand-unavailable');
});

test('runInEditorCommand: callCommand throws synchronously -- absorbed, never crashes the round', { skip }, async () => {
  const h = require(HARNESS);
  const frame = mockCallCommandFrame(() => { throw new Error('callCommand threw'); });
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.runInEditorCommand(browser, 'return 1;');
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'callCommand threw');
});

test('runInEditorCommand: callCommand never calls its own callback -- times out rather than hanging forever', { skip }, async () => {
  const h = require(HARNESS);
  const frame = mockCallCommandFrame(() => {}); // the callback is simply never invoked
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.runInEditorCommand(browser, 'return 1;', 20);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'command-callback-timeout');
});

test('runInEditorCommand: no page on the browser at all -- the SAME named refusal injectAutoSaveGap gives, not a different one', { skip }, async () => {
  const h = require(HARNESS);
  const r = await h.runInEditorCommand(fakeBrowser([]), 'return 1;');
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'no-page-found-on-captured-browser');
});

// ---- callAscSaveViaFrame (a maintainer's own #ref LIVE finding: v3's callCommand attempt never ------
// ---- reached asc_Save -- v4 calls it via a direct frame.evaluate instead, like injectAutoSaveGap)

test('callAscSaveViaFrame: success -- window.editor.asc_Save found and called with (true, true)', { skip }, async () => {
  const h = require(HARNESS);
  let calledWith = null;
  const realEvaluate = async fn => {
    global.window = { editor: { asc_Save: (...a) => { calledWith = a; } } };
    try { return fn(); } finally { delete global.window; }
  };
  const frame = { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.callAscSaveViaFrame(browser);
  assert.deepEqual(r, { called: true });
  assert.deepEqual(calledWith, [true, true]);
});

test('callAscSaveViaFrame: editor object found, but no asc_Save on it -- a named refusal, never a throw', { skip }, async () => {
  const h = require(HARNESS);
  const realEvaluate = async fn => { global.window = { editor: {} }; try { return fn(); } finally { delete global.window; } };
  const frame = { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.callAscSaveViaFrame(browser);
  assert.deepEqual(r, { called: false, detail: 'asc_Save-not-a-function' });
});

test('callAscSaveViaFrame: no page on the browser at all -- the SAME `{called, detail}` shape, not a different one for lookup failures', { skip }, async () => {
  const h = require(HARNESS);
  const r = await h.callAscSaveViaFrame(fakeBrowser([]));
  assert.deepEqual(r, { called: false, detail: 'no-page-found-on-captured-browser' });
});

test('callAscSaveViaFrame: a page with no spreadsheeteditor frame -- a named refusal, contrasts the no-page case above', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/documenteditor/main.html', async () => ({}))]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.callAscSaveViaFrame(browser);
  assert.deepEqual(r, { called: false, detail: 'no-spreadsheet-frame-found' });
});

test('callAscSaveViaFrame: a throwing frame.evaluate() (e.g. a detached frame) is absorbed, never crashes the round', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/spreadsheeteditor/main.html', async () => { throw new Error('detached'); })]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.callAscSaveViaFrame(browser);
  assert.deepEqual(r, { called: false, detail: 'detached' });
});

// ---- callApiSaveViaFrame (a maintainer's own #ref ask, independent cross-check of Api.Save() via ----
// ---- window.Api on the SAME direct frame.evaluate path, never callCommand) ---------------------

test('callApiSaveViaFrame: success -- window.Api.Save found and called, its return value reported', { skip }, async () => {
  const h = require(HARNESS);
  const realEvaluate = async fn => { global.window = { Api: { Save: () => true } }; try { return fn(); } finally { delete global.window; } };
  const frame = { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.callApiSaveViaFrame(browser);
  assert.deepEqual(r, { called: true, returned: true });
});

test('callApiSaveViaFrame: no window.Api in this context -- a named refusal, never a throw (the measurement zero asked for)', { skip }, async () => {
  const h = require(HARNESS);
  const realEvaluate = async fn => { global.window = {}; try { return fn(); } finally { delete global.window; } };
  const frame = { url: () => 'https://ds.example/doc/spreadsheeteditor/main.html', evaluate: realEvaluate };
  const browser = fakeBrowser([fakeContext([fakePage([frame])])]);
  const r = await h.callApiSaveViaFrame(browser);
  assert.deepEqual(r, { called: false, detail: 'Api.Save-not-a-function-via-window' });
});

test('callApiSaveViaFrame: no page on the browser at all -- the SAME `{called, detail}` shape as callAscSaveViaFrame', { skip }, async () => {
  const h = require(HARNESS);
  const r = await h.callApiSaveViaFrame(fakeBrowser([]));
  assert.deepEqual(r, { called: false, detail: 'no-page-found-on-captured-browser' });
});

test('callApiSaveViaFrame: a throwing frame.evaluate() is absorbed, never crashes the round', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/spreadsheeteditor/main.html', async () => { throw new Error('detached'); })]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.callApiSaveViaFrame(browser);
  assert.deepEqual(r, { called: false, detail: 'detached' });
});

// ---- injectAutoSaveGapDocx (GH #478b U7 point 3 gap 3, a maintainer's #ref ask) ----------------------

test('injectAutoSaveGapDocx: success -- matches the documenteditor frame, not spreadsheeteditor', { skip }, async () => {
  const h = require(HARNESS);
  const realEvaluate = async (fn, arg) => {
    global.window = { editor: { autoSaveGap: 300 } };
    try { return fn(arg); } finally { delete global.window; }
  };
  const frame = { url: () => 'https://ds.example/doc/documenteditor/main.html', evaluate: realEvaluate };
  const page = fakePage([frame]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.injectAutoSaveGapDocx(browser, 0);
  assert.equal(r.ok, true);
  assert.equal(r.before, 300);
  assert.equal(r.after, 0);
});

test('injectAutoSaveGapDocx: a spreadsheeteditor frame is NOT matched -- the two editors\' frames are kept apart', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/spreadsheeteditor/main.html', async () => ({}))]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.injectAutoSaveGapDocx(browser, 0);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'no-document-frame-found');
});

test('injectAutoSaveGapDocx: no page on the browser at all -- the SAME named refusal injectAutoSaveGap gives', { skip }, async () => {
  const h = require(HARNESS);
  const r = await h.injectAutoSaveGapDocx(fakeBrowser([]), 0);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'no-page-found-on-captured-browser');
});

test('injectAutoSaveGapDocx: a throwing frame.evaluate() is absorbed, never crashes the round', { skip }, async () => {
  const h = require(HARNESS);
  const page = fakePage([fakeFrame('https://ds.example/doc/documenteditor/main.html', async () => { throw new Error('detached'); })]);
  const browser = fakeBrowser([fakeContext([page])]);
  const r = await h.injectAutoSaveGapDocx(browser, 0);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'detached');
});
