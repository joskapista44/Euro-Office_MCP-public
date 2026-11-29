'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

/**
 * GH #474 v3 (the v2 review of the prod LIVE run) -- two fixes named by that review:
 *
 *   1. closeBrowser(): the close-timeout `setTimeout` handle was never captured/cleared on the
 *      successful-close path, so the Node process waited out the FULL `closeTimeoutMs` on every
 *      teardown, not only a wedged one.
 *   2. runInEditor(): the v2 shape finished EARLY on any page-level `error`/`unhandledrejection`,
 *      which (being shared by every DOCX family) risked reporting a write that actually
 *      completed as a failure -- the core would then retry it (a double write), a worse failure
 *      mode than the one being diagnosed. v3 only COLLECTS into `pageErrors`; the real outcome
 *      (`command-completed` / `command-callback-timeout` / `call-threw` / `callcommand-unavailable`)
 *      is unchanged for every existing family, with `pageErrors` attached only when non-empty.
 *
 * `runInEditor`'s inner callback is browser-page code (passed to `frame.evaluate`, serialized by
 * Playwright) -- it is extracted here BYTE-FOR-BYTE from the real source (never retyped) and run
 * directly in Node with a fake `window`, which is sufficient: the body touches nothing but
 * `window.*`, `setTimeout`/`clearTimeout` and the global `Function` constructor, none of which are
 * actually DOM-specific.
 */

const SRC = path.join(__dirname, '..', '..', 'src', 'drivers', 'eurooffice', 'docx-driver.cjs');

function extractRunInEditorArrow(source) {
  const startMarker = 'async function runInEditor(body) {\n    return state.frame.evaluate(';
  const start = source.indexOf(startMarker);
  assert.ok(start > -1, 'runInEditor\'s own evaluate() call site not found -- has it moved?');
  const afterOpen = start + startMarker.length;
  const endMarker = '}), { body, limit: commandTimeoutMs });';
  const end = source.indexOf(endMarker, afterOpen);
  assert.ok(end > -1, 'runInEditor\'s closing evaluate() argument not found -- has it moved?');
  return source.slice(afterOpen, end + '})'.length);
}

/** A minimal fake `window` -- just enough addEventListener/removeEventListener bookkeeping to
 * fire a synthetic page error on demand, and record whether listeners were torn down. */
function fakeWindow(editor) {
  const listeners = {};
  return {
    editor,
    __eoCommandPhase: undefined,
    addEventListener(type, fn) { (listeners[type] = listeners[type] || []).push(fn); },
    removeEventListener(type, fn) { if (listeners[type]) listeners[type] = listeners[type].filter(f => f !== fn); },
    __listenerCount(type) { return (listeners[type] || []).length; },
    __fire(type, ev) { for (const fn of (listeners[type] || []).slice()) fn(ev); },
  };
}

function buildRunInEditorInner(win) {
  const source = fs.readFileSync(SRC, 'utf8');
  const arrowSrc = extractRunInEditorArrow(source);
  // eslint-disable-next-line no-new-func
  const factory = new Function('window', 'setTimeout', 'clearTimeout', `return (${arrowSrc});`);
  return factory(win, setTimeout, clearTimeout);
}

test('a page error fired BEFORE the callCommand callback is collected, not an early/different outcome', async () => {
  let savedCallback = null;
  const editor = { callCommand: (fn, silent, cb) => { savedCallback = cb; } };
  const win = fakeWindow(editor);
  const inner = buildRunInEditorInner(win);

  const pending = inner({ body: '', limit: 5000 });
  win.__fire('error', { message: "Cannot read properties of undefined (reading 'r')" });
  assert.ok(typeof savedCallback === 'function', 'callCommand should have been invoked synchronously, callback captured');
  savedCallback('insert-ok');

  const result = await pending;
  assert.equal(result.ok, true);
  assert.equal(result.outcome, 'command-completed');
  assert.equal(result.result, 'insert-ok');
  assert.deepEqual(result.pageErrors, [{ error: "Cannot read properties of undefined (reading 'r')", phase: null }]);
});

test('an unhandledrejection fired before the callback carries the set phase marker', async () => {
  let savedCallback = null;
  const editor = { callCommand: (fn, silent, cb) => { savedCallback = cb; } };
  const win = fakeWindow(editor);
  win.__eoCommandPhase = 'addtext';
  const inner = buildRunInEditorInner(win);

  const pending = inner({ body: '', limit: 5000 });
  win.__fire('unhandledrejection', { reason: new Error('boom') });
  savedCallback(true);

  const result = await pending;
  assert.equal(result.ok, true);
  assert.deepEqual(result.pageErrors, [{ error: 'boom', phase: 'addtext' }]);
});

test('no page error -> no pageErrors field at all (the common case stays byte-identical to before)', async () => {
  let savedCallback = null;
  const editor = { callCommand: (fn, silent, cb) => { savedCallback = cb; } };
  const win = fakeWindow(editor);
  const inner = buildRunInEditorInner(win);

  const pending = inner({ body: '', limit: 5000 });
  savedCallback('ok');
  const result = await pending;
  assert.deepEqual(result, { ok: true, outcome: 'command-completed', result: 'ok' });
  assert.ok(!('pageErrors' in result));
});

test('listeners are torn down once the real outcome settles (no leak across calls)', async () => {
  let savedCallback = null;
  const editor = { callCommand: (fn, silent, cb) => { savedCallback = cb; } };
  const win = fakeWindow(editor);
  const inner = buildRunInEditorInner(win);

  const pending = inner({ body: '', limit: 5000 });
  assert.equal(win.__listenerCount('error'), 1);
  assert.equal(win.__listenerCount('unhandledrejection'), 1);
  savedCallback('ok');
  await pending;
  assert.equal(win.__listenerCount('error'), 0);
  assert.equal(win.__listenerCount('unhandledrejection'), 0);
});

// ---- closeBrowser: the timer must not outlive a successful close -----------------------------

test('closeBrowser clears its own close-timeout timer on a successful close', async () => {
  const { closeBrowser } = require('../../src/drivers/eurooffice/docx-driver.cjs');
  const realSetTimeout = global.setTimeout;
  let timerFired = false;
  global.setTimeout = (fn, ms, ...rest) => realSetTimeout((...a) => { timerFired = true; return fn(...a); }, ms, ...rest);
  try {
    const browser = { close: () => Promise.resolve() };
    const result = await closeBrowser(browser, { closeTimeoutMs: 20 });
    assert.equal(result.ok, true);
    assert.equal(result.detail, 'torn-down');
    // give the real 20ms timer room to fire IF it was never cleared
    await new Promise(r => realSetTimeout(r, 80));
    assert.equal(timerFired, false, 'the close-timeout timer fired even though close() already succeeded -- it was never cleared');
  } finally {
    global.setTimeout = realSetTimeout;
  }
});

test('closeBrowser still force-kills a browser whose close() never settles', async () => {
  const { closeBrowser } = require('../../src/drivers/eurooffice/docx-driver.cjs');
  let killedWith = null;
  const browser = {
    close: () => new Promise(() => {}), // never settles -- the wedged-renderer case
    process: () => ({ kill: sig => { killedWith = sig; } }),
  };
  const result = await closeBrowser(browser, { closeTimeoutMs: 20 });
  assert.equal(result.ok, false);
  assert.equal(result.detail, 'browser-close-timed-out-force-killed');
  assert.equal(killedWith, 'SIGKILL');
});
