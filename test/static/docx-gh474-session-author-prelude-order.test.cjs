'use strict';

/**
 * GH #474 (Track Changes 7/10), review fix (a maintainer, internal tracker, comment #ref, point 1):
 * `dispatch()`'s own `meta.publicReceipt === true` branch used to `return` BEFORE the
 * `meta.sessionAuthor === true` prelude was ever built -- any command setting BOTH (this card's
 * own `insert_text_tracked`, the SAME `publicReceipt` shape accept_all_changes/reject_all_changes
 * already use) would run with no `__sessionAuthor` defined at all, throwing a ReferenceError the
 * first time its own commandBody script referenced it.
 *
 * The fix: `sessionAuthorPreludeOf(config)` (docx-driver.cjs), a pure helper extracted from the
 * old inline block, called ONCE at the top of `dispatch()`, before EVERY meta-branch. This file
 * proves two separate things, offline, no DS session needed:
 *   1. the pure helper itself: ok/outcome/prelude shape, exact JSON embedding.
 *   2. STRUCTURALLY, from the real source text (no live session can be constructed for this --
 *      `dispatch()` is a closure over a Playwright frame `createEuroOfficeDocxDriver` builds
 *      internally, not independently invokable here) -- that the prelude is computed BEFORE the
 *      `publicReceipt` check, and that the `publicReceipt` branch's own `runInEditor(...)` call
 *      actually uses it. The checker itself is proven to discriminate via a RED CONTROL: a
 *      synthetic snippet shaped like the OLD (broken) order fails the SAME check.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { sessionAuthorPreludeOf, sessionUserOf } = driver;

const DRIVER_SRC_PATH = path.join(__dirname, '..', '..', 'src', 'drivers', 'eurooffice', 'docx-driver.cjs');

// ---- sessionAuthorPreludeOf (pure function) --------------------------------------------------

test('sessionAuthorPreludeOf: a reliable session identity -> ok:true, the prelude embeds the EXACT {id,name}', () => {
  const config = { editorConfig: { user: { id: 'oc1_alice', name: 'Alice Example' } } };
  const r = sessionAuthorPreludeOf(config);
  assert.equal(r.ok, true);
  assert.equal(typeof r.prelude, 'string');
  assert.match(r.prelude, /^const __sessionAuthor = Object\.freeze\(/);
  // the embedded object is exactly sessionUserOf's own return, re-derived independently here --
  // never assumed equal by construction alone
  assert.deepEqual(JSON.parse(r.prelude.slice(r.prelude.indexOf('(') + 1, r.prelude.lastIndexOf(')'))), sessionUserOf(config));
});

test('sessionAuthorPreludeOf: RED CONTROL -- no reliable identity (missing/empty id or name) -> ok:false, GENERALIZED outcome name (not comment-specific)', () => {
  for (const bad of [null, {}, { editorConfig: {} }, { editorConfig: { user: { id: 'u' } } }, { editorConfig: { user: { id: '', name: 'n' } } }]) {
    const r = sessionAuthorPreludeOf(bad);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.equal(r.outcome, 'session-author-identity-unavailable');
    assert.equal(r.prelude, undefined);
  }
});

test('sessionAuthorPreludeOf: the outcome name no longer says "comment" -- GH #474 is not a comment intent', () => {
  const r = sessionAuthorPreludeOf(null);
  assert.doesNotMatch(r.outcome, /comment/);
});

// ---- structural order proof, on the REAL source text -----------------------------------------

/** Extract the `async dispatch(_handle, command) {` method body, up to the next top-level
 * `async readPackage(` (the driver's own next method, unchanged boundary -- GH #480 U4b kor4 gave
 * it a `handle` parameter, so the end-marker no longer has empty parens; the slice itself is
 * unaffected since it stops BEFORE the open paren) -- a slice, not the whole file, so an unrelated
 * match elsewhere in the module can never satisfy this check. */
function dispatchSliceOf(src) {
  const start = src.indexOf('async dispatch(_handle, command) {');
  const end = src.indexOf('async readPackage(', start);
  assert.ok(start >= 0 && end > start, 'dispatch()/readPackage() boundaries must both be found -- if this fails, the driver was restructured and the slice needs updating, not the test silently skipped');
  return src.slice(start, end);
}

/** The checker itself, applied to any dispatch()-shaped slice -- used on the REAL file below, and
 * on synthetic GREEN/RED snippets to prove it discriminates before trusting it on the real file.
 * Anchors on the DECLARATION (`let authorPrelude =`), never the bare word `authorPrelude` -- this
 * codebase's own comments routinely NAME the variable they are explaining (as this driver's real
 * file does, right above the publicReceipt line: "GH #474: authorPrelude is prepended here too
 * now"), and a bare-word match would find that EXPLANATORY MENTION before the real declaration
 * even in a genuinely broken ordering, the SAME "a javitás saját kommentje idézi a régi kódot"
 * class of false-pass this fleet's own convention names (`detector-matches-itself`). Caught by
 * hand here: a manual RED run with the real pre-fix ordering restored still showed 7/7 green
 * until this anchor was tightened to the declaration. */
function preludeBeforePublicReceipt(slice) {
  const preludeIdx = slice.indexOf('let authorPrelude =');
  const publicReceiptIdx = slice.indexOf('meta.publicReceipt === true');
  if (preludeIdx < 0 || publicReceiptIdx < 0) return { ok: false, reason: 'one or both anchors not found' };
  if (!(preludeIdx < publicReceiptIdx)) return { ok: false, reason: 'authorPrelude is computed AFTER the publicReceipt check' };
  // the publicReceipt line itself must pass authorPrelude into runInEditor, not call it bare
  const lineStart = slice.lastIndexOf('\n', publicReceiptIdx);
  const lineEnd = slice.indexOf('\n', publicReceiptIdx);
  const publicReceiptLine = slice.slice(lineStart, lineEnd);
  if (!/runInEditor\(authorPrelude \+ command\.body\)/.test(publicReceiptLine)) return { ok: false, reason: 'publicReceipt branch does not pass authorPrelude to runInEditor' };
  return { ok: true };
}

test('CHECKER SELF-TEST (GREEN): a synthetic snippet shaped like the FIXED order passes', () => {
  const green = `
async dispatch(_handle, command) {
  let authorPrelude = '';
  if (command.meta && command.meta.sessionAuthor === true) { authorPrelude = 'x'; }
  if (command.meta && command.meta.publicReceipt === true) { return receiptDispatchResult(await runInEditor(authorPrelude + command.body)); }
}
async readPackage() {}
`;
  assert.deepEqual(preludeBeforePublicReceipt(dispatchSliceOf(green)), { ok: true });
});

test('CHECKER SELF-TEST (RED CONTROL): a synthetic snippet shaped like the ORIGINAL BUG (publicReceipt branch returns before authorPrelude is ever built) fails', () => {
  const red = `
async dispatch(_handle, command) {
  if (command.meta && command.meta.publicReceipt === true) { return receiptDispatchResult(await runInEditor(command.body)); }
  let authorPrelude = '';
  if (command.meta && command.meta.sessionAuthor === true) { authorPrelude = 'x'; }
}
async readPackage() {}
`;
  const r = preludeBeforePublicReceipt(dispatchSliceOf(red));
  assert.equal(r.ok, false);
  assert.match(r.reason, /AFTER/);
});

test('CHECKER SELF-TEST (RED CONTROL, second bug shape): authorPrelude built first, but the publicReceipt branch forgets to use it (calls runInEditor(command.body) bare)', () => {
  const red = `
async dispatch(_handle, command) {
  let authorPrelude = '';
  if (command.meta && command.meta.sessionAuthor === true) { authorPrelude = 'x'; }
  if (command.meta && command.meta.publicReceipt === true) { return receiptDispatchResult(await runInEditor(command.body)); }
}
async readPackage() {}
`;
  const r = preludeBeforePublicReceipt(dispatchSliceOf(red));
  assert.equal(r.ok, false);
  assert.match(r.reason, /does not pass authorPrelude/);
});

test('the REAL docx-driver.cjs source passes the SAME checker -- this is the actual regression guard', () => {
  const src = fs.readFileSync(DRIVER_SRC_PATH, 'utf8');
  assert.deepEqual(preludeBeforePublicReceipt(dispatchSliceOf(src)), { ok: true });
});
