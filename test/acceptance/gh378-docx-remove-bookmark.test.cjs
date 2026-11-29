'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const rich = require('../../src/adapters/docx/families/rich.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #378 U3 offline acceptance: remove_bookmark { name } (modelled on gh377-docx-edit-delete-note.
 * test.cjs -- the same content/identity-identified, non-selector shape, but a bookmark's identity is
 * its OWN name, not a text match). RELEASED since U3 (on both WRITE allowlists, RELEASE-ACCEPTANCE
 * harness test/live/docx-remove-bookmark-product.live.cjs LIVE PASS 4/4) -- these tests still call
 * the adapter directly, as add_bookmark's own did after release.
 *
 * U1 (internal tracker) + U2a LIVE probe (test/live/docx-gh378-remove-bookmark-probe.live.cjs, a maintainer's
 * run #ref): UNLIKE delete_footnote/delete_endnote, Api.GetDocument().DeleteBookmark(name) moves
 * the in-session GetAllBookmarksNames() list immediately -- no staleness to model (the fake driver's
 * applyRemoveBookmark splices the entry out directly, measured-accurate per the LIVE run).
 */

const base = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }, { text: 'Body second.', props: {} }];
const withBookmarks = (...names) => createStore(base(), { doc: { bookmarks: names.map(name => ({ name, text: 'Body first.' })) } });
const withDoc = extra => createStore(base(), { doc: extra });

async function run(s, t, script = {}) {
  let n = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(t));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'g378', steps });
const rb = (name, extra = {}) => ({ intent: 'remove_bookmark', name, ...extra });
const status = (x, i = 0) => x.appliedOperations[i].status;
const ev = (x, i = 0) => JSON.stringify(x.appliedOperations[i].evidence);

// ---- remove_bookmark ------------------------------------------------------------------------------

test('remove_bookmark: FIRST removes the named bookmark (APPLIED, 1 write, L1/L2/L3 PASS), the OTHER bookmark and the body text are untouched; a SECOND removal of the SAME name is FAIL-CLOSED target-not-found, never SATISFIED, 0 writes', async () => {
  const s = withBookmarks('Target', 'Other');
  const first = await run(s, task(rb('Target')));
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(status(first.x), OPERATION_STATUS.APPLIED, ev(first.x));
  assert.deepEqual([first.m.writes, first.m.commands], [1, 1]);
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
  assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
  assert.equal(first.x.wholeTaskVerification.verdict, 'PASS', JSON.stringify(first.x.wholeTaskVerification));
  assert.deepEqual(s.durableDoc.bookmarks.map(b => b.name), ['Other'], 'the target is gone in-session, the other bookmark survives');

  const retry = await run(s, task(rb('Target')));
  assert.notEqual(status(retry.x), OPERATION_STATUS.APPLIED);
  assert.notEqual(status(retry.x), OPERATION_STATUS.SATISFIED, 'a retry on an already-removed name fails closed, it is not told apart from a never-existing one');
  assert.equal(retry.m.writes, 0);
  assert.match(ev(retry.x), /docx-bookmark-target-not-found/);
});

test('remove_bookmark FAIL-CLOSED: a never-existed name is docx-bookmark-target-not-found -- 0 writes, both bookmarks untouched', async () => {
  const s = withBookmarks('Existing', 'Other');
  const r = await run(s, task(rb('Nope')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /docx-bookmark-target-not-found/);
  assert.equal(s.durableDoc.bookmarks.length, 2);
});

test('remove_bookmark FAIL-CLOSED (defensive): two bookmarks sharing the SAME name -- ambiguous, 0 writes, both still there (add_bookmark\'s own duplicate guard should prevent this, but the family refuses rather than guess if it ever happens)', async () => {
  const s = withBookmarks('same', 'same');
  const r = await run(s, task(rb('same')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /docx-bookmark-ambiguous/);
  assert.equal(s.durableDoc.bookmarks.length, 2);
});

test('remove_bookmark FAIL-CLOSED: the bookmark list is unreadable -- refused, named, 0 writes', async () => {
  const s = withBookmarks('n');
  const r = await run(s, task(rb('n')), { docUnreadable: true });
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(ev(r.x), /bookmarks-unreadable/);
});

test('remove_bookmark FAULT at L1: the command silently does nothing -- never APPLIED, the list is unchanged', async () => {
  const s = withBookmarks('n');
  const r = await run(s, task(rb('n')), { fault: 'ignore' });
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.x.primitiveVerification[0].verdict, 'FAIL');
  assert.deepEqual(s.durableDoc.bookmarks.map(b => b.name), ['n']);
});

test('remove_bookmark FAULT at L1: the command removes the WRONG bookmark -- caught at L1 (the target itself is still listed, so "stillPresent === 0" never holds), NOT APPLIED; the uncertain outcome is never persisted durably (both bookmarks survive in the durable store)', async () => {
  const s = withBookmarks('first', 'second');
  const r = await run(s, task(rb('first')), { fault: 'bookmark-remove-wrong-one' });
  assert.equal(r.x.primitiveVerification[0].verdict, 'FAIL', ev(r.x));
  assert.equal(r.x.primitiveVerification[0].evidence.evidence.stillPresent, 1, 'the in-session read used for L1 already shows the target untouched');
  assert.equal(s.durableDoc.bookmarks.length, 2, 'an uncertain outcome is not persisted -- the durable store keeps its pre-write state');
});

test('remove_bookmark FAULT at L3: the command also touches the main body text -- NOT APPLIED (preservation FAIL)', async () => {
  const s = withBookmarks('n');
  const r = await run(s, task(rb('n')), { fault: 'bookmark-remove-change-body' });
  assert.equal(r.x.primitiveVerification[0].verdict, 'PASS', 'the removal itself happened');
  assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', ev(r.x));
});

test('remove_bookmark PLAN refusals: unknown field, missing name, blank name, bad shape, reserved leading underscore -- before any dispatch, 0 writes', () => {
  const bad = [
    { ...rb('a'), selector: { text: 'x' } }, { ...rb('a'), id: 's0', resolved: true, extra: 1 },
    { intent: 'remove_bookmark' }, rb(''), rb('  '), rb('1bad'), rb('bad name'), rb('_GoBack'), rb('_private'),
  ];
  for (const step of bad) assert.equal(planOperations(task(step)).ok, false, JSON.stringify(step));
  const reserved = planOperations(task(rb('_GoBack')));
  assert.match(reserved.detail, /docx-bookmark-name-reserved/);
  assert.equal(planOperations(task(rb('a'))).ok, true);
  assert.equal(planOperations(task(rb('GH378_target_A'))).ok, true);
});

test('removeBookmarkCommandBody re-checks the LIVE GetAllBookmarksNames() before calling DeleteBookmark, and never the return value', () => {
  const body = rich.removeBookmarkCommandBody({ family: 'rich-inline', action: 'removeBookmark', name: 'Target' });
  assert.match(body, /GetAllBookmarksNames/);
  assert.match(body, /DeleteBookmark\(m\.name\)/);
  // the return value of DeleteBookmark is never captured into a variable or returned
  assert.doesNotMatch(body, /=\s*doc\.DeleteBookmark/);
});

test('removeBookmarkCommandBody, run against a bare fake Api: refuses before calling DeleteBookmark when the name is not in the LIVE list (stale read), calls it when it is', () => {
  const calls = [];
  const names = ['Target', 'Other'];
  const Api = { GetDocument: () => ({ GetAllBookmarksNames: () => names, DeleteBookmark: n => { calls.push(n); return true; } }) };
  new Function('Api', rich.removeBookmarkCommandBody({ name: 'Nope' }))(Api);
  assert.deepEqual(calls, [], 'a name absent from the LIVE list is never dispatched');
  new Function('Api', rich.removeBookmarkCommandBody({ name: 'Target' }))(Api);
  assert.deepEqual(calls, ['Target']);
});

test('RELEASED (RELEASE-ACCEPTANCE harness docx-remove-bookmark-product.live.cjs LIVE PASS 4/4): remove_bookmark is ROUTED (capabilities.cjs + schema/constraint tables carry it) AND on BOTH write allowlists', () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const W = require('../../src/server/write-tools.cjs');
  const T = require('../../src/server/tools.cjs');
  assert.ok(D.DOCX_STEP_SCHEMAS_ALL.remove_bookmark && D.DOCX_CONSTRAINTS_ALL.remove_bookmark);
  assert.equal(W.DOCX_WRITE_ALLOWLIST.includes('remove_bookmark'), true);
  assert.equal(T.ACCEPTED_DOCX_WRITE_ALLOWLIST.includes('remove_bookmark'), true);
  assert.ok(D.DOCX_STEP_SCHEMAS.remove_bookmark);
  assert.ok(D.DOCX_CONSTRAINTS.remove_bookmark);
  assert.equal(planOperations(task(rb('a'))).ok, true);
});

test('RELEASED, positive control of the former withheld check: the handler no longer refuses a WELL-FORMED step for the allowlist -- it reaches the RUNTIME stage exactly like an already-released intent (add_bookmark)', async () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const tool = D.createDocxWriteTool({ createDriver: () => { throw new Error('must not be needed: the runtime stage stops first in this environment'); } });
  const ref = await tool.handler({ fileId: '1', task: { steps: [{ intent: 'add_bookmark', selector: { text: 'p' }, name: 'n' }] } });
  assert.equal(ref.stage, 'RUNTIME', 'the released reference intent reaches the runtime stage here');
  const r = await tool.handler({ fileId: '1', task: { steps: [rb('a')] } });
  assert.notEqual(r.code, 'REFUSED_NOT_ALLOWLISTED');
  assert.equal(r.stage, ref.stage, 'past validation, same stage as a released intent');
  assert.equal(r.code, ref.code);
});

test('the pre-existing state is not mutated by a refused run (snapshot equal)', async () => {
  const snapshot = s => JSON.stringify([s.durable.map(p => p.text), s.durableDoc.bookmarks]);
  const s = withBookmarks('n');
  const before = snapshot(s);
  await run(s, task(rb('Nope')));
  assert.equal(snapshot(s), before);
});
