'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const comments = require('../../src/adapters/docx/families/comments.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #376 offline acceptance: edit_comment (ApiComment.SetText) / delete_comment (ApiComment.Delete)
 * through the TARGET path on the fake transport (modelled on gh269c-docx-resolve-comment.test.cjs).
 * Both intents are RELEASED (on both WRITE allowlists, RELEASE-ACCEPTANCE harness LIVE PASS 9/9) --
 * these tests call the adapter directly; the LIVE acceptance is
 * test/live/docx-edit-delete-comment-product.live.cjs (U2a probe PASS r2, U2c release harness PASS 9/9).
 *
 * UNLIKE resolve_comment, both are author-SCOPED: only the SESSION user's own comment (userId ===
 * the signed editorConfig.user.id, docx-driver.cjs's sessionAuthor prelude) may be edited/deleted.
 * The fake's default SESSION identity (documentUserId 'eo-session-1') is what the fixture's own
 * comments are authored by UNLESS a row names a different userId -- see `own`/`foreign` below.
 */

const paragraphs = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }];
// own(): a comment made with the SESSION identity (matches the default sessionUser, GH #376 U2a's finding that a one-arg AddComment stamps the session uid).
// foreign(): an EXPLICIT other author/uid, as a human's comment made elsewhere would carry one.
const own = (id, text, quote, extra = {}) => ({ id, text, author: 'EO Session Agent', userId: 'eo-session-1', timeUtc: 1760000000000 + Number(id), quote, solved: false, replies: [], ...extra });
const foreign = (id, text, quote, extra = {}) => ({ id, text, author: 'Carol', userId: 'u-Carol', timeUtc: 1760000000000 + Number(id), quote, solved: false, replies: [], ...extra });
const store = (cs = [own('1', 'Please check', 'Body first.'), foreign('2', 'Typo here', 'Body heading')]) => createStore(paragraphs(), { doc: { comments: cs } });

async function run(s, t, script = {}) {
  let n = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(t));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'g376', steps });
const ec = (text, author, quote, newText, extra = {}) => ({ intent: 'edit_comment', text, author, quote, newText, ...extra });
const dc = (text, author, quote, extra = {}) => ({ intent: 'delete_comment', text, author, quote, ...extra });
const status = (x, i = 0) => x.appliedOperations[i].status;
const commentOf = (s, id) => s.durableDoc.comments.find(c => c.id === id);
const snapshot = s => JSON.stringify([s.durable.map(p => p.text), s.durableDoc.comments]);

// ---- edit_comment ---------------------------------------------------------------------------------

test('EDIT: the own comment\'s text changes (APPLIED, 1 write), L1/L2/L3 PASS, author/uid/solved/replies/quote kept; the SAME newText again is SATISFIED with ZERO writes', async () => {
  const s = store();
  const t = task(ec('Please check', 'EO Session Agent', 'Body first.', 'Please check again'));
  const first = await run(s, t);
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(status(first.x), OPERATION_STATUS.APPLIED);
  assert.deepEqual([first.m.writes, first.m.commands], [1, 1]);
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
  assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
  assert.equal(first.x.wholeTaskVerification.verdict, 'PASS');
  const edited = commentOf(s, '1');
  assert.equal(edited.text, 'Please check again');
  assert.equal(edited.author, 'EO Session Agent');
  assert.equal(edited.userId, 'eo-session-1');
  assert.equal(edited.solved, false);
  assert.deepEqual(edited.replies, []);
  assert.equal(commentOf(s, '2').text, 'Typo here', 'the foreign comment is untouched');
  const second = await run(s, task(ec('Please check again', 'EO Session Agent', 'Body first.', 'Please check again')));
  assert.equal(second.result.ok, true);
  assert.equal(status(second.x), OPERATION_STATUS.SATISFIED);
  assert.deepEqual([second.m.writes, second.m.commands, second.driver.calls.forceSave], [0, 0, 0]);
});

test('EDIT FAIL-CLOSED: a foreign author\'s comment is refused before dispatch, named, 0 writes -- the comment is unchanged', async () => {
  const s = store();
  const r = await run(s, task(ec('Typo here', 'Carol', 'Body heading', 'changed')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-foreign-author/);
  assert.equal(commentOf(s, '2').text, 'Typo here');
});

test('EDIT FAIL-CLOSED: a userId-less (legacy) comment counts as foreign -- refused, 0 writes', async () => {
  const s = store([own('1', 'Legacy note', 'Body first.', { userId: null })]);
  const r = await run(s, task(ec('Legacy note', 'EO Session Agent', 'Body first.', 'changed')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-foreign-author/);
});

test('EDIT FAIL-CLOSED: no session identity (sessionUser unavailable) -- refused, 0 writes, even on the session\'s OWN comment', async () => {
  const s = store();
  const r = await run(s, task(ec('Please check', 'EO Session Agent', 'Body first.', 'changed')), { sessionUser: null });
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-no-session-author/);
});

test('EDIT FAIL-CLOSED: not-found is NEVER SATISFIED (a content-based identifier cannot tell "already done" from "wrong target") -- 0 writes, named', async () => {
  const s = store();
  const r = await run(s, task(ec('Nope', 'EO Session Agent', 'Body first.', 'changed')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.notEqual(status(r.x), OPERATION_STATUS.SATISFIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-target-not-found/);
});

test('EDIT FAIL-CLOSED: several matches is ambiguous -- 0 writes', async () => {
  const dup = store([own('1', 'Same', 'q'), own('2', 'Same', 'q')]);
  const r = await run(dup, task(ec('Same', 'EO Session Agent', 'q', 'changed')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /comment-ambiguous/);
});

test('EDIT PLAN refusals: unknown field, missing identity, blank newText/text/author -- before any dispatch', () => {
  const bad = [
    { ...ec('a', 'b', 'c', 'd'), selector: { text: 'x' } }, { ...ec('a', 'b', 'c', 'd'), resolved: true },
    { intent: 'edit_comment', author: 'b', quote: 'c', newText: 'd' }, { intent: 'edit_comment', text: 'a', quote: 'c', newText: 'd' },
    { intent: 'edit_comment', text: 'a', author: 'b', quote: 'c' }, ec('', 'b', 'c', 'd'), ec('a', '', 'c', 'd'), ec('a', 'b', 'c', ''),
  ];
  for (const step of bad) assert.equal(planOperations(task(step)).ok, false, JSON.stringify(step));
  assert.equal(planOperations(task(ec('a', 'b', '', 'd'))).ok, true, "quote '' = a comment with no quoted range");
});

test('NO FORGERY SURFACE (edit): the command body calls SetText and the live uid re-check, and NO author/time/position setter, Delete, AddComment or AddReply', () => {
  const body = comments.editCommandBody({ comment: { text: 'a', author: 'b', quote: 'c' }, newText: 'd' });
  assert.match(body, /\.SetText\(/);
  assert.match(body, /__sessionAuthor\.id/);
  for (const banned of ['SetAuthorName', 'SetUserId', 'SetTime', 'SetTimeUTC', 'SetSolved', 'SetPosition', 'Delete', 'AddComment', 'AddReply']) assert.equal(body.includes(banned), false, banned);
});

// ---- delete_comment --------------------------------------------------------------------------------

test('DELETE: the own comment (no replies) is removed (APPLIED, 1 write), L1/L3 PASS -- the foreign comment is untouched; a SECOND delete is FAIL-CLOSED, not-found, never SATISFIED', async () => {
  const s = store();
  const first = await run(s, task(dc('Please check', 'EO Session Agent', 'Body first.')));
  assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.appliedOperations.map(e => [e.status, e.evidence])));
  assert.equal(status(first.x), OPERATION_STATUS.APPLIED);
  assert.deepEqual([first.m.writes, first.m.commands], [1, 1]);
  assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
  assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
  assert.equal(first.x.wholeTaskVerification.verdict, 'PASS');
  assert.equal(commentOf(s, '1'), undefined, 'the target comment is gone');
  assert.equal(commentOf(s, '2').text, 'Typo here', 'the foreign comment is untouched');
  const second = await run(s, task(dc('Please check', 'EO Session Agent', 'Body first.')));
  assert.notEqual(status(second.x), OPERATION_STATUS.APPLIED);
  assert.notEqual(status(second.x), OPERATION_STATUS.SATISFIED, 'a real retry fails closed, it is not told apart from a wrong target');
  assert.equal(second.m.writes, 0);
  assert.match(JSON.stringify(second.x.appliedOperations[0].evidence), /docx-comment-target-not-found/);
});

test('DELETE FAIL-CLOSED: a foreign author\'s comment is refused before dispatch, named, 0 writes -- it is still there', async () => {
  const s = store();
  const r = await run(s, task(dc('Typo here', 'Carol', 'Body heading')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-foreign-author/);
  assert.ok(commentOf(s, '2'));
});

test('DELETE FAIL-CLOSED: an own comment with a FOREIGN reply refuses before dispatch, named -- the engine itself does not protect this (GH #376 U2a LIVE finding), the product rule does; the comment and its reply are both still there', async () => {
  const s = store([own('1', 'Thread', 'q', { replies: [{ text: 'r', author: 'Carol', userId: 'u-Carol' }] })]);
  const r = await run(s, task(dc('Thread', 'EO Session Agent', 'q')));
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-has-foreign-replies/);
  assert.ok(commentOf(s, '1'));
  assert.equal(commentOf(s, '1').replies.length, 1);
});

test('DELETE: an own comment with a reply from the SAME session user (no foreign reply) deletes cleanly', async () => {
  const s = store([own('1', 'Thread', 'q', { replies: [{ text: 'r', author: 'EO Session Agent', userId: 'eo-session-1' }] })]);
  const r = await run(s, task(dc('Thread', 'EO Session Agent', 'q')));
  assert.equal(status(r.x), OPERATION_STATUS.APPLIED, JSON.stringify(r.x.appliedOperations.map(e => e.evidence)));
  assert.equal(commentOf(s, '1'), undefined);
});

test('DELETE FAIL-CLOSED: no session identity -- refused, 0 writes, even on the session\'s OWN comment', async () => {
  const s = store();
  const r = await run(s, task(dc('Please check', 'EO Session Agent', 'Body first.')), { sessionUser: null });
  assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
  assert.equal(r.m.writes, 0);
  assert.match(JSON.stringify(r.x.appliedOperations[0].evidence), /docx-comment-no-session-author/);
});

test('DELETE PLAN refusals: unknown field (newText does not belong to delete_comment), missing identity -- before any dispatch', () => {
  const bad = [
    { ...dc('a', 'b', 'c'), newText: 'd' }, { ...dc('a', 'b', 'c'), resolved: true },
    { intent: 'delete_comment', author: 'b', quote: 'c' }, { intent: 'delete_comment', text: 'a', quote: 'c' }, { intent: 'delete_comment', text: 'a', author: 'b' },
    dc('', 'b', 'c'), dc('a', '', 'c'),
  ];
  for (const step of bad) assert.equal(planOperations(task(step)).ok, false, JSON.stringify(step));
  assert.equal(planOperations(task(dc('a', 'b', ''))).ok, true, "quote '' = a comment with no quoted range");
});

test('NO FORGERY SURFACE (delete): the command body calls Delete after the live uid + every reply uid re-check, and NO author/time/text/position setter, SetSolved, AddComment or AddReply', () => {
  const body = comments.deleteCommandBody({ comment: { text: 'a', author: 'b', quote: 'c' } });
  assert.match(body, /\.Delete\(\)/);
  assert.match(body, /__sessionAuthor\.id/);
  assert.match(body, /GetRepliesCount/);
  for (const banned of ['SetAuthorName', 'SetUserId', 'SetTime', 'SetTimeUTC', 'SetText', 'SetSolved', 'SetPosition', 'AddComment', 'AddReply']) assert.equal(body.includes(banned), false, banned);
});

// ---- shared ----------------------------------------------------------------------------------------

test('RELEASED (RELEASE-ACCEPTANCE harness docx-edit-delete-comment-product.live.cjs LIVE PASS 9/9): edit_comment and delete_comment are ROUTED (planOperations accepts a well-formed step) AND on BOTH write allowlists', () => {
  const W = require('../../src/server/write-tools.cjs');
  const T = require('../../src/server/tools.cjs');
  for (const i of ['edit_comment', 'delete_comment']) {
    assert.equal(W.DOCX_WRITE_ALLOWLIST.includes(i), true, i);
    assert.equal(T.ACCEPTED_DOCX_WRITE_ALLOWLIST.includes(i), true, i);
  }
  assert.equal(planOperations(task(ec('a', 'b', 'c', 'd'))).ok, true);
  assert.equal(planOperations(task(dc('a', 'b', 'c'))).ok, true);
});

test('RELEASED, positive control of the former withheld check: the handler no longer refuses a WELL-FORMED step for the allowlist -- it reaches the RUNTIME stage exactly like an already-released intent (add_footnote)', async () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const tool = D.createDocxWriteTool({ createDriver: () => { throw new Error('must not be needed: the runtime stage stops first in this environment'); } });
  const ref = await tool.handler({ fileId: '1', task: { steps: [{ intent: 'add_footnote', selector: { text: 'p' }, text: 'n' }] } });
  assert.equal(ref.stage, 'RUNTIME', 'the released reference intent reaches the runtime stage here');
  for (const step of [ec('a', 'b', 'c', 'd'), dc('a', 'b', 'c')]) {
    assert.notEqual((D.validateDocxWriteRequest({ fileId: '1', task: { steps: [step] } }) || {}).code, 'REFUSED_NOT_ALLOWLISTED', step.intent);
    const r = await tool.handler({ fileId: '1', task: { steps: [step] } });
    assert.notEqual(r.code, 'REFUSED_NOT_ALLOWLISTED', step.intent);
    assert.equal(r.stage, ref.stage, `${step.intent}: past validation, same stage as a released intent`);
    assert.equal(r.code, ref.code, step.intent);
  }
});

test('the pre-existing state is not mutated by a refused run (snapshot equal), for both intents', async () => {
  const s1 = store();
  const before1 = snapshot(s1);
  await run(s1, task(ec('Nope', 'EO Session Agent', 'Body first.', 'x')));
  assert.equal(snapshot(s1), before1);
  const s2 = store();
  const before2 = snapshot(s2);
  await run(s2, task(dc('Typo here', 'Carol', 'Body heading')));
  assert.equal(snapshot(s2), before2);
});
