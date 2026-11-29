'use strict';

/**
 * GH #479 U8.1: offline-only checks on
 * test/live/docx-gh479-u8-comments-on-revised-doc-probe.live.cjs -- the harness itself needs a
 * real DS session and is NOT run here. Coverage: the module loads cleanly (node --check
 * equivalent, every require resolves), the pure comparator helpers (`sameChanges`/`changeIdentity`/
 * `byText`/`pendingCountOf`), the embedded raw Builder script strings parse as valid JS (vm.Script
 * syntax check -- they only ever run inside the DS Builder sandbox, never here), the composed
 * sessionAuthorPreludeOf()+editCommandBody()/deleteCommandBody() shape also parses, and the
 * harness's OWN literals do not collide with the h393 fixture literals it reuses SETUP from (the
 * SAME no-collision discipline test/static/docx-gh418-track-changes-write-gate-product.test.cjs
 * already uses for its own literals).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh479-u8-comments-on-revised-doc-probe.live.cjs';
const H393 = '../live/docx-gh393-track-changes-read-product.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh479-u8-comments-on-revised-doc-probe.live.cjs',
  'test/live/docx-gh393-track-changes-read-product.live.cjs',
);

test('the harness module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('the harness exports the full set of pure helpers + fixture literals it promises (no silent rename)', { skip }, () => {
  const h = require(HARNESS);
  for (const k of ['main', 'seedCommentsBody', 'countMatchesBody', 'buildCopy', 'buildPlainCopy', 'fetchEditorConfig',
    'sameChanges', 'changeIdentity', 'byText', 'pendingCountOf', 'runCommentWriteMatrix', 'runAddOnPendingRound',
    'runNegControl', 'NEG_STEPS', 'NEG_EXPECTED_REASON',
    'SEED_RESOLVE', 'SEED_EDIT', 'SEED_DELETE', 'SEED_REPLY', 'EDIT_NEW_TEXT', 'REPLY_TEXT', 'ADD_TEXT_ON_OUTSIDE', 'ADD_TEXT_ON_PENDING']) {
    assert.ok(Object.prototype.hasOwnProperty.call(h, k), `missing export: ${k}`);
  }
});

// ---- byText -------------------------------------------------------------------------------------

test('byText: finds the row whose .text === t, exact match, never a substring/prefix match', { skip }, () => {
  const h = require(HARNESS);
  const rows = [{ text: 'alpha' }, { text: 'alphabet' }, { text: 'beta' }];
  assert.equal(h.byText(rows, 'alpha'), rows[0]);
  assert.equal(h.byText(rows, 'alph'), null, 'no row has EXACTLY this text');
});

test('byText: non-array / empty / no-match input -> null, never a throw', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.byText(null, 'x'), null);
  assert.equal(h.byText(undefined, 'x'), null);
  assert.equal(h.byText([], 'x'), null);
  assert.equal(h.byText([{ text: 'y' }], 'x'), null);
  // a row that is null/undefined in the array is skipped, never thrown on
  assert.equal(h.byText([null, { text: 'z' }], 'z').text, 'z');
});

// ---- changeIdentity / sameChanges ----------------------------------------------------------------

test('changeIdentity: only type/author/date/reviewedElement/value -- object/identifier (measured unstable across a save/reload with no write) are dropped', { skip }, () => {
  const h = require(HARNESS);
  const row = { type: 'delete', author: 'ReviewerA', date: '2026-01-01T00:00:00Z', reviewedElement: 'r1', value: 'DELETEME', object: { blockIndex: 3 }, identifier: 'sha256:abc' };
  assert.deepEqual(h.changeIdentity(row), { type: 'delete', author: 'ReviewerA', date: '2026-01-01T00:00:00Z', reviewedElement: 'r1', value: 'DELETEME' });
});

test('sameChanges: identical change lists (by identity) -> ok:true, even when object/identifier differ between before/after', { skip }, () => {
  const h = require(HARNESS);
  const before = { changes: [{ type: 'delete', author: 'A', date: 'd1', reviewedElement: 'r1', value: 'x', identifier: 'OLD' }] };
  const after = { changes: [{ type: 'delete', author: 'A', date: 'd1', reviewedElement: 'r1', value: 'x', identifier: 'NEW' }] };
  const out = h.sameChanges(before, after);
  assert.equal(out.ok, true);
});

test('sameChanges: a real change (a different value, or one more/fewer entry) -> ok:false', { skip }, () => {
  const h = require(HARNESS);
  const before = { changes: [{ type: 'delete', author: 'A', date: 'd1', reviewedElement: 'r1', value: 'x' }] };
  const afterChangedValue = { changes: [{ type: 'delete', author: 'A', date: 'd1', reviewedElement: 'r1', value: 'y' }] };
  assert.equal(h.sameChanges(before, afterChangedValue).ok, false);
  const afterExtra = { changes: [{ type: 'delete', author: 'A', date: 'd1', reviewedElement: 'r1', value: 'x' }, { type: 'insert', author: 'B', date: 'd2', reviewedElement: 'r2', value: 'z' }] };
  assert.equal(h.sameChanges(before, afterExtra).ok, false);
});

test('sameChanges: an unreadable (non-array / null) side on either before or after -> ok:false, named reason, never a guessed equality', { skip }, () => {
  const h = require(HARNESS);
  const good = { changes: [] };
  const bad1 = { changes: null };
  const bad2 = null;
  assert.deepEqual(h.sameChanges(bad1, good), { ok: false, reason: 'changes-unreadable', before: null, after: [] });
  assert.deepEqual(h.sameChanges(good, bad2), { ok: false, reason: 'changes-unreadable', before: [], after: null });
});

test('sameChanges: both sides empty (0 pending revisions) -> ok:true', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.sameChanges({ changes: [] }, { changes: [] }).ok, true);
});

// ---- pendingCountOf -------------------------------------------------------------------------------

test('pendingCountOf: reads result.text.trackChanges.pendingRevisionCount only when it is a real integer', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.pendingCountOf({ text: { trackChanges: { pendingRevisionCount: 4 } } }), 4);
  assert.equal(h.pendingCountOf({ text: { trackChanges: { pendingRevisionCount: 0 } } }), 0);
  assert.equal(h.pendingCountOf({ text: { trackChanges: null } }), null);
  assert.equal(h.pendingCountOf({ text: { trackChanges: { pendingRevisionCount: 'not-a-number' } } }), null);
  assert.equal(h.pendingCountOf({ text: null }), null);
  assert.equal(h.pendingCountOf(null), null);
});

// ---- the harness's own literals never collide with the h393 fixture it reuses SETUP from --------

test('own literals (seed comment texts, edit/reply/add texts) do not collide with any h393 SETUP fixture literal -- a collision would make a round\'s own re-find-by-text ambiguous against content this harness did not intend to touch', { skip }, () => {
  const h = require(HARNESS);
  const h393 = require(H393);
  const fixtureLiterals = [
    h393.OUTSIDE, h393.P_PLAIN_BASE, h393.P_INS_BASE, h393.P_INS_TRACKED_SUFFIX,
    h393.P_DEL_BASE, h393.P_DEL_WORD, h393.P_FMT_BASE, h393.P_WITNESS_BASE, h393.P_WITNESS_TRACKED_SUFFIX,
  ];
  const own = [h.SEED_RESOLVE, h.SEED_EDIT, h.SEED_DELETE, h.SEED_REPLY, h.EDIT_NEW_TEXT, h.REPLY_TEXT, h.ADD_TEXT_ON_OUTSIDE, h.ADD_TEXT_ON_PENDING];
  for (const lit of own) for (const fixtureLit of fixtureLiterals) assert.notEqual(lit, fixtureLit, `${lit} collides with ${fixtureLit}`);
});

test('own literals are pairwise distinct (no two seed/target texts collide with EACH OTHER -- each must be independently re-findable by exact text)', { skip }, () => {
  const h = require(HARNESS);
  const own = [h.SEED_RESOLVE, h.SEED_EDIT, h.SEED_DELETE, h.SEED_REPLY, h.EDIT_NEW_TEXT, h.REPLY_TEXT, h.ADD_TEXT_ON_OUTSIDE, h.ADD_TEXT_ON_PENDING];
  assert.equal(new Set(own).size, own.length, 'every own literal must be unique');
});

// ---- the NEG CONTROL step shapes are schema-complete for their own family (comments.cjs / comment-write.cjs plan()) ----

test('NEG_STEPS carries exactly the 5 intents the kiosztás named, each a schema-complete step for its own family\'s plan()', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(Object.keys(h.NEG_STEPS).sort(), ['add_comment_on_match', 'delete_comment', 'edit_comment', 'reply_comment', 'resolve_comment']);
  assert.equal(h.NEG_STEPS.resolve_comment.intent, 'resolve_comment');
  assert.ok(typeof h.NEG_STEPS.resolve_comment.text === 'string' && typeof h.NEG_STEPS.resolve_comment.author === 'string' && typeof h.NEG_STEPS.resolve_comment.quote === 'string');
  assert.ok(typeof h.NEG_STEPS.edit_comment.newText === 'string');
  assert.ok(h.NEG_STEPS.reply_comment.target && typeof h.NEG_STEPS.reply_comment.target.text === 'string');
  assert.ok(typeof h.NEG_STEPS.add_comment_on_match.matchText === 'string');
});

test('NEG_EXPECTED_REASON names the two blanket refusals the U7 census measured for all 5 comment intents (adapter.cjs:555): off -> document-has-pending-revisions, on -> document-track-changes-on-unsupported', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.NEG_EXPECTED_REASON, { off: 'document-has-pending-revisions', on: 'document-track-changes-on-unsupported' });
});

// ---- the embedded Builder script strings parse as valid JS (vm.Script syntax check only -- they run
// only inside the DS Builder sandbox, never in this process) -------------------------------------

test('seedCommentsBody()/countMatchesBody() produce syntactically valid script bodies', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.seedCommentsBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.countMatchesBody('DELETEME')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.countMatchesBody(h.SEED_RESOLVE)}})`));
});

test('the composed sessionAuthorPreludeOf(cfg).prelude + editCommandBody/deleteCommandBody shape (the harness\'s OWN way of invoking the product primitives directly) parses as valid JS', { skip }, () => {
  const { sessionAuthorPreludeOf } = require('../../src/drivers/eurooffice/docx-driver.cjs');
  const { editCommandBody, deleteCommandBody, commandBody } = require('../../src/adapters/docx/families/comments.cjs');
  const { replyBody, addBody } = require('../../src/adapters/docx/families/comment-write.cjs');
  const cfg = { editorConfig: { user: { id: 'u1', name: 'n1' } } };
  const authored = sessionAuthorPreludeOf(cfg);
  assert.equal(authored.ok, true, 'a well-formed editorConfig must yield a prelude');
  const meta = { comment: { text: 'a', author: 'b', quote: 'c' }, newText: 'z' };
  assert.doesNotThrow(() => new vm.Script(`(function(){${authored.prelude}${editCommandBody(meta)}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${authored.prelude}${deleteCommandBody({ comment: meta.comment })}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${commandBody({ comment: meta.comment, resolved: true })}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${replyBody({ comment: meta.comment, text: 'r' })}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${addBody({ matchText: 'a', occurrence: 1, total: 1, text: 'r' })}})`));
});

test('sessionAuthorPreludeOf refuses (ok:false, named outcome) on a config with no reliable session identity -- the harness\'s own edit_comment/delete_comment rounds report NEM-MERT in that case, never dispatch with an undefined __sessionAuthor', { skip }, () => {
  const { sessionAuthorPreludeOf } = require('../../src/drivers/eurooffice/docx-driver.cjs');
  assert.equal(sessionAuthorPreludeOf(null).ok, false);
  assert.equal(sessionAuthorPreludeOf({ editorConfig: {} }).ok, false);
  assert.equal(sessionAuthorPreludeOf({ editorConfig: { user: { id: '', name: '' } } }).ok, false);
});
