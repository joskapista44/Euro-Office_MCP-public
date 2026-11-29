'use strict';

/**
 * GH #479 U8.2 (parent #467): comments.cjs's and
 * comment-write.cjs's own `verifyPreservation` now ALSO fold in text.cjs's own
 * `pendingRevisionPreservationCheck` (reused verbatim, never re-derived) -- the protective check
 * that pairs the gate exemption in docx-gh479-u8-comment-gate-exemption.test.cjs: a comment write
 * is exempted from the document-wide track-changes gate because it was MEASURED harmless
 * (U8.1's own LIVE probe), and this re-proves that measurement on every real dispatch, on L3.
 *
 * U8.2 v2 (code review): a THIRD case, distinct from "readable and unchanged" and "readable and
 * changed" -- the count itself unobservable on either side. `ok` stays true (never a regression
 * for a write that already ran), but the nested evidence names `unmeasured: true` so
 * docx-write-tools.cjs's own `applyCommentPendingRevisionNotMeasured` can surface it on
 * `operations[i].semanticsNotProven`.
 *
 * Fixture convention (run/para/chg/trackChanges) copied verbatim from
 * docx-gh479-u1-pending-revision-narrowing.test.cjs / docx-gh469-tracked-changes-list.test.cjs.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const comments = require('../../src/adapters/docx/families/comments.cjs');
const commentWrite = require('../../src/adapters/docx/families/comment-write.cjs');

const run = (t, start, end) => ({ text: t, start, end, format: {} });
const para = (t, runs, engineInternalId) => ({ kind: 'paragraph', text: t, runs, engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId, locator: { fingerprint: 'x' } });
const chg = (author, type, value, date, reviewedElement, authorSeq) => ({ author, type, value, date, reviewedElement, authorSeq });
const trackChanges = (allChanges, trackModeOn = false) => ({
  trackModeOn, pendingRevisionCount: allChanges.length,
  textChanges: {
    TextAdd: allChanges.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })),
    TextRem: allChanges.filter(e => e.type === 'TextRem').map(e => ({ author: e.author, text: e.value })),
  },
  allChanges,
});

const TARGET_BLOCK = para('GH479U8.2 target paragraph', [run('GH479U8.2 target paragraph', 0, 27)], 'P1');
const ONE_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
const DISTURBED_CHANGE = [chg('SOMEONE-ELSE', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
// the SAME signature, a different (renumbered) authorSeq -- #477's own measured finding is that
// raw position/count churns across a save; the signature must not.
const RENUMBERED_SAME_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 7)];

const SESSION_USER = { id: 'eo-session-1', name: 'EO Session Agent' };
const seedComment = (over = {}) => ({ id: 'c1', text: 'a comment', author: SESSION_USER.name, userId: SESSION_USER.id, timeUtc: 0, quote: TARGET_BLOCK.text, solved: false, replies: [], ...over });

const observationWith = (allChanges, { comments: rows = [seedComment()], sessionUser = SESSION_USER, trackModeOn = false } = {}) =>
  ({ primary: { document: { trackChanges: trackChanges(allChanges, trackModeOn), comments: rows, sessionUser }, blocks: [TARGET_BLOCK] } });

// ==== comments.cjs: resolve_comment / edit_comment / delete_comment =============================

test('GREEN: resolve_comment verifyPreservation PASSes when the comment-scoped checks pass AND every pending revision survives by signature', () => {
  const op = { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith(RENUMBERED_SAME_CHANGE, { comments: [seedComment({ solved: true })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL: resolve_comment verifyPreservation FAILS when the comment-scoped checks pass but a pending revision was DISTURBED (different author, same-looking change)', () => {
  const op = { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith(DISTURBED_CHANGE, { comments: [seedComment({ solved: true })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});

test('GREEN (vacuous): resolve_comment verifyPreservation is unaffected when there is nothing pending on the before document', () => {
  const op = { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith([]);
  const after = observationWith([], { comments: [seedComment({ solved: true })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  // U8.2 v2: a GENUINELY readable, confirmed-clean pass carries no `pendingRevisionPreservation`
  // evidence at all -- that field exists only to mark the UNOBSERVABLE case below, never this one.
  assert.equal(r.evidence.pendingRevisionPreservation, undefined);
});

test('U8.2 v2 -- NEM-MERT (unobservable, never a regression): resolve_comment verifyPreservation PASSes when the before document has no readable trackChanges at all, AND names it on the evidence', () => {
  const op = { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = { primary: { document: { trackChanges: null, comments: [seedComment()], sessionUser: SESSION_USER }, blocks: [TARGET_BLOCK] } };
  const after = observationWith(ONE_CHANGE, { comments: [seedComment({ solved: true })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revision-count-unobservable');
  assert.equal(r.evidence.pendingRevisionPreservation.beforeReadable, false);
});

test('U8.2 v2 -- NEM-MERT (unobservable on the AFTER side): edit_comment verifyPreservation PASSes when pendingRevisionCount is non-integer after the write, AND names it on the evidence', () => {
  const op = { id: 's0', intent: 'edit_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, newText: 'edited text', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith([]);
  const afterTc = trackChanges([]);
  afterTc.pendingRevisionCount = 'UNOBSERVABLE:read-incomplete';
  const after = { primary: { document: { trackChanges: afterTc, comments: [seedComment({ text: 'edited text' })], sessionUser: SESSION_USER }, blocks: [TARGET_BLOCK] } };
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  assert.equal(r.evidence.pendingRevisionPreservation.afterReadable, false);
});

test('GREEN: edit_comment verifyPreservation PASSes when the text changed as expected AND pending revisions survive', () => {
  const op = { id: 's0', intent: 'edit_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, newText: 'edited text', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith(ONE_CHANGE, { comments: [seedComment({ text: 'edited text' })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL: edit_comment verifyPreservation FAILS when the edit itself is clean but a pending revision disappeared', () => {
  const op = { id: 's0', intent: 'edit_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, newText: 'edited text', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith([], { comments: [seedComment({ text: 'edited text' })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});

test('GREEN: delete_comment verifyPreservation PASSes when the target is gone AND pending revisions survive', () => {
  const op = { id: 's0', intent: 'delete_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith(ONE_CHANGE, { comments: [] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

// ==== comment-write.cjs: reply_comment / add_comment_on_match ====================================

test('GREEN: reply_comment verifyPreservation PASSes when the reply landed AND pending revisions survive', () => {
  const op = { id: 's0', intent: 'reply_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, text: 'a reply', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith(ONE_CHANGE, { comments: [seedComment({ replies: [{ text: 'a reply', author: SESSION_USER.name, userId: SESSION_USER.id, timeUtc: 1 }] })] });
  const r = commentWrite.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL: reply_comment verifyPreservation FAILS when the reply landed cleanly but a pending revision was DISTURBED', () => {
  const op = { id: 's0', intent: 'reply_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, text: 'a reply', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE);
  const after = observationWith(DISTURBED_CHANGE, { comments: [seedComment({ replies: [{ text: 'a reply', author: SESSION_USER.name, userId: SESSION_USER.id, timeUtc: 1 }] })] });
  const r = commentWrite.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});

test('GREEN: add_comment_on_match verifyPreservation PASSes when the new comment landed AND pending revisions survive', () => {
  const op = { id: 's0', intent: 'add_comment_on_match', matchText: TARGET_BLOCK.text, text: 'a new comment', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE, { comments: [] });
  const after = observationWith(ONE_CHANGE, { comments: [{ id: 'c2', text: 'a new comment', author: SESSION_USER.name, userId: SESSION_USER.id, timeUtc: 0, quote: TARGET_BLOCK.text, solved: false, replies: [] }] });
  const r = commentWrite.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL: add_comment_on_match verifyPreservation FAILS when the new comment landed cleanly but a pending revision disappeared', () => {
  const op = { id: 's0', intent: 'add_comment_on_match', matchText: TARGET_BLOCK.text, text: 'a new comment', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith(ONE_CHANGE, { comments: [] });
  const after = observationWith([], { comments: [{ id: 'c2', text: 'a new comment', author: SESSION_USER.name, userId: SESSION_USER.id, timeUtc: 0, quote: TARGET_BLOCK.text, solved: false, replies: [] }] });
  const r = commentWrite.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});

test('U8.2 v2 -- NEM-MERT (unobservable): add_comment_on_match verifyPreservation PASSes when the before trackChanges is unreadable, AND names it on the evidence', () => {
  const op = { id: 's0', intent: 'add_comment_on_match', matchText: TARGET_BLOCK.text, text: 'a new comment', preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = { primary: { document: { trackChanges: undefined, comments: [], sessionUser: SESSION_USER }, blocks: [TARGET_BLOCK] } };
  const after = observationWith(ONE_CHANGE, { comments: [{ id: 'c2', text: 'a new comment', author: SESSION_USER.name, userId: SESSION_USER.id, timeUtc: 0, quote: TARGET_BLOCK.text, solved: false, replies: [] }] });
  const r = commentWrite.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revision-count-unobservable');
});

// ==== (B) track mode on: the SAME protection applies, unconditionally on the revision signature ====

test('GREEN: resolve_comment verifyPreservation on a TRACK-MODE-ON document with no pending revision at all (U8.1 LIVE finding: comments never create one) still PASSes', () => {
  const op = { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith([], { trackModeOn: true });
  const after = observationWith([], { trackModeOn: true, comments: [seedComment({ solved: true })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL: resolve_comment verifyPreservation on a TRACK-MODE-ON document FAILS, named, if a FUTURE engine behaviour ever let the write create a new tracked revision', () => {
  const op = { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: SESSION_USER.name, quote: TARGET_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' };
  const before = observationWith([], { trackModeOn: true });
  // a revision that did NOT exist before now exists after -- the exact shape pendingRevisionPreservationCheck must catch.
  const after = observationWith(ONE_CHANGE, { trackModeOn: true, comments: [seedComment({ solved: true })] });
  const r = comments.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});
