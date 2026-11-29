'use strict';

/**
 * GH #479 U8.2 (parent #467 kiosztás -- a U8.1 LIVE probe saját
 * mérésének a termékbe emelése): the 5 comment intents (add_comment_on_match, reply_comment,
 * resolve_comment, edit_comment, delete_comment) no longer sit under the document-wide
 * document-has-pending-revisions / document-track-changes-on-unsupported blanket refusal
 * (adapter.cjs's `adapterTrackChangesGate`) -- unlike docx-gh470-track-changes-gate-exemption.
 * test.cjs's own accept_change (exempt BECAUSE resolving a revision IS its purpose), this
 * exemption is "measured harmless" (U8.1's own LIVE probe), so it is paired with a NEW
 * protective check at the family's verify layer (see
 * docx-gh479-u8-comment-pending-revision-preservation.test.cjs, same card).
 *
 * Mirrors docx-gh470-track-changes-gate-exemption.test.cjs's own fixture/assertion shape exactly.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');

const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'A', text: 'x' }] } };
const TRACK_ON_TC = { trackModeOn: true, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const PROTECTED = { present: true, edit: 'readOnly', enforcement: true, rawEdit: 3 };

const COMMENT_BLOCK = { kind: 'paragraph', text: 'GH479U8.2 target paragraph', locator: { fingerprint: 'x' } };
const seedComment = (over = {}) => ({ id: 'c1', text: 'a comment', author: 'EO Session Agent', userId: 'eo-session-1', timeUtc: 0, quote: COMMENT_BLOCK.text, solved: false, replies: [], ...over });

const primaryWith = (tc, { comments = [], sessionUser } = {}) => ({
  blocks: [COMMENT_BLOCK],
  document: { trackChanges: tc, protection: UNPROTECTED, comments, ...(sessionUser !== undefined ? { sessionUser } : {}) },
});

// classifyOperation expects the PLANNED operation shape (each family's own plan() output),
// not the raw task-step shape -- comments.cjs/comment-write.cjs's plan() turns
// {text,author,quote} into op.comment:{text,author,quote}; built directly here, matching that
// shape exactly, so this file never depends on plan() itself to construct its fixtures.
const COMMENT_OPS = {
  resolve_comment: { id: 's0', intent: 'resolve_comment', comment: { text: 'a comment', author: 'EO Session Agent', quote: COMMENT_BLOCK.text }, resolved: true, preservationMode: 'PRIMITIVE_INTEGRAL' },
  edit_comment: { id: 's0', intent: 'edit_comment', comment: { text: 'a comment', author: 'EO Session Agent', quote: COMMENT_BLOCK.text }, newText: 'edited', preservationMode: 'PRIMITIVE_INTEGRAL' },
  delete_comment: { id: 's0', intent: 'delete_comment', comment: { text: 'a comment', author: 'EO Session Agent', quote: COMMENT_BLOCK.text }, preservationMode: 'PRIMITIVE_INTEGRAL' },
  reply_comment: { id: 's0', intent: 'reply_comment', comment: { text: 'a comment', author: 'EO Session Agent', quote: COMMENT_BLOCK.text }, text: 'a reply', preservationMode: 'PRIMITIVE_INTEGRAL' },
  add_comment_on_match: { id: 's0', intent: 'add_comment_on_match', matchText: COMMENT_BLOCK.text, text: 'a new comment', preservationMode: 'PRIMITIVE_INTEGRAL' },
};

// classifyIdempotency, in contrast, takes RAW TASK STEPS (it plans them itself) -- gh470's own
// test file's task.steps are raw too (`{intent:'accept_change', selector:{identifier:'any-id'}}`).
const COMMENT_STEP = { intent: 'resolve_comment', text: 'a comment', author: 'EO Session Agent', quote: COMMENT_BLOCK.text, resolved: true };

// the plain rewrite_paragraph RED CONTROL from gh470 -- the SAME document, UNCHANGED by this exemption.
const rewriteOp = { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new', preservationMode: 'PRIMITIVE_INTEGRAL' };
// a list-family fixture (census #8-13) -- NOT exempted by THIS card (U8.2); partially exempted by
// the SEPARATE, later GH #479 U9.2 card (document-has-pending-revisions only -- see the two tests
// below, updated for that card rather than re-asserting U8.2's own, now-stale RED CONTROL).
const applyListOp = { intent: 'apply_list', selector: { text: 'anything' }, type: 'bullet', level: 0 };

for (const [intent, op] of Object.entries(COMMENT_OPS)) {
  test(`classifyOperation: ${intent} on a PENDING-REVISIONS document reaches the FAMILY's own classify(), not the #418 gate`, () => {
    const primary = primaryWith(PENDING_TC, { comments: [seedComment()], sessionUser: { id: 'eo-session-1', name: 'EO Session Agent' } });
    const r = docxAdapter.classifyOperation(primary, op);
    assert.notEqual(r.evidence && r.evidence.reason, 'document-has-pending-revisions', `${intent} must not carry the blanket reason`);
  });

  test(`classifyOperation: ${intent} on a TRACK-MODE-ON document reaches the FAMILY's own classify(), not the #418 gate`, () => {
    const primary = primaryWith(TRACK_ON_TC, { comments: [seedComment()], sessionUser: { id: 'eo-session-1', name: 'EO Session Agent' } });
    const r = docxAdapter.classifyOperation(primary, op);
    assert.notEqual(r.evidence && r.evidence.reason, 'document-track-changes-on-unsupported', `${intent} must not carry the blanket reason`);
  });

  test(`classifyOperation: adapterProtectionGate still wins FIRST for ${intent} too -- the exemption does not touch protection`, () => {
    const primary = primaryWith(PENDING_TC, { comments: [seedComment()] });
    primary.document.protection = PROTECTED;
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-protected', 'protection gate runs before the track-changes gate, unaffected by the exemption');
  });
}

test('RED CONTROL: a plain rewrite_paragraph on a pending-revisions document still refuses document-has-pending-revisions -- the comment exemption is scoped to the 5 comment intents only', () => {
  const primary = { blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], document: { trackChanges: PENDING_TC, protection: UNPROTECTED } };
  const r = docxAdapter.classifyOperation(primary, rewriteOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// GH #479 U9.2 (SEPARATE card, 3b969cc2): the list family's document-has-pending-revisions
// exemption now LANDED (adapter.cjs PENDING_REVISIONS_EXEMPT_LIST_INTENTS) -- the RED CONTROL
// this U8.2 file originally asserted here is gone, UPDATED to its own GREEN (full coverage of the
// 6 list intents lives in docx-gh479-u9.2-list-gate-exemption.test.cjs, this one line only keeps
// THIS file's own `applyListOp` fixture from going stale/misleading).
test('GREEN (U9.2, no longer a RED CONTROL): apply_list no longer refuses document-has-pending-revisions -- exempted by GH #479 U9.2, census #8-13', () => {
  const primary = { blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], document: { trackChanges: PENDING_TC, protection: UNPROTECTED } };
  const r = docxAdapter.classifyOperation(primary, applyListOp);
  assert.notEqual(r.evidence && r.evidence.reason, 'document-has-pending-revisions');
});

test('RED CONTROL (census #8-13): apply_list still refuses document-track-changes-on-unsupported -- NOT exempted by U9.2 (list writes stay closed under track mode)', () => {
  const primary = { blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], document: { trackChanges: TRACK_ON_TC, protection: UNPROTECTED } };
  const r = docxAdapter.classifyOperation(primary, applyListOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('classifyOperation: resolve_comment on a CLEAN document (0 pending revisions, track mode off) is entirely unaffected -- still reaches the family classify()', () => {
  const CLEAN_TC = { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
  const primary = primaryWith(CLEAN_TC, { comments: [seedComment()] });
  const r = docxAdapter.classifyOperation(primary, COMMENT_OPS.resolve_comment);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

// ---- classifyIdempotency: the task-level form, exempt only when EVERY planned op is exempt -----

test('classifyIdempotency: a pure resolve_comment task on a pending-revisions document reaches the family level, not the task-wide #418 gate', () => {
  const primary = primaryWith(PENDING_TC, { comments: [seedComment()] });
  const task = { steps: [COMMENT_STEP] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.notEqual(r.evidence && r.evidence.reason, 'document-has-pending-revisions');
});

test('RED CONTROL: classifyIdempotency with a MIXED task (resolve_comment + rewrite_paragraph) still sees the task-wide #418 gate, conservatively', () => {
  const primary = { blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], document: { trackChanges: PENDING_TC, protection: UNPROTECTED, comments: [seedComment()] } };
  const task = { steps: [COMMENT_STEP, { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});
