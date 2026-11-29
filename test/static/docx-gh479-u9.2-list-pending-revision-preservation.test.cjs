'use strict';

/**
 * GH #479 U9.2 (parent #467): list.cjs's own `verifyPreservation` now ALSO folds in comments.cjs's
 * own `pendingRevisionsExactlyUnchanged` (U8.2 v2 shape, imported, never re-derived) -- the
 * protective check that pairs the gate exemption in docx-gh479-u9.2-list-gate-exemption.test.cjs:
 * a list write is exempted from the document-wide `document-has-pending-revisions` gate because it
 * was MEASURED harmless (U9.1's own LIVE probe), and this re-proves that measurement on every real
 * dispatch, on L3.
 *
 * Mirrors docx-gh479-u8-comment-pending-revision-preservation.test.cjs's own fixture/assertion
 * shape, scoped to the three branches `pendingRevisionsExactlyUnchanged` itself distinguishes
 * (readable+unchanged, readable+changed, unobservable) -- the deeper signature-set comparison for
 * a NON-zero pending-revision count is text.cjs's own `pendingRevisionPreservationCheck`, already
 * covered by that file; this one tests only what U9.2 added (the wrapper call + merge, list-side).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const list = require('../../src/adapters/docx/families/list.cjs');

const TARGET = 'GH479U9.2 target paragraph';

const plainBlock = text => ({ kind: 'paragraph', text, numbering: { present: false }, format: {} });
const listItemState = (ordered, level) => ({ kind: 'list', ordered, items: [{ text: TARGET, numbering: { present: true, level, numId: 'n1' }, format: {} }] });

const op = { id: 's0', intent: 'apply_list', selector: { text: TARGET }, type: 'bullet', level: 0 };

const before = (pendingRevisionCount) => ({ primary: { blocks: [plainBlock(TARGET)], document: pendingRevisionCount === undefined ? {} : { trackChanges: { pendingRevisionCount } } } });
const after = (pendingRevisionCount) => ({ primary: { blocks: [listItemState(false, 0)], document: pendingRevisionCount === undefined ? {} : { trackChanges: { pendingRevisionCount } } } });

test('GREEN: apply_list verifyPreservation PASSes when the list-scoped checks pass AND the pending-revision count (0) is unchanged', () => {
  const r = list.verifyPreservation(op, before(0), after(0));
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.pendingRevisionPreservation, undefined, 'a clean, readable, unchanged count stays off the evidence -- comments.cjs own precedent');
});

test('RED: apply_list verifyPreservation FAILs when the pending-revision count changed (0 -> 1), even though the list-scoped checks alone pass', () => {
  const r = list.verifyPreservation(op, before(0), after(1));
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
});

test('UNMEASURED: apply_list verifyPreservation follows the list-scoped (core) verdict when the pending-revision count itself is unreadable, but attaches unmeasured:true regardless', () => {
  const r = list.verifyPreservation(op, before(undefined), after(undefined));
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revision-count-unobservable');
});

test('RED (core-only): a list-scoped failure (target not found) stays a failure even when the pending-revision count is unchanged, and does not merge in pendingRevisionPreservation', () => {
  const missingOp = { id: 's0', intent: 'apply_list', selector: { text: 'does not exist' }, type: 'bullet', level: 0 };
  const r = list.verifyPreservation(missingOp, before(0), after(0));
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'before-list-target-not_found');
  assert.equal(r.evidence.pendingRevisionPreservation, undefined, 'revision.ok===true and not unmeasured -> comments.cjs own precedent returns core as-is');
});
