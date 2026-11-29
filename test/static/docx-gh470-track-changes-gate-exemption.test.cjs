'use strict';

/**
 * GH #470 (Track Changes 3/10, card review): `adapterTrackChangesGate` (adapter.cjs) refuses
 * EVERY DOCX write with `document-has-pending-revisions`/`document-track-changes-on-unsupported`
 * BEFORE any family's own classify() runs -- which would make accept_change permanently
 * unreachable, since its whole purpose is to run on a document THAT HAS pending revisions. This
 * file proves the named exception, scoped ONLY to accept_change: the family's own classify()
 * is reached instead of the #418 gate, while every OTHER intent (a plain rewrite_paragraph, same
 * document) and `adapterProtectionGate` (checked first, unaffected either way) are unchanged.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');

const PENDING_TC = { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'A', text: 'x' }] } };
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const PROTECTED = { present: true, edit: 'readOnly', enforcement: true, rawEdit: 3 };
const REVISION_NOT_PROVEN = 'docx-revision-accept-bridge-write-runtime-not-proven';
// GH #471 U3 point 7 (zero LIVE finding on prod /7, card comment #ref): the SAME runtime-gate
// reason, action-scoped -- a reject_change receipt on an unproven runtime must never claim to be
// about an accept.
const REJECT_REVISION_NOT_PROVEN = 'docx-revision-reject-bridge-write-runtime-not-proven';

const acceptOp = { intent: 'accept_change', selector: { identifier: 'any-id' } };
// a real rewrite_paragraph selector shape, reaching text.cjs's own classifyInner -- unaffected
// by this exemption, the RED CONTROL this card's own review asked for.
const rewriteOp = { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new', preservationMode: 'PRIMITIVE_INTEGRAL' };

test('classifyOperation: accept_change on a pending-revisions document reaches the FAMILY\'s own classify(), not the #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, REVISION_NOT_PROVEN, 'the family\'s own named reason, never document-has-pending-revisions');
});

test('RED CONTROL: a plain rewrite_paragraph on the SAME pending-revisions document still refuses document-has-pending-revisions -- the exemption is scoped to accept_change only', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rewriteOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyOperation: adapterProtectionGate still wins FIRST for accept_change too -- the exemption does not touch protection', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: PROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected', 'protection gate runs before the track-changes gate, unaffected by the exemption');
});

test('classifyOperation: accept_change on a CLEAN document (0 pending revisions) still reaches the family\'s own classify() -- no change in behavior there', () => {
  const CLEAN_TC = { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
  const primary = { document: { trackChanges: CLEAN_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, REVISION_NOT_PROVEN);
});

// ---- classifyIdempotency: the task-level form, exempt only when EVERY planned op is exempt ----

test('classifyIdempotency: a pure accept_change task on a pending-revisions document reaches the family level, not the task-wide #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [{ intent: 'accept_change', selector: { identifier: 'any-id' } }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.deepEqual(r.evidence.states, ['FAIL_CLOSED']);
  assert.equal(r.evidence.reason, undefined, 'no task-wide gate reason attached -- the family-level states carry it instead');
});

test('RED CONTROL: classifyIdempotency with a MIXED task (accept_change + rewrite_paragraph) still sees the task-wide #418 gate, conservatively', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const task = { steps: [{ intent: 'accept_change', selector: { identifier: 'any-id' } }, { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyIdempotency: a pure rewrite_paragraph task on the same document is entirely unaffected -- still the task-wide gate', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const task = { steps: [{ intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

// ---- GH #471 (Track Changes 4/10, review, point 6): the SAME exemption now also
// covers reject_change -- a reject is, by the SAME definition, meant to target a document with
// pending revisions. Mirrors the accept_change coverage above exactly.

const rejectOp = { intent: 'reject_change', selector: { identifier: 'any-id' } };

test('classifyOperation: reject_change on a pending-revisions document ALSO reaches the FAMILY\'s own classify(), not the #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rejectOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, REJECT_REVISION_NOT_PROVEN, 'the family\'s own named reason, action-scoped to reject -- never document-has-pending-revisions, and never the accept-scoped string either');
});

test('classifyOperation: RED CONTROL -- accept_change on the SAME unproven runtime still names the accept-scoped reason, never reject- (no cross-action leakage)', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptOp);
  assert.equal(r.evidence.reason, REVISION_NOT_PROVEN);
});

test('classifyOperation: adapterProtectionGate still wins FIRST for reject_change too', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: PROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rejectOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected');
});

test('classifyIdempotency: a pure reject_change task on a pending-revisions document reaches the family level too, not the task-wide #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [rejectOp] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.deepEqual(r.evidence.states, ['FAIL_CLOSED']);
  assert.equal(r.evidence.reason, undefined);
});

test('classifyIdempotency: RED CONTROL -- a MIXED accept_change + reject_change + rewrite_paragraph task still sees the task-wide #418 gate (the non-exempt step is enough to lose the exemption)', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const task = { steps: [acceptOp, rejectOp, { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyIdempotency: a task mixing accept_change AND reject_change (both exempt) still reaches the family level, no rewrite_paragraph involved', () => {
  const primary = { document: { trackChanges: PENDING_TC, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [acceptOp, rejectOp] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.deepEqual(r.evidence.states, ['FAIL_CLOSED', 'FAIL_CLOSED']);
  assert.equal(r.evidence.reason, undefined, 'no task-wide gate reason -- both steps are exempt');
});

// ---- GH #472 (Track Changes 5/10, internal tracker, U1 decision #ref + dev-chain correction
// #ref): accept_all_changes ALSO covers the SAME exemption, for the SAME reason -- it is, by
// definition, meant to run on a document with one or more pending revisions. Unlike
// accept_change/reject_change, there is no identifier and no runtime/Bridge gate at all, so a
// ONE-entry `allChanges` fixture is needed here (the bare PENDING_TC above has none -- the
// sibling family's own classify() never reaches that far, its runtime-gate branch always fires
// first; this family's classify() goes straight to the fresh count).
const PENDING_TC_ONE = { trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ type: 'TextAdd', author: 'A', date: '2026-01-01T00:00:00Z', reviewedElement: null, value: 'unresolved-for-this-fixture' }], textChanges: { TextAdd: [], TextRem: [] } };
const CLEAN_TC_ALL = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [], textChanges: { TextAdd: [], TextRem: [] } };
const EXPECTED_COUNT_MISMATCH = 'docx-revision-accept-all-expected-count-mismatch';
const acceptAllOp = n => ({ intent: 'accept_all_changes', expectedCount: n });

test('classifyOperation: accept_all_changes on a pending-revisions document reaches the FAMILY\'s own classify() (APPLY), not the #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptAllOp(1));
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.count, 1);
});

test('classifyOperation: accept_all_changes with a WRONG expectedCount is FAIL_CLOSED, named, reaching the family (not the #418 gate\'s own reason)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptAllOp(5));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, EXPECTED_COUNT_MISMATCH);
  assert.equal(r.evidence.count, 1);
  assert.equal(r.evidence.expectedCount, 5);
});

test('classifyOperation: accept_all_changes on a CLEAN document (0 pending) is SATISFIED regardless of expectedCount -- the retry/idempotence branch', () => {
  const primary = { document: { trackChanges: CLEAN_TC_ALL, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptAllOp(3));
  assert.equal(r.state, 'SATISFIED');
  assert.equal(r.evidence.count, 0);
});

test('classifyOperation: adapterProtectionGate still wins FIRST for accept_all_changes too', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: PROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptAllOp(1));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected');
});

test('RED CONTROL: a plain rewrite_paragraph on the SAME pending-revisions document (PENDING_TC_ONE) still refuses document-has-pending-revisions', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rewriteOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyIdempotency: a pure accept_all_changes task reaches the family level, not the task-wide #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [acceptAllOp(1)] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.reason, undefined);
});

test('classifyIdempotency: RED CONTROL -- a MIXED accept_all_changes + rewrite_paragraph task still sees the task-wide #418 gate (the non-exempt step loses the exemption)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const task = { steps: [acceptAllOp(1), { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyIdempotency: a task mixing accept_change AND accept_all_changes (both exempt) still reaches the family level, no rewrite_paragraph involved', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [acceptOp, acceptAllOp(1)] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.evidence.reason, undefined, 'no task-wide gate reason -- both steps are exempt');
});

// ---- GH #473 (Track Changes 6/10, internal tracker, mirror of #472 -- the SAME family module,
// action-parameterized, tracker 27608745 comment #ref): reject_all_changes ALSO covers the SAME
// exemption, for the SAME reason. Mirrors the accept_all_changes coverage above exactly.

const EXPECTED_COUNT_MISMATCH_REJECT = 'docx-revision-reject-all-expected-count-mismatch';
const rejectAllOp = n => ({ intent: 'reject_all_changes', expectedCount: n });

test('classifyOperation: reject_all_changes on a pending-revisions document ALSO reaches the FAMILY\'s own classify() (APPLY), not the #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rejectAllOp(1));
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.count, 1);
});

test('classifyOperation: reject_all_changes with a WRONG expectedCount is FAIL_CLOSED, named and action-scoped to reject (not the accept-scoped string, not the #418 gate\'s own reason)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rejectAllOp(5));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, EXPECTED_COUNT_MISMATCH_REJECT);
  assert.equal(r.evidence.count, 1);
  assert.equal(r.evidence.expectedCount, 5);
});

test('classifyOperation: RED CONTROL -- accept_all_changes on the SAME mismatch still names the accept-scoped reason, never reject- (no cross-action leakage)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, acceptAllOp(5));
  assert.equal(r.evidence.reason, EXPECTED_COUNT_MISMATCH);
});

test('classifyOperation: reject_all_changes on a CLEAN document (0 pending) is SATISFIED regardless of expectedCount -- the retry/idempotence branch', () => {
  const primary = { document: { trackChanges: CLEAN_TC_ALL, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rejectAllOp(3));
  assert.equal(r.state, 'SATISFIED');
  assert.equal(r.evidence.count, 0);
});

test('classifyOperation: adapterProtectionGate still wins FIRST for reject_all_changes too', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: PROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, rejectAllOp(1));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected');
});

test('classifyIdempotency: a pure reject_all_changes task reaches the family level, not the task-wide #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [rejectAllOp(1)] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.reason, undefined);
});

test('classifyIdempotency: RED CONTROL -- a MIXED reject_all_changes + rewrite_paragraph task still sees the task-wide #418 gate (the non-exempt step loses the exemption)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [{ kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const task = { steps: [rejectAllOp(1), { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyIdempotency: a task mixing accept_all_changes AND reject_all_changes (both exempt) still reaches the family level, no rewrite_paragraph involved', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const task = { steps: [acceptAllOp(1), rejectAllOp(1)] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.evidence.reason, undefined, 'no task-wide gate reason -- both steps are exempt');
});

// ---- GH #474 (Track Changes 7/10, internal tracker, U1 plan accepted #ref/#ref): insert_text_tracked
// ALSO covers the SAME exemption, pointed the OTHER way from accept_all_changes/reject_all_changes
// (it ADDS a pending change rather than resolving one) -- the gate exists to protect EXISTING
// pending revisions from an UNTRACKED write, which this intent is not.

const TEXT_PARA = { kind: 'paragraph', text: 'target paragraph', locator: { fingerprint: 'f1' } };
const insertOp = () => ({ intent: 'insert_text_tracked', selector: { text: 'target paragraph' }, insertText: ' extra' });

test('classifyOperation: insert_text_tracked on a pending-revisions document reaches the FAMILY\'s own classify() (APPLY), not the #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [TEXT_PARA], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, insertOp());
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.text, 'target paragraph');
});

test('classifyOperation: insert_text_tracked with a target that does not resolve is FAIL_CLOSED, named, reaching the family (not the #418 gate\'s own reason)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, insertOp());
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'insert-text-tracked-target-not_found');
});

test('classifyOperation: insert_text_tracked on a CLEAN document (0 pending) also reaches the family level, not the #418 gate', () => {
  const CLEAN_TC = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [], textChanges: { TextAdd: [], TextRem: [] } };
  const primary = { document: { trackChanges: CLEAN_TC, protection: UNPROTECTED }, blocks: [TEXT_PARA], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, insertOp());
  assert.equal(r.state, 'APPLY');
});

test('classifyOperation: adapterProtectionGate still wins FIRST for insert_text_tracked too', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: PROTECTED }, blocks: [TEXT_PARA], internalGate: {} };
  const r = docxAdapter.classifyOperation(primary, insertOp());
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-protected');
});

test('classifyIdempotency: a pure insert_text_tracked task reaches the family level, not the task-wide #418 gate', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [TEXT_PARA], internalGate: {} };
  const task = { steps: [insertOp()] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.reason, undefined);
});

test('classifyIdempotency: RED CONTROL -- a MIXED insert_text_tracked + rewrite_paragraph task still sees the task-wide #418 gate (the non-exempt step loses the exemption)', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [TEXT_PARA, { kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } }], internalGate: {} };
  const task = { steps: [insertOp(), { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new' }] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('classifyIdempotency: a task mixing accept_all_changes AND insert_text_tracked (both exempt) still reaches the family level, no rewrite_paragraph involved', () => {
  const primary = { document: { trackChanges: PENDING_TC_ONE, protection: UNPROTECTED }, blocks: [TEXT_PARA], internalGate: {} };
  const task = { steps: [acceptAllOp(1), insertOp()] };
  const r = docxAdapter.classifyIdempotency(primary, task);
  assert.equal(r.evidence.reason, undefined, 'no task-wide gate reason -- both steps are exempt');
});
