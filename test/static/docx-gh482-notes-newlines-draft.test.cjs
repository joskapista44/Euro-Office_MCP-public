'use strict';

/**
 * GH #482 U3 (LANDED -- an internal branch, LIVE-
 * confirmed by): offline tests for the INPUT-SHAPE decision: `newLines`
 * (string[], the header-footer.cjs "lines" shape) as an alternative to `newText` on
 * edit_footnote/edit_endnote, mutually exclusive. `newLines.length === 1` normalizes to
 * `operation.newText` -- BYTE-IDENTICAL to the RELEASED v1 shape (every single-paragraph case in
 * test/acceptance/gh377-docx-edit-delete-note.test.cjs stays unchanged). `newLines.length > 1`
 * carries as `operation.newLines` (array) -- the actual multi-paragraph WRITE primitive
 * (editNoteCommandBody's own rewrite-in-place/Push/RemoveElement) is tested directly against
 * fakes in gh377-docx-edit-delete-note.test.cjs; this file stays scoped to the input-shape
 * contract (plan()/schema), not the primitive's own mechanics.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const notes = require('../../src/adapters/docx/families/notes.cjs');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const task = (...steps) => ({ id: 'g482', steps });
const efText = (text, newText, extra = {}) => ({ intent: 'edit_footnote', text, newText, ...extra });
const efLines = (text, newLines, extra = {}) => ({ intent: 'edit_footnote', text, newLines, ...extra });

// ---- notes.cjs plan(): the single source of truth for the mutual-exclusion + length rules ------

test('plan(): newText alone -- unchanged behavior, operation.newText set, no newLines field', () => {
  const r = notes.plan(efText('old', 'new'), 0);
  assert.equal(r.ok, true);
  assert.equal(r.operation.newText, 'new');
  assert.equal(Object.prototype.hasOwnProperty.call(r.operation, 'newLines'), false);
});

test('plan(): newLines with exactly one entry normalizes to operation.newText (byte-identical downstream shape)', () => {
  const r = notes.plan(efLines('old', ['new single']), 0);
  assert.equal(r.ok, true);
  assert.equal(r.operation.newText, 'new single');
  assert.equal(Object.prototype.hasOwnProperty.call(r.operation, 'newLines'), false);
});

// GH #482 U3 v2 (point 3): the exactly-one-of DECISION moved from plan() to classify()
// -- a plan()-level refusal never reached the receipt with a NAMED reason (mapExecutionResult's
// own plan-failed outcome has no path for plan()'s own `detail` string). plan() now accepts BOTH-
// or NEITHER, carrying whichever fields were present straight into the operation; classify()
// refuses it, named, the SAME mechanism docx-note-multi-paragraph-not-supported/docx-note-
// ambiguous already use (a FAIL_CLOSED operation with evidence, which DOES reach the receipt).

test('plan(): BOTH newText and newLines present -- ok:true now (the decision moved to classify()), operation carries BOTH fields untouched', () => {
  const r = notes.plan({ intent: 'edit_footnote', text: 'old', newText: 'a', newLines: ['b'] }, 0);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.operation.newText, 'a');
  assert.deepEqual(r.operation.newLines, ['b']);
});

test('plan(): NEITHER newText nor newLines present -- ok:true now, operation carries NEITHER field', () => {
  const r = notes.plan({ intent: 'edit_footnote', text: 'old' }, 0);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(Object.prototype.hasOwnProperty.call(r.operation, 'newText'), false);
  assert.equal(Object.prototype.hasOwnProperty.call(r.operation, 'newLines'), false);
});

test('classify(): BOTH newText and newLines present -- FAIL_CLOSED, named docx-note-edit-text-and-lines-exclusive, runs BEFORE any document read (primary=null is safe)', () => {
  const r = notes.classify(null, { intent: 'edit_footnote', text: 'old', newText: 'a', newLines: ['b'] });
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r));
  assert.equal(r.evidence.reason, 'docx-note-edit-text-and-lines-exclusive');
});

test('classify(): NEITHER newText nor newLines present -- FAIL_CLOSED, the SAME named reason', () => {
  const r = notes.classify(null, { intent: 'edit_footnote', text: 'old' });
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r));
  assert.equal(r.evidence.reason, 'docx-note-edit-text-and-lines-exclusive');
});

// POSITIVE CONTROL: exactly one of the two does NOT hit this refusal -- classify() proceeds to
// noteEditDeleteState (which needs a real primary; a null one fails on IDENTIFICATION, a
// DIFFERENT reason, proving the exclusivity check itself did not fire).
test('classify(): POSITIVE CONTROL -- exactly one of newText/newLines does not trigger the exclusivity refusal (a null primary fails later, on identification, not on this check)', () => {
  const r = notes.classify(null, { intent: 'edit_footnote', text: 'old', newText: 'a' });
  assert.notEqual(r.evidence && r.evidence.reason, 'docx-note-edit-text-and-lines-exclusive', JSON.stringify(r));
});

test('plan(): newLines with 2+ entries -- ok:true, operation.newLines carries the FULL array, NEVER silently truncated to the first entry (the data-loss shape this test must catch)', () => {
  const r = notes.plan(efLines('old', ['first', 'second']), 0);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.deepEqual(r.operation.newLines, ['first', 'second']);
  assert.equal(Object.prototype.hasOwnProperty.call(r.operation, 'newText'), false);
});

// RED CONTROL: a plan() that silently used newLines[0] whenever newLines.length > 1 (dropping the
// rest) would pass a naive "ok:true" check but LOSE the second paragraph's text -- this control
// proves the real function's operation carries the WHOLE array, not just the first entry.
test('RED CONTROL: a plan() that silently truncated newLines to the first entry would produce a DIFFERENT operation.newLines than the real one', () => {
  const wrongPlan = step => ({ ok: true, operation: { newText: step.newLines[0] } }); // the hazard
  const wrong = wrongPlan(efLines('old', ['first', 'second']));
  assert.equal(wrong.operation.newText, 'first', 'the broken planner silently accepts this and drops "second"');
  const real = notes.plan(efLines('old', ['first', 'second']), 0);
  assert.notDeepEqual(real.operation, wrong.operation, 'the real planner must disagree with the broken one on this exact input');
  assert.deepEqual(real.operation.newLines, ['first', 'second']);
});

test('plan(): newLines with an empty-string entry -- refused', () => {
  const r = notes.plan(efLines('old', ['']), 0);
  assert.equal(r.ok, false);
  assert.match(r.detail, /non-empty string/);
});

test('plan(): newLines with 0 entries -- refused (schema-level minItems:1 mirrored here too)', () => {
  const r = notes.plan(efLines('old', []), 0);
  assert.equal(r.ok, false);
  assert.match(r.detail, /1-200 entries/);
});

test('plan(): newLines with 201 entries -- refused (the HF_LINES maxItems:200 bound, mirrored)', () => {
  const r = notes.plan(efLines('old', Array.from({ length: 201 }, (_, i) => `line ${i}`)), 0);
  assert.equal(r.ok, false);
  assert.match(r.detail, /1-200 entries/);
});

test('plan(): an unsupported field is STILL refused (newLines did not loosen the field allowlist)', () => {
  const r = notes.plan({ intent: 'edit_footnote', text: 'old', newText: 'new', bogus: 1 }, 0);
  assert.equal(r.ok, false);
  assert.match(r.detail, /field-unsupported/);
});

// ---- the SAME checks, through the REAL end-to-end validator (docx-write-tools.cjs's own
// validateDocxWriteRequest -- schema AND plan() in one call), not just notes.cjs's own plan() in
// isolation -- proves the schema change (newLines added, newText no longer schema-required)
// actually reaches a real request, both directions. NOTE: this validator runs schema AND the
// family's plan() together -- a schema-level AND a plan()-level refusal surface the SAME
// `code: 'REFUSED_SHAPE'`, distinguished only by `reason`'s text; there is no separate
// "schema passed, plan failed" status to assert on here. ----------------------------------------

test('validateDocxWriteRequest: edit_footnote with newLines (single entry) -- ok:true, 1 planned operation (newText is no longer schema-required)', () => {
  const r = validateDocxWriteRequest({ fileId: '1', task: task(efLines('old', ['new'])) });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.plannedOperations, 1);
});

test('validateDocxWriteRequest: edit_footnote with newLines (2+ entries) -- ok:true, 1 planned operation (GH #482 U3, LANDED)', () => {
  const r = validateDocxWriteRequest({ fileId: '1', task: task(efLines('old', ['first', 'second'])) });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.plannedOperations, 1);
});

test('validateDocxWriteRequest: edit_footnote with newText ALONE -- ok:true, 1 planned operation (the released v1 shape, unchanged)', () => {
  const r = validateDocxWriteRequest({ fileId: '1', task: task(efText('old', 'new')) });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.plannedOperations, 1);
});

test('validateDocxWriteRequest: edit_footnote with NEITHER newText nor newLines -- ok:true now (GH #482 U3 v2: neither schema nor plan() refuses this anymore; the exclusivity decision moved to classify(), which validateDocxWriteRequest never reaches -- it only runs schema + plan(), pure, no session)', () => {
  const r = validateDocxWriteRequest({ fileId: '1', task: task({ intent: 'edit_footnote', text: 'old' }) });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.plannedOperations, 1);
});

test('validateDocxWriteRequest: edit_footnote with BOTH newText and newLines -- ok:true too, for the SAME reason', () => {
  const r = validateDocxWriteRequest({ fileId: '1', task: task({ intent: 'edit_footnote', text: 'old', newText: 'a', newLines: ['b'] }) });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.plannedOperations, 1);
});

test('validateDocxWriteRequest: a non-array newLines is refused, named, at SCHEMA level (type:array) -- before plan() ever runs', () => {
  const r = validateDocxWriteRequest({ fileId: '1', task: task({ intent: 'edit_footnote', text: 'old', newLines: 'not-an-array' }) });
  assert.equal(r.ok, false);
  assert.equal(r.code, 'REFUSED_SHAPE', JSON.stringify(r));
  assert.match(r.reason, /newLines must be a array/);
});
