'use strict';

/**
 * GH #422 U5 (this file's first three tests CHANGED): the card's own technique probe (LIVE, prod bd27de63: RUN = ClearContent + AddText on the ONE direct plain run keeps the field byte-for-byte)
 * replaced the refusal for a field-shaped target with a working run-level write -- those three tests now assert APPLY + the field-holding dispatch; the unobservable (UNREAD / null) refusals and the
 * already-terminal ordering below are UNCHANGED. The refusals that remain for a field paragraph (track mode, block control, inline control, empty replacement) are in
 * docx-gh422-u5-field-paragraph-rewrite.test.cjs.
 *
 * GH #422 S3 v2 (offline, CORRECTED per a maintainer's U3 review #ref point 2): a rewrite over a field
 * (simple or complex) refuses by name at classification, before any dispatch -- mirrors the
 * EXISTING rewrite-target-holds-hyperlink guard (docx-paragraph-lookup-hyperlink-shift-vm.test.cjs:
 * 131) exactly.
 *
 * v1 gated on S1's fields[] -- WRONG: fieldSummaryOf's own error path returns [], the SAME shape
 * as "provably no field", so a paragraph whose ToJSON read actually threw would fail OPEN (no
 * refusal at all). v2 gates on inline[] instead: 'UNREAD' (inlineTypesOf's own NAMED error path)
 * refuses field-state-unobservable; one of pgNum/fldChar/instrText present refuses
 * rewrite-target-holds-field. fields[] stays detail-only (kind/instr), never load-bearing for the
 * refusal itself.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const text = require('../../src/adapters/docx/families/text.cjs');

test('rewrite_paragraph: a target whose inline carries pgNum (SIMPLE field) is APPLY -- dispatched as a field-holding rewrite (GH #422 U5; was FAIL_CLOSED rewrite-target-holds-field)', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline, props: { bold: false } });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Page: PAGE' }, text: 'new text' };
  const fielded = text.classify({ blocks: [block('Page: PAGE', ['pgNum'])] }, op);
  assert.equal(fielded.state, 'APPLY');
  assert.equal(text.lower(op, text.resolve({ blocks: [block('Page: PAGE', ['pgNum'])] }, op.selector, { operation: op }).target).meta.fieldHolding, true);
});

test('rewrite_paragraph: a target whose inline carries fldChar/instrText (COMPLEX field) is APPLY, field-holding dispatch (GH #422 U5; was FAIL_CLOSED fieldKind complex)', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline, props: { bold: false } });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Updated: DATE' }, text: 'new text' };
  const blocks = [block('Updated: DATE', ['fldChar', 'instrText'])];
  assert.equal(text.classify({ blocks }, op).state, 'APPLY');
  assert.equal(text.lower(op, text.resolve({ blocks }, op.selector, { operation: op }).target).meta.fieldHolding, true);
});

test('rewrite_paragraph: a target whose inline is just fldChar (no instrText seen) is APPLY too (GH #422 U5)', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline, props: { bold: false } });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Lone fldChar' }, text: 'new text' };
  assert.equal(text.classify({ blocks: [block('Lone fldChar', ['fldChar'])] }, op).state, 'APPLY');
});

test('REGRESSION (v1 fail-open): a target whose inline is the NAMED [\'UNREAD\'] error state refuses field-state-unobservable, NEVER treated as field-free', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Unreadable ToJSON' }, text: 'new text' };
  const c = text.classify({ blocks: [block('Unreadable ToJSON', ['UNREAD'])] }, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'field-state-unobservable');
});

test('control: no field-shaped inline type -> applied as before (the guard is not a blanket refusal); absent inline (hand-built-mock-only shape) is not a refusal', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Plain paragraph' }, text: 'new text' };
  assert.equal(text.classify({ blocks: [block('Plain paragraph', [])] }, op).state, 'APPLY', 'empty inline array: applied');
  assert.equal(text.classify({ blocks: [block('Plain paragraph', undefined)] }, op).state, 'APPLY', 'absent inline key: applied');
  assert.equal(text.classify({ blocks: [block('Plain paragraph', ['paraDrawing', 'image'])] }, op).state, 'APPLY', 'non-field inline types (GH #289\'s own classes) are not a refusal here');
});

// GH #422 v4: `inline === null` (a non-unique live-text match -- proven reachable with
// resolved.ok === true, docx-gh422-v4-null-inline-reachable.test.cjs) is now the SAME refusal
// as inlineTypesOf's own ['UNREAD'] error path, not a silent APPLY.
test('null inline (non-unique live match / field-state could not be observed) refuses by name, same as UNREAD -- never a silent APPLY', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Plain paragraph' }, text: 'new text' };
  const c = text.classify({ blocks: [block('Plain paragraph', null)] }, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'field-state-unobservable');
});

test('already-terminal stays terminal even when the target carries a field (the fresh-live-selector check runs first)', () => {
  const block = (t, inline) => ({ kind: 'paragraph', text: t, inline });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'new text' }, text: 'new text' };
  const c = text.classify({ blocks: [block('new text', ['pgNum'])] }, op);
  assert.equal(c.state, 'SATISFIED');
});

test('a hyperlink refusal still wins when BOTH hyperlinks and a field-shaped inline are present (hyperlink guard runs first, unchanged order)', () => {
  const block = (t, hyperlinks, inline) => ({ kind: 'paragraph', text: t, hyperlinks, inline });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Pre link post' }, text: 'new text' };
  const c = text.classify({ blocks: [block('Pre link post', [{ text: 'link', url: 'https://x' }], ['pgNum'])] }, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'rewrite-target-holds-hyperlink', 'the pre-existing guard order is unchanged');
});

test('fields[] stays detail-only: its own presence/shape never changes the classify() verdict (inline alone decides)', () => {
  const block = (t, inline, fields) => ({ kind: 'paragraph', text: t, inline, fields });
  const op = { id: 's1', intent: 'rewrite_paragraph', selector: { text: 'Plain with stray fields' }, text: 'new text' };
  // inline says no field; a (hypothetically malformed) non-empty fields[] must NOT override that.
  assert.equal(text.classify({ blocks: [block('Plain with stray fields', [], [{ kind: 'simple', instr: null, result: null }])] }, op).state, 'APPLY');
});
