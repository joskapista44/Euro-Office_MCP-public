'use strict';

/**
 * GH #422 v3: `tocMayBeStale` / `remedy` receipt augmentation (owner acceptance, verbatim: "the TOC
 * is never silently left stale"). Three offline layers, matching the three links in the chain:
 *   1. text.cjs / paragraph.cjs's own verifyPrimitive evidence carries `targetKind` (the SAME
 *      evidence object that reaches `appliedOperations` -- NOT classify()'s, which the executor
 *      discards once dispatch succeeds).
 *   2. docxAdapter.verifyWholeTask names a 'toc-identifiability-after-task' check, carrying the
 *      post-task `document.toc` identifiability as `detail.tocIdentifiable`.
 *   3. docx-write-tools.cjs's own `applyTocMayBeStale(receipt, final)` reads both of the above by
 *      NAME and produces the three outcomes: omitted (no heading touched) | true + remedy
 *      (identifiable) | null, no remedy (unconfirmed, never guessed into false).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const text = require('../../src/adapters/docx/families/text.cjs');
const paragraph = require('../../src/adapters/docx/families/paragraph.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { applyTocMayBeStale } = require('../../src/server/docx-write-tools.cjs');

const obsOf = html => ({ primary: normalizeInventory({ html }) });
// paragraph.cjs's own verifyDelete also checks the section structure is unchanged (GH #413
// defense in depth, unrelated to targetKind) -- a MATCHING, minimal section on both sides keeps
// that axis out of the way of what these tests actually exercise.
const obsOfWithSection = html => ({ primary: normalizeInventory({ html, document: { sections: [{}] } }) });

// ---- layer 1: targetKind reaches verifyPrimitive's own evidence ---------------------------------

test('text.cjs verifyPrimitive: targetKind:"heading" when the rewritten target was a heading', () => {
  const OLD = 'Old Heading';
  const op = { id: 's0', intent: 'rewrite_paragraph', selector: { text: OLD }, text: 'New Heading' };
  const before = obsOf(`<h1>${OLD}</h1><p>body</p>`);
  const after = obsOf(`<h1>New Heading</h1><p>body</p>`);
  const v = text.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.equal(v.evidence.targetKind, 'heading');
});

test('text.cjs verifyPrimitive: targetKind:"paragraph" for a plain body-paragraph rewrite', () => {
  const OLD = 'Old body text';
  const op = { id: 's0', intent: 'rewrite_paragraph', selector: { text: OLD }, text: 'New body text' };
  const before = obsOf(`<h1>Heading</h1><p>${OLD}</p>`);
  const after = obsOf(`<h1>Heading</h1><p>New body text</p>`);
  const v = text.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.equal(v.evidence.targetKind, 'paragraph');
});

test('paragraph.cjs verifyDelete: targetKind:"heading" when the deleted target was a heading', () => {
  const op = { id: 's0', intent: 'delete_paragraph', selector: { text: 'Gone Heading', before: 'Lead', after: 'Tail' } };
  const before = obsOfWithSection('<p>Lead</p><h2>Gone Heading</h2><p>Tail</p>');
  const after = obsOfWithSection('<p>Lead</p><p>Tail</p>');
  const v = paragraph.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.equal(v.evidence.targetKind, 'heading');
});

test('paragraph.cjs verifyDelete: targetKind:"paragraph" for a plain deleted body paragraph', () => {
  const op = { id: 's0', intent: 'delete_paragraph', selector: { text: 'Gone body', before: 'Lead', after: 'Tail' } };
  const before = obsOfWithSection('<p>Lead</p><p>Gone body</p><p>Tail</p>');
  const after = obsOfWithSection('<p>Lead</p><p>Tail</p>');
  const v = paragraph.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.equal(v.evidence.targetKind, 'paragraph');
});

// ---- layer 2: docxAdapter.verifyWholeTask names the toc-identifiability check -------------------

test('docxAdapter.verifyWholeTask: names toc-identifiability-after-task, tocIdentifiable:true when document.toc resolves', async () => {
  const task = { id: 't', steps: [{ intent: 'rewrite_paragraph', selector: { text: 'X' }, text: 'X' }] };
  const planned = planOperations(task);
  assert.equal(planned.ok, true, planned.detail);
  const finalObservation = { primary: normalizeInventory({ html: '<p>X</p>', document: { toc: { present: true, index: 0, gallery: 'TOC' } } }) };
  const r = await docxAdapter.verifyWholeTask(null, task, finalObservation);
  const c = r.checks.find(x => x.name === 'toc-identifiability-after-task');
  assert.ok(c, 'the named check must be present');
  assert.equal(c.ok, true, 'this check never itself fails the task');
  assert.equal(c.detail.tocIdentifiable, true);
});

test('docxAdapter.verifyWholeTask: tocIdentifiable:false when document.toc is null (unconfirmed)', async () => {
  const task = { id: 't', steps: [{ intent: 'rewrite_paragraph', selector: { text: 'X' }, text: 'X' }] };
  const finalObservation = { primary: normalizeInventory({ html: '<p>X</p>', document: { toc: null } }) };
  const r = await docxAdapter.verifyWholeTask(null, task, finalObservation);
  const c = r.checks.find(x => x.name === 'toc-identifiability-after-task');
  assert.equal(c.detail.tocIdentifiable, false);
});

// ---- layer 3: applyTocMayBeStale -- the three outcomes, never a fourth --------------------------

function finalOf({ appliedTargetKinds = [], tocIdentifiable = null }) {
  const appliedOperations = appliedTargetKinds.map((k, i) => ({
    operationId: `s${i}`, status: 'APPLIED',
    evidence: { evidence: { targetKind: k } },
  }));
  const checks = tocIdentifiable === null ? [] : [{ name: 'toc-identifiability-after-task', ok: true, detail: { tocIdentifiable } }];
  return { execution: { appliedOperations, wholeTaskVerification: { evidence: { checks } } } };
}

test('applyTocMayBeStale: OMITTED when no applied operation touched a heading', () => {
  const r = applyTocMayBeStale({ ok: true }, finalOf({ appliedTargetKinds: ['paragraph', 'paragraph'], tocIdentifiable: true }));
  assert.ok(!('tocMayBeStale' in r), 'the field must be absent, not false');
  assert.ok(!('remedy' in r));
});

test('applyTocMayBeStale: true + remedy when a heading was touched AND the TOC is identifiable', () => {
  const r = applyTocMayBeStale({ ok: true }, finalOf({ appliedTargetKinds: ['paragraph', 'heading'], tocIdentifiable: true }));
  assert.equal(r.tocMayBeStale, true);
  assert.equal(r.remedy, 'update_table_of_contents');
});

test('applyTocMayBeStale: null, NO remedy, when a heading was touched but the TOC could not be confirmed (never guessed into false)', () => {
  const r = applyTocMayBeStale({ ok: true }, finalOf({ appliedTargetKinds: ['heading'], tocIdentifiable: false }));
  assert.equal(r.tocMayBeStale, null);
  assert.ok(!('remedy' in r), 'no named remedy against an unidentified TOC');
});

test('applyTocMayBeStale: a list_item target is never treated as a heading', () => {
  const r = applyTocMayBeStale({ ok: true }, finalOf({ appliedTargetKinds: ['list_item'], tocIdentifiable: true }));
  assert.ok(!('tocMayBeStale' in r));
});

test('applyTocMayBeStale: a SATISFIED (no-op) operation never counts as a heading touch', () => {
  const final = { execution: { appliedOperations: [{ operationId: 's0', status: 'SATISFIED', evidence: { evidence: { targetKind: 'heading' } } }], wholeTaskVerification: { evidence: { checks: [{ name: 'toc-identifiability-after-task', ok: true, detail: { tocIdentifiable: true } }] } } } };
  const r = applyTocMayBeStale({ ok: true }, final);
  assert.ok(!('tocMayBeStale' in r), 'only APPLIED (an actual write) counts, never a no-op SATISFIED');
});

test('applyTocMayBeStale: preserves every other receipt key unchanged (additive merge)', () => {
  const r = applyTocMayBeStale({ ok: true, tool: 'docx_execute_task', operations: [] }, finalOf({ appliedTargetKinds: ['heading'], tocIdentifiable: true }));
  assert.equal(r.ok, true);
  assert.equal(r.tool, 'docx_execute_task');
  assert.deepEqual(r.operations, []);
});

test('applyTocMayBeStale: no applied operations at all -> OMITTED, no throw on a missing/empty execution shape', () => {
  assert.doesNotThrow(() => applyTocMayBeStale({ ok: false }, null));
  const r = applyTocMayBeStale({ ok: false }, null);
  assert.ok(!('tocMayBeStale' in r));
});
