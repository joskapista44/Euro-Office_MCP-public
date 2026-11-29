'use strict';
// GH #479 U10 v6: the dispatch-before pending-revision target gate's FAIL_CLOSED evidence reaches the receipt's failure.evidence
// (it used to be dropped, leaving only {stage, reason}); every other CLASSIFICATION refusal is unchanged.
const test = require('node:test');
const assert = require('node:assert/strict');
const W = require('../../src/server/write-tools.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');

const v = { fileId: '1', task: { id: 't' } };
const finalFor = evidence => ({ ok: false, execution: { appliedOperations: [{ operationId: 's0', status: 'FAILED', evidence: { stage: 'classification', state: 'FAIL_CLOSED', evidence } }] } });
const failureOf = evidence => W.mapExecutionResult(finalFor(evidence), v, 'docx_execute_task').operations[0].failure;

test('target-in-pending-change: block, change type, hosts and counts reach failure.evidence', () => {
  const f = failureOf({ reason: 'target-in-pending-change', blockIndex: 3, changeType: 'insertion', author: 'A', hostBlockIndexes: [3, 4], pendingRevisionCount: 27, secret: { nested: 1 } });
  assert.equal(f.stage, 'CLASSIFICATION');
  assert.equal(f.reason, 'target-in-pending-change');
  assert.deepEqual(f.evidence, { blockIndex: 3, pendingRevisionCount: 27, changeType: 'insertion', author: 'A', hostBlockIndexes: [3, 4] });
});

test('pending-revision-location-unproven: the unlocated sample (scalars only, max 5) and its first reason reach the receipt', () => {
  const unresolved = Array.from({ length: 8 }, (_, i) => ({ type: 'other', rawType: `Raw${i}`, author: 'A', reason: 'revision-location-unresolved', extra: { x: 1 } }));
  const f = failureOf({ reason: 'pending-revision-location-unproven', unresolvedCount: 8, firstUnresolvedReason: 'revision-location-unresolved', unresolved, hostBlockIndexes: [], pendingRevisionCount: 27 });
  assert.equal(f.evidence.unresolvedCount, 8);
  assert.equal(f.evidence.firstUnresolvedReason, 'revision-location-unresolved');
  assert.equal(f.evidence.unresolved.length, 5);
  assert.deepEqual(Object.keys(f.evidence.unresolved[0]).sort(), ['author', 'rawType', 'reason', 'type']);
  assert.deepEqual(f.evidence.hostBlockIndexes, []);
});

test('NEG. CONTROL: any OTHER classification refusal carries no failure.evidence (unchanged)', () => {
  const f = failureOf({ reason: 'document-has-pending-revisions', pendingRevisionCount: 4, blockIndex: 1 });
  assert.equal('evidence' in f, false);
  assert.equal(f.reason, 'document-has-pending-revisions');
});

test('end to end through the real gate: a refusal produced by classifyOperation maps to a failure with the gate evidence', () => {
  const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
  const primary = normalizeInventory({
    html: '<p>host</p>',
    document: { images: [{ index: 0, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: 'host' }], shapes: [], charts: [], protection: PROT,
      trackChanges: { trackModeOn: false, pendingRevisionCount: 2, allChanges: [{ type: 'TextAdd', author: 'A', date: 1000, reviewedElement: 'nowhere', value: 'zzz', authorSeq: 0 }, { type: 'TextAdd', author: 'A', date: 1001, reviewedElement: 'nowhere2', value: 'yyy', authorSeq: 1 }] } },
    paragraphs: [{ text: 'host', engineInternalId: 'h' }],
  });
  const op = planOperations({ steps: [{ intent: 'delete_image', selector: { index: 0 } }] }).operations[0];
  const refusal = docxAdapter.classifyOperation(primary, op);
  assert.equal(refusal.state, 'FAIL_CLOSED');
  const f = failureOf(refusal.evidence);
  assert.equal(f.reason, 'pending-revision-location-unproven');
  assert.equal(f.evidence.unresolvedCount, 2);
  assert.ok(f.evidence.unresolved.length > 0);
  assert.ok(Array.isArray(f.evidence.hostBlockIndexes));
});

test('v7: the table row / column / merge-split families\' own classification evidence reaches failure.evidence (scalars only); a non-table reason does not', () => {
  const row = failureOf({ reason: 'table-row-terminal-unprovable', rows: 4, terminalRowCount: 6, groupFinalRowCount: 6, targetRow: 0, junk: { x: 1 } });
  assert.deepEqual(row.evidence, { rows: 4, terminalRowCount: 6, groupFinalRowCount: 6, targetRow: 0 });
  const del = failureOf({ reason: 'delete-target-present-but-column-count-not-terminal-plus-one', columns: 4, terminalColumnCount: 5, groupFinalColumnCount: 5, targetColumn: 1 });
  assert.deepEqual(del.evidence, { columns: 4, terminalColumnCount: 5, groupFinalColumnCount: 5, targetColumn: 1 });
  assert.deepEqual(failureOf({ reason: 'split-target-not-found', candidates: 0 }).evidence, { candidates: 0 });
  const mg = failureOf({ reason: 'merge-terminal-contract-mismatch', derivedText: 'a b', derivedSpan: { rows: 1, cols: 2 }, declaredText: 'ab', declaredSpan: { rows: 1, cols: 2 } });
  assert.deepEqual(mg.evidence, { derivedText: 'a b', declaredText: 'ab', derivedSpan: { rows: 1, cols: 2 }, declaredSpan: { rows: 1, cols: 2 } });
  assert.equal('evidence' in failureOf({ reason: 'image-index-not-found', candidates: 1 }), false, 'NEG. CONTROL: a reason outside those families stays evidence-free');
});
