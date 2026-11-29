'use strict';
// GH #479 U10 v5: (1) remove_section_break's L3 re-proof pinned offline (a shrunken revision set FAILS it; an unreadable after-count is
// the named not-measured pass), (2) the dispatch-before target gate now covers the section boundary, (3) the gate's refusal evidence names
// the hosts and the unlocated change types, (4) a measured pending-revision check rides on the receipt entry.
const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const sbr = require('../../src/adapters/docx/families/section-break-remove.cjs');
const { pendingRevisionTargetGate, PENDING_REVISIONS_TARGET_GATED_INTENTS } = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const { applyPendingRevisionPreservationEvidence } = require('../../src/server/docx-write-tools.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const row = (i, el) => ({ type: 'TextAdd', author: 'A', date: 1000 + i, reviewedElement: el === undefined ? `e${i}` : el, value: `v${i}`, authorSeq: i });
const tcOf = rows => ({ trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows });
const SECTIONS = [{ index: 0 }, { index: 1 }];
const paragraphs = extra => [
  { text: 's0', sectionIndex: 0, engineInternalId: 'p0' },
  { text: 's1', sectionIndex: 1, engineInternalId: 'p1' },
  { text: 'other', sectionIndex: 1, engineInternalId: 'p2' },
  ...(extra || []),
];
const inv = (tc, secs = SECTIONS) => normalizeInventory({
  html: '<p>s0</p><p>s1</p><p>other</p>',
  document: { sections: secs, trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [] },
  paragraphs: paragraphs(),
});
const op = { intent: 'remove_section_break', id: 's0', sectionIndex: 0, sectionCount: 2, preservationMode: 'PRIMITIVE_INTEGRAL', selector: { section: { index: 0, of: 2 } } };

test('the section-boundary removal is in the gated list', () => {
  assert.ok(PENDING_REVISIONS_TARGET_GATED_INTENTS.includes('remove_section_break'));
});

test('GATE: a pending change located in the boundary\'s closing paragraph is refused, named target-in-pending-change, with the hosts', () => {
  const r = sbr.classify(inv(tcOf([row(0, 'p0')])), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'target-in-pending-change');
  assert.deepEqual(r.evidence.hostBlockIndexes, [0, 1]);
  assert.equal(r.evidence.blockIndex, 0);
});

test('GATE: a pending change located in the paragraph that opens the next section is refused too', () => {
  const r = sbr.classify(inv(tcOf([row(0, 'p1')])), op);
  assert.equal(r.evidence.reason, 'target-in-pending-change');
  assert.equal(r.evidence.blockIndex, 1);
});

test('GATE: a change located elsewhere (a non-host paragraph) does not stop the removal; an unlocated one does, named', () => {
  assert.equal(sbr.classify(inv(tcOf([row(0, 'p2')])), op).state, 'APPLY');
  const r = sbr.classify(inv(tcOf([row(0, 'zz-unknown')])), op);
  assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
  assert.equal(r.evidence.unresolvedCount, 1);
  assert.equal(r.evidence.pendingRevisionCount, 1);
  assert.equal(r.evidence.unresolved.length, 1);
  assert.equal(r.evidence.unresolved[0].type, 'insertion');
  assert.ok('reason' in r.evidence.unresolved[0]);
});

test('GATE: a readable count of 0 and a document that never asked for its revision state pass through', () => {
  assert.equal(sbr.classify(inv({ trackModeOn: false, pendingRevisionCount: 0, allChanges: [] }), op).state, 'APPLY');
  const noTc = normalizeInventory({ html: '<p>s0</p><p>s1</p><p>other</p>', document: { sections: SECTIONS, protection: PROT, shapes: [], charts: [], images: [] }, paragraphs: paragraphs() });
  assert.equal(sbr.classify(noTc, op).state, 'APPLY');
});

test('GATE: a section-descriptor mismatch keeps its own refusal (the gate only decorates an APPLY)', () => {
  const r = sbr.classify(inv(tcOf([row(0, 'p0')]), [{ index: 0 }, { index: 1 }, { index: 2 }]), op);
  assert.equal(r.evidence.reason, 'section-descriptor-mismatch');
});

test('GATE evidence: the generic gate names the hosts and every unlocated change type for a clean target (delete_shape-shaped call)', () => {
  const primary = inv(tcOf([row(0, 'zz1'), { ...row(1, 'zz2'), type: 'PrChange' }]));
  const r = pendingRevisionTargetGate(primary, { intent: 'delete_shape' }, [2]);
  assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
  assert.equal(r.evidence.unresolvedCount, 2);
  assert.deepEqual(r.evidence.hostBlockIndexes, [2]);
  assert.equal(r.evidence.unresolved.length, 2);
});

// ---- (1) the L3 re-proof, offline: what the product's check does with a section-merge whose pending set differs ----------------
const wrap = p => ({ primary: p });
const merged = tc => normalizeInventory({
  html: '<p>s0</p><p>s1</p><p>other</p>',
  document: { sections: [{ index: 0 }], trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [] },
  paragraphs: [{ text: 's0', sectionIndex: 0 }, { text: 's1', sectionIndex: 0 }, { text: 'other', sectionIndex: 0 }],
});
const four = tcOf([0, 1, 2, 3].map(i => row(i)));

test('L3 re-proof (pinned): a section merge that LOSES pending revisions fails the pending-revision part, named', () => {
  const r = sbr.verifyPreservation(op, wrap(inv(four)), wrap(merged(tcOf([row(0), row(1)]))));
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  assert.equal(r.evidence.pendingRevisionPreservation.beforeCount, 4);
  assert.equal(r.evidence.pendingRevisionPreservation.afterCount, 2);
});

test('L3 re-proof (pinned): an unreadable AFTER count is a pass that names itself not-measured -- this is the only way a shrunken set can pass', () => {
  const r = sbr.verifyPreservation(op, wrap(inv(four)), wrap(merged(undefined)));
  assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
  assert.equal(r.evidence.pendingRevisionPreservation.afterReadable, false);
});

test('L3 re-proof: an unchanged set attaches the measured counts (additive)', () => {
  const r = sbr.verifyPreservation(op, wrap(inv(four)), wrap(merged(four)));
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-unchanged-by-signature');
  assert.equal(r.evidence.pendingRevisionPreservation.beforeCount, 4);
  assert.equal(r.evidence.pendingRevisionPreservation.afterCount, 4);
});

// ---- (4) the receipt carries the measured evidence -------------------------------------------------------------------------------
const finalWith = evidence => ({ execution: { preservationVerification: [{ evidence: { operationId: 's0', evidence } }] } });

test('receipt: a measured check is attached to the operation as scalars only; the not-measured case and an op without evidence are untouched', () => {
  const receipt = { operations: [{ id: 's0', status: 'APPLIED' }, { id: 's1', status: 'APPLIED' }] };
  const out = applyPendingRevisionPreservationEvidence(receipt, finalWith({ pendingRevisionPreservation: { reason: 'pending-revisions-unchanged-by-signature', beforeCount: 27, afterCount: 27, proof: 'x', extra: { nested: 1 } } }));
  assert.deepEqual(out.operations[0].pendingRevisionPreservation, { reason: 'pending-revisions-unchanged-by-signature', beforeCount: 27, afterCount: 27 });
  assert.equal('pendingRevisionPreservation' in out.operations[1], false);
  const unmeasured = applyPendingRevisionPreservationEvidence(receipt, finalWith({ pendingRevisionPreservation: { reason: 'pending-revision-count-unobservable', unmeasured: true } }));
  assert.equal('pendingRevisionPreservation' in unmeasured.operations[0], false);
  assert.deepEqual(applyPendingRevisionPreservationEvidence(receipt, null).operations, receipt.operations);
});

test('the adapter exposes remove_section_break classify through the same gate (planned op, not a hand-built one)', () => {
  const planned = planOperations({ steps: [{ intent: 'remove_section_break', section: { index: 0, of: 2 } }] });
  assert.equal(planned.ok, true);
  const r = docxAdapter.classifyOperation(inv(tcOf([row(0, 'p0')])), planned.operations[0]);
  assert.equal(r.evidence.reason, 'target-in-pending-change');
});
