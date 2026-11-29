'use strict';

/**
 * GH #479 U11.3h (parent #467, track mode ON, opening #8 of the 9 REVERSIBLE families): insert_shape, the SAME single shape the family already supports -- an INLINE shape
 * (no `placement`), body target, `{ afterParagraph }`. U11.1b's own ROUNDS table entry for insert_shape carries no `placement` field at all; this is the measured, REVERSIBLE
 * shape. The family's OWN unchanged command body runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (new revisions
 * bound to the NEW, otherwise-empty PARAGRAPH's own block index -- never a text match, the shape's own text sits in a DrawingML text box, not the paragraph, the SAME shape
 * table-insert.cjs's own U11.3c / image-insert.cjs's own U11.3g use for a table / an image -- no before-state revision lost).
 *
 * This family previously called `trackChangesRefusal` NOWHERE at all (the SAME pre-existing gap table-insert.cjs / image-insert.cjs had before their own U11.3c-2 / U11.3g
 * fixes) -- this card closes that gap in the SAME patch: `revision-state-unobservable` now refuses, named, for both the inline and the floating shape, never stepping aside.
 *
 * A FLOATING shape (shape.placement set) is a DIFFERENT engine mechanism under track mode (SetWrappingStyle/SetHorAlign/SetVerPosition on the shape object, never run inside
 * the tracked bracket), unmeasured there, and stays at the blanket `document-track-changes-on-unsupported` refusal -- the NEG controls below prove this.
 *
 * Offline gate: the decision, the tag, the body shape, and the verify shapes. The LIVE harness decides whether the engine does what U11.1b measured -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const si = require('../../src/adapters/docx/families/shape-insert.cjs');

const ANCHOR = 'GH479U11.3h anchor';
const TAIL = 'GH479U11.3h tail';
const TEXT = 'GH479U11.3h shape text';
const MM = 36000;
const W = 40 * MM;
const H = 20 * MM;
const SHAPE = { type: 'rect', widthMm: 40, heightMm: 20, fill: 'C8C8C8', stroke: '000000', text: TEXT };
const FLOATING = { wrap: 'square', horizontal: { relativeTo: 'margin', align: 'left' }, vertical: { relativeTo: 'paragraph', offsetMm: 0 } };

const row = (type, value, i, author = 'A', reviewedElement) => ({ type, author, date: 1000 + i, reviewedElement: reviewedElement !== undefined ? reviewedElement : `e${i}`, value, authorSeq: i });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
// hand-built blocks (the U11.3a/c/g convention): a resolvable change row is a block with an engineInternalId and a row whose reviewedElement equals it.
const pBlk = (t, i) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `pf${i}` } });
const INLINE = Object.freeze({ drawingType: 'inline', wrapType: 'through', behindDoc: false, hRel: 'column', hAlign: null, hOffset: 0, vRel: 'paragraph', vAlign: null, vOffset: 0 });
const shapeRow = (previous = ANCHOR, over = {}) => ({ text: TEXT, widthEmu: W, heightEmu: H, paragraph: '', previous, ...INLINE, ...over });
const primaryOf = (blocks, tc, shapes = []) => ({ blocks, document: { trackChanges: tc, images: [], shapes } });
const STEP = { intent: 'insert_shape', selector: { afterParagraph: ANCHOR }, shape: { ...SHAPE } };
const FLOATING_STEP = { ...STEP, shape: { ...SHAPE, placement: FLOATING } };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const BEFORE_BLOCKS = [pBlk(ANCHOR, 0), pBlk(TAIL, 1)];
// AFTER: a NEW, otherwise-empty paragraph (P1new) right after the anchor -- the SAME "new block, no text" shape table-insert.cjs's own table block / image-insert.cjs's own image paragraph use.
const AFTER_BLOCKS = [pBlk(ANCHOR, 0), { kind: 'paragraph', text: '', runs: [], engineInternalId: 'P1new', locator: { fingerprint: 'pfnew' } }, pBlk(TAIL, 2)];

test('classify: insert_shape (inline, no placement) under track mode ON reaches APPLY -- the measured, deferred shape', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [row('TextAdd', TAIL, 0, 'Other', 'P1')])]) {
    const p = primaryOf(BEFORE_BLOCKS, tc);
    const r = docxAdapter.classifyOperation(p, opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  }
});

test('NEG: a floating shape (same family, same intent, the UNMEASURED engine mechanism) keeps refusing under track mode ON', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(true, []));
  const r = docxAdapter.classifyOperation(p, opOf(FLOATING_STEP));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('NEG: a still-closed family keeps refusing under track mode ON', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(true, []));
  const r = docxAdapter.classifyOperation(p, opOf({ intent: 'add_bookmark', selector: { text: ANCHOR }, name: 'gh479u113hbm' }));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('GREEN: revision-state-unobservable refuses, named, no dispatch -- the inline shape AND the floating shape, a gap this family had until this card', () => {
  const unobsTc = 'UNOBSERVABLE:trackChanges: malformed shape';
  for (const step of [STEP, FLOATING_STEP]) {
    const p = primaryOf(BEFORE_BLOCKS, unobsTc);
    const r = docxAdapter.classifyOperation(p, opOf(step));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify({ step, r }));
    assert.equal(r.evidence.reason, 'revision-state-unobservable', JSON.stringify({ step, r }));
  }
});

test('POSITIVE CONTROL: a confirmed-clean document (track mode off, zero pending revisions) still dispatches APPLY, unaffected', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(false, []));
  const r = docxAdapter.classifyOperation(p, opOf(STEP));
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
});

test('resolve tags the target ONLY for the inline shape under track mode ON; lower() brackets exactly then, and the untracked body is byte-identical to today\'s', () => {
  const op = opOf(STEP);
  const on = si.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), STEP.selector, { operation: op });
  const off = si.resolve(primaryOf(BEFORE_BLOCKS, tcOf(false, [])), STEP.selector, { operation: op });
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  assert.deepEqual(si.preDispatchCheck(op, on.target), { ok: true });
  const meta = { family: 'shape-insert', action: 'insert', anchorText: ANCHOR, preset: op.preset, widthEmu: op.widthEmu, heightEmu: op.heightEmu, fill: op.fill, stroke: op.stroke, strokeWidthEmu: si.STROKE_WIDTH_EMU, text: op.text, placement: null };
  const lowOff = si.lower(op, off.target);
  assert.equal(lowOff.body, si.commandBody(meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = si.lower(op, on.target);
  assert.ok(lowOn.body.includes(si.commandBody(meta)), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  new vm.Script(`(async function(){${lowOn.body}})`);
});

test('resolve does NOT tag a floating-placement target, even under track mode ON', () => {
  const opFloat = opOf(FLOATING_STEP);
  const rFloat = si.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), opFloat.selector, { operation: opFloat });
  assert.equal('__trackedWrite' in rFloat.target, false);
});

// ---- verify ----
const before = changes => ({ primary: primaryOf(BEFORE_BLOCKS, tcOf(true, changes)) });
const after = (changes, shapes = [shapeRow()]) => ({ primary: primaryOf(AFTER_BLOCKS, tcOf(true, changes), shapes) });
const PRIOR = row('TextAdd', TAIL, 0, 'Other', 'P1');
// the new paragraph's own after-write block index is 1 (AFTER_BLOCKS[1]); its engineInternalId is 'P1new' -- a reviewedElement of 'P1new' resolves to it via the PRIMARY
// byReviewedElement match, the SAME mechanism a real ins/insEmpty row's reviewedElement resolves through (inventory.cjs's own GH #479 U10 support).
const NEWREV = [row('other', undefined, 1, 'Me', 'P1new'), row('TextAdd', '', 2, 'Me', 'P1new')];

test('verify (tracked): the shape landed in the new block + new revisions bound to it + the prior revision kept = ok, at L1 and L3', () => {
  const op = opOf(STEP);
  const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
  const l1 = si.verifyPrimitive(op, b, a); const l3 = si.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});

test('verify (tracked) NEG: no new revision (UNTRACKED silent write) and a LOST prior revision each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = si.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
  const lost = si.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
});

test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: primaryOf(BEFORE_BLOCKS, tcOf(false, [])) };
  const a = { primary: primaryOf(AFTER_BLOCKS, tcOf(false, []), [shapeRow()]) };
  const l1 = si.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(si.verifyPreservation(op, b, a).ok, true);
});
