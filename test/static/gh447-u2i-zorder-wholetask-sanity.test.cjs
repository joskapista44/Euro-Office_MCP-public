'use strict';

/**
 * GH #447 U2i (the dev-lead's own design -- the LIVE-confirmed close-out of U2h):
 * U2h fixed L1 (the main bug); the LIVE round's only remaining failure was `wholeTaskChecks` (L2)
 * -- STILL the OLD, selector/chain-based lookup + a relativeHeight comparison, which fails for the
 * SAME structural reason L1 used to: it re-resolves by chain (U2c/d/g/h's whole lesson: unreliable
 * post-Copy+Delete) AND reads relativeHeight same-session (the SAME staleness U2h already fixed
 * for L1).
 *
 * The dev-lead's own analysis, confirmed by reading `adapter.cjs`'s `verifyWholeTask` (it re-PLANS `op`
 * fresh from `task`, never from execution state -- `before` is NEVER available to this hook) and
 * `executor.cjs` (L3 -- `verifyPreservation`, REQUIRED for this family's own declared
 * `preservationMode: 'PRIMITIVE_INTEGRAL'` -- runs with REAL `before` access right after L1, and
 * `uncertainty.cjs`'s own `classifyDispatchAttempt` refuses APPLIED status unless L3 ALSO passed):
 * by the time an operation is APPLIED, L1 + L3 have ALREADY, independently, and more reliably
 * proven "target exists once" and "others untouched"; `storedFrontVerify` (post-save) proves "at
 * front". `wholeTaskChecks` does NOT need to re-derive any of the three -- it keeps a deliberately
 * WEAK, `before`-free floor instead: every row of this op's kind is READABLE, and no two share an
 * IDENTICAL content key (a leftover duplicate -- Copy() ran, Delete() of the original did not).
 *
 * RED (a): the chain-shifted shape (today's LIVE shape -- the exact OLD lookup would land on the
 *    wrong row) now PASSES, because the new floor never re-resolves by chain at all.
 * RED (b): two rows with IDENTICAL content (the Delete() that should have removed the original
 *    never ran) -- FAILS, named `z-order-wholetask-duplicate-content`.
 * RED (c): an unreadable family (`document.images`/`document.shapes` missing) -- FAILS, named
 *    `z-order-wholetask-rows-unreadable`.
 * (d): the CORE invariant this leniency relies on -- a non-PASS L1 or L3 verdict refuses APPLIED
 *    status OUTRIGHT (`uncertainty.cjs`'s own classifier, tested directly below) -- and
 *    `executor.cjs`'s own control flow (`if (stopped) return finish(...)`, BEFORE
 *    `wholeTaskVerification = await verifyWholeTask(...)` is ever called) means `wholeTaskChecks`
 *    never even RUNS unless every operation already reached APPLIED. That second half is cited
 *    from a direct reading of `executor.cjs` (the exact lines are named in this file's own
 *    comment), not re-tested here: exercising it end-to-end needs a live session handle/driver,
 *    out of reach for a static unit test -- this file proves the classifier half directly.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const zOrder = require('../../src/adapters/docx/families/z-order.cjs');
const { classifyDispatchAttempt } = require('../../src/core/execution/uncertainty.cjs');
const { PRESERVATION_MODE } = require('../../src/core/execution/plan.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { VERDICT } = require('../../src/core/verification/layers.cjs');

// ---- wholeTaskChecks (L2), the new floor -----------------------------------------------------

const IMAGE_A = { widthEmu: 100, heightEmu: 200, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, part: 'body' };
const IMAGE_B = { widthEmu: 500, heightEmu: 600, drawingType: 'inline', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 700, vRel: 'page', vAlign: null, vOffset: 800, part: 'body' };
const imageOp = { id: 's0', kind: 'image', selector: { paragraph: 'HOST', ordinal: 1 } };

test('RED (a): the OLD lookup would land on the chain-shifted (wrong) row -- the NEW floor never re-resolves by chain/selector at all, and PASSES', () => {
  const shifted = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_B },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
  ] } } };
  // confirms the OLD mechanism really would have been fooled by this data (the chain/selector
  // lookup for ordinal 1 lands on content B, not the row this op moved):
  const oldLookup = zOrder.targetRowFor(shifted.primary, imageOp);
  assert.equal(oldLookup.ok, true);
  assert.notDeepEqual(oldLookup.row, { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_A });
  const checks = zOrder.wholeTaskChecks(imageOp, shifted);
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
  assert.equal(checks[0].reason, 'delegated: identity-L1 + preservation-L3 + zOrderStored');
});

test('RED (b): two rows share IDENTICAL content (Delete() of the original never ran, a leftover duplicate) -- FAILS, named', () => {
  const duplicated = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
  ] } } };
  const checks = zOrder.wholeTaskChecks(imageOp, duplicated);
  assert.equal(checks[0].ok, false);
  assert.equal(checks[0].reason, 'z-order-wholetask-duplicate-content');
});

test('RED (c): an unreadable family (document.images missing) -- FAILS, named, never a crash', () => {
  const checks = zOrder.wholeTaskChecks(imageOp, { primary: { document: {} } });
  assert.equal(checks[0].ok, false);
  assert.equal(checks[0].reason, 'z-order-wholetask-rows-unreadable');
});

test('the common case (distinct content, no duplicate) PASSES, delegated', () => {
  const ok = { primary: { document: { images: [
    { index: 0, paragraph: 'HOST', placement: 'floating', ...IMAGE_A },
    { index: 1, paragraph: 'HOST', placement: 'floating', ...IMAGE_B },
  ] } } };
  const checks = zOrder.wholeTaskChecks(imageOp, ok);
  assert.equal(checks[0].ok, true);
});

test('shape kind reads the SAME way (rowsOfKind/identityKeyFor are kind-dispatched)', () => {
  const shapeOp = { id: 's0', kind: 'shape', selector: { afterParagraph: 'ANCHOR', ordinal: 1 } };
  const SHAPE_A = { widthEmu: 100, heightEmu: 200, drawingType: 'anchor', wrapType: 'square', behindDoc: false, hRel: 'page', hAlign: null, hOffset: 300, vRel: 'page', vAlign: null, vOffset: 400, preset: 'rect', fill: 'A', stroke: 'A', text: null };
  const duplicated = { primary: { document: { shapes: [
    { index: 0, previous: 'ANCHOR', paragraph: '', ...SHAPE_A },
    { index: 1, previous: 'OTHER', paragraph: '', ...SHAPE_A },
  ] } } };
  assert.equal(zOrder.wholeTaskChecks(shapeOp, duplicated)[0].ok, false);
});

// ---- (d): the CORE invariant this leniency relies on -----------------------------------------

test('(d) CORE INVARIANT: a non-PASS L3 (preservation) verdict refuses APPLIED status outright, even with a PASSING L1 -- a lenient wholeTaskChecks can never, by itself, turn this into a reported success (classifyDispatchAttempt, this family\'s own declared PRESERVATION_MODE.PRIMITIVE_INTEGRAL)', () => {
  const c = classifyDispatchAttempt({
    generationBefore: 1,
    generationAfter: 2,
    dispatchResult: { ok: true },
    verification: { verdict: VERDICT.PASS, evidence: { evidence: {} } }, // L1 PASS
    preservationMode: PRESERVATION_MODE.PRIMITIVE_INTEGRAL, // z-order.cjs's own plan() declaration
    integralPreservation: { verdict: VERDICT.FAIL }, // L3 FAIL
  });
  assert.notEqual(c.status, OPERATION_STATUS.APPLIED);
});

test('(d) CORE INVARIANT, the positive control: L1 PASS + L3 PASS together (and ONLY together) reach APPLIED', () => {
  const c = classifyDispatchAttempt({
    generationBefore: 1,
    generationAfter: 2,
    dispatchResult: { ok: true },
    verification: { verdict: VERDICT.PASS, evidence: { evidence: {} } },
    preservationMode: PRESERVATION_MODE.PRIMITIVE_INTEGRAL,
    integralPreservation: { verdict: VERDICT.PASS },
  });
  assert.equal(c.status, OPERATION_STATUS.APPLIED);
});

/*
 * The SECOND half of (d) -- that `executor.cjs` never even CALLS `verifyWholeTask` (so never
 * consults `wholeTaskChecks` at all) unless every operation already reached APPLIED -- is a
 * control-flow fact, cited here from a direct reading of `executor.cjs`, not re-tested: the
 * relevant lines (same function, in order) are
 *
 *   if (stopped) { return finish({ executionOk: false, ... }); }           // BEFORE verifyWholeTask
 *   wholeTaskVerification = await verifyWholeTask({ handle, adapter, task, finalObservation });
 *
 * and `stopped` is set, earlier in the SAME function, the moment any operation's own
 * `classifyDispatchAttempt` result is not APPLIED (`stop(a.op.id, ...)`, called from the per-
 * operation loop for every non-APPLIED outcome). Exercising this end-to-end would need a live
 * session handle/driver (core/session/handle.cjs) this unit test does not construct -- out of
 * scope for a static test of z-order.cjs's own code. The test above proves the half THIS family
 * can prove in isolation: that L3 failing really does refuse APPLIED, which is the fact the
 * control-flow citation above depends on.
 */
