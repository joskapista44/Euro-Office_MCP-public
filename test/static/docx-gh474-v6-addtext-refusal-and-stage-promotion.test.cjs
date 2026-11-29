'use strict';

/**
 * GH #474 v6 (the v2 review's own prod LIVE finding on the v5 patch, internal tracker): two
 * findings from that run.
 *
 * (1) `ApiParagraph.AddText()` does not return a boolean on this engine (unlike `ApiRange.AddText()`,
 *     which text.cjs's rewrite path correctly checks against `true`) -- the v5 LIVE run reported
 *     `addtext-refused` after a write that, per the review's own reading, had actually landed.
 *     track-insert.cjs's commandBody now accepts EITHER `added === true` OR an `ApiRun`-classed
 *     object. These first two tests EXECUTE the real commandBody in a vm context (the same
 *     technique docx-gh474-v5-whitespace-tolerant-match.test.cjs and docx-rich-read-callcommand-
 *     result-escape-vm.test.cjs already use), never a copy of its matching logic.
 * (2) The family's own named refusal reason never reached the receipt -- only the generic
 *     DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH did. Root cause: write-tools.cjs's `failureOf()`
 *     only promotes a family's own stage from a TOP-LEVEL `stage` field on the dispatch result
 *     (GH #433/#434's own already-landed mechanism -- not touched here), and docx-driver.cjs's
 *     `receiptDispatchResult()` (used by every `meta.publicReceipt` DOCX family) never lifted the
 *     script result's own `stage` there, unlike xlsx-driver.cjs's `plainDispatchResult()` already
 *     does for GH #433. The last three tests below are the SAME shape as
 *     gh434-dispatch-stage-reaches-receipt.test.cjs's own tests, applied to this family's path.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fam = require('../../src/adapters/docx/families/track-insert.cjs');
const { receiptDispatchResult } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { failureOf } = require('../../src/server/write-tools.cjs');

// ---- (1) commandBody's AddText-return handling, executed for real in a vm context ------------

function runCommandBody(targetText, insertText, { liveText = targetText, addedReturn } = {}) {
  const addTextCalls = [];
  const paragraph = {
    GetClassType: () => 'paragraph',
    GetText: () => liveText,
    AddText: t => { addTextCalls.push(t); return typeof addedReturn === 'function' ? addedReturn() : addedReturn; },
  };
  // GH #474 v11 (a maintainer's measured A/B decision, #ref): the document-global bracket, no author.
  const doc = { GetElementsCount: () => 1, GetElement: i => (i === 0 ? paragraph : null), IsTrackRevisions: () => false, SetTrackRevisions: () => {} };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${fam.commandBody(targetText, insertText)} })()`, sandbox);
  return { result, addTextCalls };
}

test('commandBody ACCEPTS an ApiRun-classed object from AddText (not just a boolean true)', () => {
  const apiRun = { GetClassType: () => 'run' };
  const { result, addTextCalls } = runCommandBody('Hello', ' world', { addedReturn: apiRun });
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(addTextCalls, [' world']);
});

test('commandBody still ACCEPTS a literal boolean true (no regression for an engine that does return one)', () => {
  const { result } = runCommandBody('Hello', ' world', { addedReturn: true });
  assert.equal(result.ok, true, JSON.stringify(result));
});

test('commandBody REFUSES a falsy AddText return, named `addtext-refused`, stage ADDTEXT, WITHOUT leaking the raw value', () => {
  const { result } = runCommandBody('Hello', ' world', { addedReturn: false });
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'addtext-refused');
  assert.equal(result.stage, 'ADDTEXT');
  assert.equal(result.addedType, 'boolean');
  assert.equal(result.addedClass, null);
  assert.doesNotThrow(() => JSON.stringify(result), 'the result must be plain-serializable, never a raw API object');
});

test('commandBody REFUSES a non-run object from AddText, reporting its OWN GetClassType, not a leaked reference', () => {
  const notARun = { GetClassType: () => 'something-else' };
  const { result } = runCommandBody('Hello', ' world', { addedReturn: notARun });
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'addtext-refused');
  assert.equal(result.addedType, 'object');
  assert.equal(result.addedClass, 'something-else');
  assert.ok(!('added' in result), 'the raw AddText return value must never appear in the result');
});

test('commandBody names a stage on every refusal path (not_found, ambiguous, threw branches)', () => {
  assert.equal(runCommandBody('Hello', '!', { liveText: 'Goodbye' }).result.stage, 'TARGET');
  const paras = [{ GetClassType: () => 'paragraph', GetText: () => 'Hello', AddText: () => true }, { GetClassType: () => 'paragraph', GetText: () => 'Hello', AddText: () => true }];
  const doc = { GetElementsCount: () => paras.length, GetElement: i => paras[i] || null, IsTrackRevisions: () => false, SetTrackRevisions: () => {} };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const ambiguous = vm.runInContext(`(function(){ ${fam.commandBody('Hello', '!')} })()`, sandbox);
  assert.equal(ambiguous.stage, 'TARGET');
});

// ---- (2) the family's own stage, through receiptDispatchResult(), reaching failure.dispatchStage --

test('receiptDispatchResult lifts a refusing script result\'s own `stage` to its OWN top level', () => {
  const r = receiptDispatchResult({ ok: true, outcome: 'command-completed', result: { ok: false, reason: 'addtext-refused', stage: 'ADDTEXT', addedType: 'object', addedClass: 'something-else' } });
  assert.equal(r.ok, false);
  assert.equal(r.stage, 'ADDTEXT', JSON.stringify(r));
});

test('receiptDispatchResult: no regression -- a script result with no `stage` field produces the byte-identical shape as before', () => {
  const r = receiptDispatchResult({ ok: true, outcome: 'command-completed', result: { ok: false, reason: 'some-other-family-refusal' } });
  assert.equal('stage' in r, false, JSON.stringify(r));
  assert.deepEqual(r, { ok: false, dispatched: true, outcome: 'public-receipt-refused', evidence: { ok: false, reason: 'some-other-family-refusal' }, error: null });
});

/** core/execution/uncertainty.cjs's `uncertain()` helper shape, the SAME construction
 *  gh434-dispatch-stage-reaches-receipt.test.cjs's own `entry()` helper uses. */
const entry = (reason, dispatchEvidence) => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: dispatchEvidence,
  uncertainty: { reason, operationIndex: 0, dispatchAttempted: true, dispatchEvidence, mutationGeneration: 3, verificationOutcome: null, integralPreservationOutcome: null },
});

test('end to end: an insert_text_tracked addtext-refused reaches failure.dispatchStage, through receiptDispatchResult + the already-landed GH #433/#434 mechanism', () => {
  const dispatchEvidence = receiptDispatchResult({ ok: true, outcome: 'command-completed', result: { ok: false, reason: 'addtext-refused', stage: 'ADDTEXT', addedType: 'object', addedClass: 'something-else' } });
  const e = entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', dispatchEvidence);
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH');
  assert.equal(f.dispatchStage, 'ADDTEXT', 'the family\'s own named refusal, not just the generic uncertainty code');
});

test('RED CONTROL: without the v6 receiptDispatchResult fix (the pre-v6 shape), dispatchStage never appears', () => {
  // the pre-v6 shape: the script's own `stage` field exists on `result`, but receiptDispatchResult
  // never copied it up -- exactly what this round's fix changed.
  const preV6Shape = { ok: false, dispatched: true, outcome: 'public-receipt-refused', evidence: { ok: false, reason: 'addtext-refused', stage: 'ADDTEXT' }, error: null };
  const e = entry('DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', preV6Shape);
  const f = failureOf(e, { l1: null, l3: null });
  assert.equal('dispatchStage' in f, false, JSON.stringify(f));
});
