'use strict';

/**
 * GH #433 U2 (the review decision on this card's own U1/U1 v2 run-level findings, #ref):
 * replace_shape_text -- a PARTIAL, formatting-preserving find/replace on an existing shape's text.
 * These are the SAME style of offline unit tests the sibling set_shape_text family uses
 * (gh302-g4-shape-text.test.cjs): direct calls against hand-built observation facets and the
 * generated command body's STRING content, no fake-driver execution -- a real run-level write needs
 * a real Document Server, which is U3's own LIVE harness (not run here).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const W = require('../../src/server/write-tools.cjs');
const fam = require('../../src/adapters/xlsx/families/shape-text-replace.cjs');
const shapeText = require('../../src/adapters/xlsx/shape-text.cjs');
const { req } = require('../fakes/write-wiring.cjs');
const { plainDispatchResult } = require('../../src/drivers/eurooffice/xlsx-driver.cjs');

const shapeRaw = (name, text, extra = {}) => ({ kind: 'shape', name, parent: 'S', pos: { fromCol: 1, colOffset: 0, fromRow: 1, rowOffset: 0 }, width: 914400, height: 457200, rotation: 0, flipH: false, flipV: false, text, strokeWidth: 0, fillLineColor: 'UNOBSERVABLE:x', ...extra });
const obs = list => ({ format: 'xlsx', complete: true, sheets: [{ name: 'S', index: 0, used: null }], cells: {}, drawingReads: { S: list } });
const stepOf = (extra = {}) => ({ intent: 'replace_shape_text', sheet: 'S', name: 'Box 1', find: '80', replace: '50', expectedCount: 1, ...extra });
const opOf = s => { const p = fam.plan(s, 0); assert.equal(p.ok, true, p.detail); return p.operation; };

test('schema + plan: a valid step passes; missing/extra fields, bad find/replace, bad expectedCount all refused, named', () => {
  assert.equal(W.validateWriteRequest(req([stepOf()])).ok, true);
  const bad = [
    [{ font: 'bold' }, /does not support field/],
    [{ find: '' }, /find must be a non-empty string/],
    [{ find: 'a\nb' }, /no line break or control character/],
    [{ find: 'x'.repeat(501) }, /at most 500 characters/],
    [{ replace: 'a\tb' }, /replace must be a string/],
    [{ expectedCount: 0 }, /expectedCount must be an integer/],
    [{ expectedCount: -1 }, /expectedCount must be an integer/],
    [{ expectedCount: 1.5 }, /expectedCount must be an integer/],
    [{ expectedCount: 1001 }, /expectedCount must be an integer/],
  ];
  for (const [extra, why] of bad) {
    const p = fam.plan(stepOf(extra), 0);
    assert.equal(p.ok, false, JSON.stringify(extra));
    assert.match(p.detail, why, JSON.stringify(extra));
  }
});

// GH #478 (alice's own first LIVE call, PRE_DISPATCH REFUSED_SHAPE on a Hungarian workbook): the
// default shape name Hungarian Excel gives (and read_drawings' own output returns) is "Téglalap N",
// and the sheet it lived on was itself accented ('Ügyfélminősítési adatlap') -- both schema-level
// (write-tools.cjs's SHAPE_NAME) and family-level (shape-text-replace.cjs's own plan()) used to be
// ASCII-only. Both layers are checked here, matching the real failure (schema runs first).
test('schema + plan (GH #478): a Hungarian sheet AND shape name both pass -- schema level (SHAPE_NAME) and family level (plan())', () => {
  const step = stepOf({ sheet: 'Ügyfélminősítési adatlap', name: 'Téglalap 1' });
  assert.equal(W.validateWriteRequest(req([step])).ok, true, 'schema level (SHAPE_NAME pattern)');
  const p = fam.plan(step, 0);
  assert.equal(p.ok, true, p.detail);
  assert.equal(p.operation.selector.sheet, 'Ügyfélminősítési adatlap');
});

test('schema + plan (GH #478): a sheet name the shared sheetNameProblem refuses (apostrophe) is refused BY THAT NAME, not a generic quoting message', () => {
  const p = fam.plan(stepOf({ sheet: "O'Brien" }), 0);
  assert.equal(p.ok, false);
  assert.match(p.detail, /sheet-name-apostrophe-unsupported/);
});

test('schema + plan (GH #478): an ASCII sheet/name pair is UNCHANGED (regression guard)', () => {
  const p = fam.plan(stepOf({ sheet: 'Sheet1', name: 'Box_1' }), 0);
  assert.equal(p.ok, true, p.detail);
});

test('countOccurrences: non-overlapping, left to right, zero for an empty needle', () => {
  assert.equal(fam.countOccurrences('80 and 80 again', '80'), 2);
  assert.equal(fam.countOccurrences('aaaa', 'aa'), 2, 'non-overlapping: aa|aa, not aa|a|a');
  assert.equal(fam.countOccurrences('nothing here', 'xyz'), 0);
  assert.equal(fam.countOccurrences('anything', ''), 0);
});

test('classify: find present exactly expectedCount times -> APPLY; a count mismatch (present, but not as many) -> FAIL_CLOSED, named', () => {
  const op = opOf(stepOf({ expectedCount: 1 }));
  assert.equal(fam.classify(obs([shapeRaw('Box 1', shapeText.encode(['Price: 80 pont']))]), op).state, 'APPLY');
  const mismatch = fam.classify(obs([shapeRaw('Box 1', shapeText.encode(['Price: 80, also 80']))]), op);
  assert.equal(mismatch.state, 'FAIL_CLOSED');
  assert.equal(mismatch.evidence.reason, 'xlsx-shape-text-expected-count-mismatch');
  assert.equal(mismatch.evidence.findCount, 2);
});

test('classify: multiple matches across multiple paragraphs are counted together', () => {
  const op = opOf(stepOf({ expectedCount: 3 }));
  const text = shapeText.encode(['80 and 80 here', 'another 80 there']);
  assert.equal(fam.classify(obs([shapeRaw('Box 1', text)]), op).state, 'APPLY');
});

test('classify retry: find absent, replace present at least expectedCount times -> SATISFIED (0 write)', () => {
  const op = opOf(stepOf({ find: '80', replace: '50', expectedCount: 1 }));
  assert.equal(fam.classify(obs([shapeRaw('Box 1', shapeText.encode(['Price: 50 pont']))]), op).state, 'SATISFIED');
});

test('classify retry LIMIT (named, not hidden): find absent, replace present but FEWER than expectedCount -> FAIL_CLOSED, not SATISFIED', () => {
  const op = opOf(stepOf({ find: '80', replace: '50', expectedCount: 2 }));
  const out = fam.classify(obs([shapeRaw('Box 1', shapeText.encode(['Price: 50 pont']))]), op);
  assert.equal(out.state, 'FAIL_CLOSED');
  assert.equal(out.evidence.reason, 'xlsx-shape-text-find-absent-replace-insufficient');
});

test('classify: no such shape / an image / an unobservable text -> named FAIL_CLOSED', () => {
  const op = opOf(stepOf());
  assert.equal(fam.classify(obs([shapeRaw('Other', shapeText.encode(['x']))]), op).evidence.reason, 'xlsx-shape-text-no-such-shape');
  const image = { kind: 'image', name: 'Box 1', parent: 'S', pos: { fromCol: 1, colOffset: 0, fromRow: 1, rowOffset: 0 }, width: 914400, height: 457200, rotation: 0, flipH: false, flipV: false };
  assert.equal(fam.classify(obs([image]), op).evidence.reason, 'xlsx-shape-text-not-a-shape');
  assert.equal(fam.classify(obs([shapeRaw('Box 1', 'UNOBSERVABLE:CAPABILITY_MISSING')]), op).state, 'FAIL_CLOSED');
});

test('lower: scans every paragraph/run before mutating; a run-boundary-spanning match refuses named, before any ClearContent/AddText; a clean match replaces run by run', () => {
  const body = fam.lower(opOf(stepOf())).body;
  assert.match(body, /shape-identity/);
  // the scan: per-paragraph full-text count vs the SUM of each run's own count
  assert.match(body, /perRunCount !== fullCount/);
  assert.match(body, /stage: 'match-spans-runs'/);
  // the scan completes (collecting `targets`) BEFORE the apply loop runs -- textually, the apply loop
  // (ClearContent/AddText) appears strictly AFTER the match-spans-runs check in the generated body
  const spansAt = body.indexOf('match-spans-runs');
  const clearAt = body.indexOf('ClearContent()');
  assert.ok(spansAt >= 0 && clearAt > spansAt, 'the span-check textually precedes the mutation');
  assert.match(body, /\.ClearContent\(\)/);
  assert.match(body, /\.AddText\(newText\)/);
  assert.match(body, /"80"/);
  assert.match(body, /"50"/);
});

// GH #433 U2 v2 (the review's own LIVE finding, #ref): a run-boundary refusal reported from
// INSIDE the command, before any mutation, still lands as DISPATCHED_OUTCOME_UNKNOWN at the
// generic executor layer -- classifyDispatchAttempt()'s own "dispatched" flag is set purely by the
// session's mutation generation bumping BEFORE the driver call (core/execution/uncertainty.cjs),
// not by whether the command chose to mutate. That generic layer is shared by every adapter and is
// NOT changed here.
//
// GH #433 U2 v3: v2's own fixture here built uncertainty.dispatchEvidence BY HAND, with
// `stage` placed directly at its top level -- a shape the real XLSX driver never produces for a
// "plain" command. The REAL path is `dispatch()` -> `runInEditor()` -> `plainDispatchResult(r)`
// (xlsx-driver.cjs), which previously nested the family's own `res.stage` one level down, inside
// `dispatchEvidence.evidence.stage`, and only promoted it into `dispatchEvidence.outcome` (prefixed
// `script-`) -- never onto `dispatchEvidence`'s own top level, which is exactly what failureOf()
// reads. So v2's hand-built fixture passed while the live receipt stayed silent: the fixture and
// reality disagreed on the one thing the test was supposed to prove (probe-must-reproduce-the-
// real-invocation-shape). Fixed at the source (plainDispatchResult now also carries a top-level
// `stage`); this test now builds dispatchEvidence by calling that real function, not by imagining
// its shape, so a future regression there would fail THIS test, not just stay invisible in prod.
test('GH #433 U2 v3: plainDispatchResult() carries the script\'s own stage at its own top level, additively', () => {
  const r = { ok: true, outcome: 'command-completed', result: { ok: false, stage: 'match-spans-runs', paragraphIndex: 0, fullCount: 1, perRunCount: 0 } };
  const d = plainDispatchResult(r);
  assert.equal(d.ok, false);
  assert.equal(d.outcome, 'script-match-spans-runs', 'the prefixed outcome is unchanged');
  assert.deepEqual(d.evidence, r.result, 'the raw script result is still carried verbatim, unchanged');
  assert.equal(d.stage, 'match-spans-runs', 'the family-named stage is now additionally carried at the top level');

  // NEG: a script result with no string stage (e.g. a family that never names one) -- no stage key
  const rNoStage = { ok: true, result: { ok: false, detail: 'unnamed failure' } };
  assert.equal('stage' in plainDispatchResult(rNoStage), false);

  // NEG: a transport-level failure (timeout/threw) -- no r.result at all, so no stage, unchanged shape
  const rTimeout = { ok: false, outcome: 'command-callback-timeout' };
  const dTimeout = plainDispatchResult(rTimeout);
  assert.equal('stage' in dTimeout, false);
  assert.equal(dTimeout.ok, false);
  assert.equal(dTimeout.outcome, 'command-callback-timeout', 'r.outcome still passes through on this branch, unchanged');

  // NEG: a successful dispatch -- the ok:true branch is untouched, no stage leaks onto it
  const rOk = { ok: true, outcome: 'command-completed', result: { ok: true, replacedCount: 1 } };
  assert.equal(plainDispatchResult(rOk).ok, true);
  assert.equal('stage' in plainDispatchResult(rOk), false);
});

test('GH #433 U2 v3: failureOf() surfaces the family-named dispatch stage end to end, via the real dispatch path, additively', () => {
  const r = { ok: true, outcome: 'command-completed', result: { ok: false, stage: 'match-spans-runs', paragraphIndex: 0, fullCount: 1, perRunCount: 0 } };
  const dispatchEvidence = plainDispatchResult(r);
  const uncertainWithStage = {
    status: 'DISPATCHED_OUTCOME_UNKNOWN',
    uncertainty: { reason: 'DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', dispatchEvidence },
  };
  const f = W.failureOf(uncertainWithStage, { l1: null, l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'DISPATCH_REFUSED_NOT_PROVEN_PRE_DISPATCH', 'the generic reason is unchanged');
  assert.equal(f.dispatchStage, 'match-spans-runs', 'the family-named stage is now additionally surfaced, end to end');

  // NEG: no dispatchEvidence (a throw, or a family that never names a stage) -- no dispatchStage key at all, not undefined/null
  const uncertainNoEvidence = { status: 'DISPATCHED_OUTCOME_UNKNOWN', uncertainty: { reason: 'DISPATCH_THREW', dispatchEvidence: { threw: true, detail: 'x' } } };
  const f2 = W.failureOf(uncertainNoEvidence, { l1: null, l3: null });
  assert.equal('dispatchStage' in f2, false, 'a dispatchEvidence without its own string stage field adds nothing');

  // NEG: the plain degenerate case (no uncertainty object at all) still works, unchanged
  const f3 = W.failureOf({ status: 'DISPATCHED_OUTCOME_UNKNOWN' }, { l1: null, l3: null });
  assert.equal(f3.reason, 'dispatched-outcome-unknown');
  assert.equal('dispatchStage' in f3, false);
});

test('verify: L1 find absent + enough replace; L3 keeps every other drawing and this shape\'s other fields, with the literal find/replace transform', () => {
  const op = opOf(stepOf({ find: '80', replace: '50', expectedCount: 1 }));
  const other = shapeRaw('Other', shapeText.encode(['keep']), { pos: { fromCol: 5, colOffset: 0, fromRow: 5, rowOffset: 0 } });
  const before = { primary: obs([shapeRaw('Box 1', shapeText.encode(['Price: 80 pont'])), other]) };
  const wantAfter = { primary: obs([shapeRaw('Box 1', shapeText.encode(['Price: 50 pont'])), other]) };
  assert.equal(fam.verifyPrimitive(op, before, wantAfter).ok, true);
  assert.equal(fam.verifyPrimitive(op, before, { primary: obs([shapeRaw('Box 1', shapeText.encode(['Price: 80 pont'])), other]) }).ok, false, 'find still present');
  assert.equal(fam.verifyPreservation(op, before, wantAfter).ok, true);
  assert.equal(fam.verifyPreservation(op, before, { primary: obs([shapeRaw('Box 1', shapeText.encode(['Price: 50 pont'])), shapeRaw('Other', shapeText.encode(['changed']), { pos: other.pos })]) }).ok, false, 'another shape\'s text changed');
  assert.equal(fam.verifyPreservation(op, before, { primary: obs([shapeRaw('Box 1', shapeText.encode(['Price: 50 pont']), { rotation: 30 }), other]) }).ok, false, 'this shape changed more than its text');
});
