'use strict';

/**
 * GH488 U9 (zero LIVE finding Re #ref/#ref): table-dimensions.cjs's own GH488 U8
 * `fieldDiagnostics` (verifyPrimitive FAIL, per-field expected/observed/matches) is computed and
 * then discarded at write-tools.cjs's failureOf() DISPATCHED_OUTCOME_UNKNOWN branch -- the SAME
 * pickScalars gap GH #96's `unsupported` and L-18/1's `unobservable` already had, caught the same
 * way: flattened into a bounded, scalar-only list on `failure.verifyEvidence.fieldDiagnostics`.
 *
 * The l1-envelope shape mirrors orchestrate.cjs's own (verification.evidence = { ok, evidence,
 * operationId }, the family's own verifyPrimitive() return nested one level under its own
 * `evidence` key -- uncertainty.cjs's own doc comment on `familyEvidence` names this exact path),
 * the SAME convention gh474-v9's own `entry()` helper and gh434's sibling test already use.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

/** executor.cjs's own appliedOperations.record() shape when l1 RAN (returnedOk && post.ok):
 *  `evidence: l1.evidence` -- the L1 envelope itself, family evidence nested under its own `.evidence`. */
const entry = familyEvidence => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: { ok: false, evidence: familyEvidence, operationId: 0 },
  uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', operationIndex: 0, dispatchAttempted: true, dispatchEvidence: { ok: true }, mutationGeneration: 2, verificationOutcome: 'FAIL' },
});

const FD = {
  columnWidths: {
    rows: [
      [{ expected: 2000, observed: { type: 'dxa', w: 1134 }, matches: false }, { expected: 3000, observed: { type: 'dxa', w: 1134 }, matches: false }],
    ],
    grid: { expected: [2000, 3000], observed: [1134, 1134], matches: false },
  },
  rowHeights: [{ row: 0, expected: { rule: 'atLeast', height: 600 }, observed: { rule: 'auto', twips: 240 }, matches: false }],
  layout: { expected: 'fixed', observed: 'autofit', matches: false },
};

test('RED today: a fieldDiagnostics-carrying FAIL reaches failure.verifyEvidence as a bounded, named list', () => {
  const f = failureOf(entry({ table: 0, fields: { columnWidths: [2000, 3000] }, dimensionsAfter: {}, fieldDiagnostics: FD }), { l1: 'FAIL', l3: null });
  assert.equal(f.stage, 'DISPATCH');
  assert.equal(f.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
  assert.ok(Array.isArray(f.verifyEvidence && f.verifyEvidence.fieldDiagnostics), 'fieldDiagnostics must reach verifyEvidence as a list');
  const cell = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'columnWidths' && x.row === 0 && x.col === 0);
  assert.ok(cell, 'the columnWidths[0][0] entry must be present');
  assert.equal(cell.expected, 2000);
  assert.equal(cell.observed, 1134, 'the {type,w} descriptor is reduced to its scalar w, side by side with expected');
  assert.equal(cell.matches, false);
  const grid = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'columnWidths.grid');
  assert.ok(grid);
  assert.equal(grid.matches, false);
  // GH488 U10 superseded the count-only shape with the bounded int arrays below -- see the U10
  // test file for the dedicated coverage of `expected`/`observed`/the UNOBSERVABLE string case.
  assert.deepEqual(grid.expected, [2000, 3000]);
  const rh = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'rowHeights');
  assert.ok(rh);
  assert.equal(rh.row, 0);
  assert.equal(rh.expected, 600, 'rowHeights.expected is reduced to the requested height, not the {rule,height} object');
  assert.equal(rh.observed, 240, 'the observed {rule,twips} descriptor is reduced to its scalar twips');
  const lay = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'layout');
  assert.ok(lay);
  assert.equal(lay.expected, 'fixed');
  assert.equal(lay.observed, 'autofit');
});

test('bounded: more than 10 flattened entries truncate, with fieldDiagnosticsTotal naming the real count', () => {
  const manyRows = Array.from({ length: 3 }, () => Array.from({ length: 5 }, () => ({ expected: 1000, observed: { w: 500 }, matches: false })));
  const f = failureOf(entry({ fieldDiagnostics: { columnWidths: { rows: manyRows } } }), { l1: 'FAIL', l3: null });
  assert.equal(f.verifyEvidence.fieldDiagnostics.length, 10);
  assert.equal(f.verifyEvidence.fieldDiagnosticsTotal, 15);
});

test('no regression: a family with no fieldDiagnostics key is unaffected (fieldDiagnostics key absent entirely)', () => {
  const f = failureOf(entry({ expected: 'GH474_TRACKED_INSERT', matchCount: 0 }), { l1: 'FAIL', l3: null });
  assert.equal('fieldDiagnostics' in (f.verifyEvidence || {}), false);
  assert.equal('fieldDiagnosticsTotal' in (f.verifyEvidence || {}), false);
  assert.equal(f.verifyEvidence.expected, 'GH474_TRACKED_INSERT');
});

test('PASS fields (verifyPrimitive matched before FAILing elsewhere) still report matches:true, not filtered out', () => {
  const fd = { layout: { expected: 'fixed', observed: 'fixed', matches: true } };
  const f = failureOf(entry({ fieldDiagnostics: fd }), { l1: 'FAIL', l3: null });
  const lay = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'layout');
  assert.equal(lay.matches, true);
});

test('no regression: the existing observation-unavailable shape (GH #474 v9) is unaffected when no fieldDiagnostics key is present', () => {
  const e = { status: 'DISPATCHED_OUTCOME_UNKNOWN', evidence: { ok: true, evidence: { reason: 'observation-unavailable', outcome: 'observation-live-read-failed', detail: 'empty live projection' } }, uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE' } };
  const f = failureOf(e, { l1: null, l3: null });
  assert.deepEqual(f.verifyEvidence, { outcome: 'observation-live-read-failed', detail: 'empty live projection', reason: 'observation-unavailable' });
});
