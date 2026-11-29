'use strict';

/**
 * GH488 U10 (zero LIVE finding): write-tools.cjs's own GH488 U9 `columnWidths.grid` entry named
 * only `matches`/`expectedCount` -- the raw grid arrays themselves (one entry per logical column,
 * twips) were dropped, leaving a caller unable to tell WHICH column disagreed or by how much from
 * the receipt alone. Carried bounded the same way as the other GH #96/L-18/1 lists: at most 64
 * integer entries per array, plus a `*Total` when truncated.
 *
 * table-dimensions.cjs's own GH488 U8 `grid` object is `{ expected, observed, matches }`, where
 * `observed` is `docx-driver.cjs`'s `dimGridOf()` return -- an int array (twips), a named
 * `UNOBSERVABLE:...` string, or `null` (read clean, grid genuinely absent). Each is carried its
 * own way; neither the UNOBSERVABLE string nor null is coerced into an array.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { failureOf } = require('../../src/server/write-tools.cjs');

const entry = familyEvidence => ({
  status: 'DISPATCHED_OUTCOME_UNKNOWN',
  evidence: { ok: false, evidence: familyEvidence, operationId: 0 },
  uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', operationIndex: 0, dispatchAttempted: true, dispatchEvidence: { ok: true }, mutationGeneration: 2, verificationOutcome: 'FAIL' },
});
const gridOf = f => f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'columnWidths.grid');

test('RED today: the grid entry carries the full expected/observed int arrays, not just a count', () => {
  const fd = { columnWidths: { grid: { expected: [2000, 3000, 4000], observed: [1134, 1134, 1134], matches: false } } };
  const f = failureOf(entry({ fieldDiagnostics: fd }), { l1: 'FAIL', l3: null });
  const g = gridOf(f);
  assert.ok(g, 'the grid entry must be present');
  assert.deepEqual(g.expected, [2000, 3000, 4000]);
  assert.deepEqual(g.observed, [1134, 1134, 1134], 'the live /11 symptom: the in-session grid is still the creation grid, side by side with what was requested');
  assert.equal(g.matches, false);
});

test('bounded: more than 64 columns truncate both arrays, with expectedTotal/observedTotal naming the real count', () => {
  const many = Array.from({ length: 70 }, (_, i) => i);
  const fd = { columnWidths: { grid: { expected: many, observed: many.map(x => x + 1), matches: false } } };
  const f = failureOf(entry({ fieldDiagnostics: fd }), { l1: 'FAIL', l3: null });
  const g = gridOf(f);
  assert.equal(g.expected.length, 64);
  assert.equal(g.observed.length, 64);
  assert.equal(g.expectedTotal, 70);
  assert.equal(g.observedTotal, 70);
});

test('observed UNOBSERVABLE (dimGridOf()\'s own named string, e.g. a cap or a non-numeric grid entry) is carried as a string, never coerced into an array', () => {
  const fd = { columnWidths: { grid: { expected: [2000, 3000], observed: 'UNOBSERVABLE:grid-value', matches: false } } };
  const f = failureOf(entry({ fieldDiagnostics: fd }), { l1: 'FAIL', l3: null });
  const g = gridOf(f);
  assert.deepEqual(g.expected, [2000, 3000]);
  assert.equal(g.observedUnobservable, 'UNOBSERVABLE:grid-value');
  assert.equal('observed' in g, false);
});

test('observed null (read clean, grid genuinely absent) omits both observed and observedUnobservable -- never a bare null in the receipt', () => {
  const fd = { columnWidths: { grid: { expected: [2000, 3000], observed: null, matches: false } } };
  const f = failureOf(entry({ fieldDiagnostics: fd }), { l1: 'FAIL', l3: null });
  const g = gridOf(f);
  assert.equal('observed' in g, false);
  assert.equal('observedUnobservable' in g, false);
});

test('no regression: the per-cell columnWidths entries and rowHeights/layout are unaffected by the grid change', () => {
  const fd = {
    columnWidths: { rows: [[{ expected: 2000, observed: { type: 'dxa', w: 2000 }, matches: true }]], grid: { expected: [2000], observed: [2000], matches: true } },
    layout: { expected: 'fixed', observed: 'fixed', matches: true },
  };
  const f = failureOf(entry({ fieldDiagnostics: fd }), { l1: 'FAIL', l3: null });
  const cell = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'columnWidths' && x.row === 0 && x.col === 0);
  assert.equal(cell.observed, 2000);
  const lay = f.verifyEvidence.fieldDiagnostics.find(x => x.field === 'layout');
  assert.equal(lay.observed, 'fixed');
});
