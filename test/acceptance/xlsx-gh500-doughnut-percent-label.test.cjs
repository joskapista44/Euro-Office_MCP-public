'use strict';

/**
 * GH #500: set_chart_point_data_label with showPercent on a DOUGHNUT chart point. The family's gate was `pie` only
 * (PERCENT_TYPES); the relaxation is exactly one more chart type. Offline: the plan -> classify -> lower path on the
 * fake observation. The LIVE referee is test/live/xlsx-gh500-doughnut-percent-label-product.live.cjs (stored <c:dLbl>
 * showPercent, a fresh-process read, retry SATISFIED).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const fam = require('../../src/adapters/xlsx/families/chart-point-labels.cjs');

const OFF = Object.freeze({ showSerName: false, showCatName: false, showVal: false, showPercent: false });
const lbl = (level, extra = {}) => ({ level, ...OFF, ...extra });
const chart = (name, type, labels) => ({ name, type, title: null, legend: 'right', series: [{ name: 'S1', values: '$B$2:$D$2', cat: '$B$1:$D$1' }], dataLabels: { ...OFF }, effectiveLabels: labels });
const POINTS = () => ({ '0:0': lbl('POINT'), '0:1': lbl('POINT'), '0:2': lbl('POINT') });
const BAR = () => ({ '0:0': lbl('SERIES'), '0:1': lbl('SERIES'), '0:2': lbl('SERIES') });
const obs = charts => ({ format: 'xlsx', complete: true, sheets: [{ name: 'S', index: 0, used: null }], cells: {}, chartReads: { S: { charts, pivots: [] } }, drawingReads: { S: [] } });
const PCT = Object.freeze({ ...OFF, showPercent: true });
const opOf = (labels = PCT) => { const p = fam.plan({ intent: 'set_chart_point_data_label', sheet: 'S', name: 'C1', series: 0, point: 1, labels }, 0); assert.equal(p.ok, true, p.detail); return p.operation; };

test('GH500 gate set: pie and doughnut carry percent; nothing else was added', () => {
  assert.deepEqual([...fam.PERCENT_TYPES], ['pie', 'doughnut']);
});

test('GH500 classify: showPercent on a doughnut point -> APPLY (the pie control is unchanged)', () => {
  const op = opOf();
  assert.equal(fam.classify(obs([chart('C1', 'doughnut', POINTS())]), op).state, 'APPLY');
  assert.equal(fam.classify(obs([chart('C1', 'pie', POINTS())]), op).state, 'APPLY');
});

test('GH500 classify: every other chart type still refuses percent, named, with the measured list in the evidence', () => {
  const op = opOf();
  for (const type of ['bar', 'lineNormal', 'area', 'stock', 'unknown']) {
    const r = fam.classify(obs([chart('C1', type, BAR())]), op);
    assert.equal(r.state, 'FAIL_CLOSED', type);
    assert.equal(r.evidence.reason, 'xlsx-chart-point-label-percent-not-measured-on-type', type);
    assert.deepEqual(r.evidence.measured, ['pie', 'doughnut'], type);
  }
});

test('GH500 classify: a doughnut point that already shows exactly the percent flag is SATISFIED (retry = zero writes)', () => {
  const op = opOf();
  const now = { ...POINTS(), '0:1': lbl('POINT', { showPercent: true }) };
  assert.equal(fam.classify(obs([chart('C1', 'doughnut', now)]), op).state, 'SATISFIED');
});

test('GH500 classify: percent OFF on a bar is not gated by the type (the gate is for showPercent true only)', () => {
  const off = opOf({ ...OFF, showVal: true });
  assert.equal(fam.classify(obs([chart('C1', 'bar', BAR())]), off).state, 'APPLY');
});

test('GH500 lower: the SAME one setter call positionally, percent last, on a doughnut as on a pie', () => {
  const body = fam.lower(opOf()).body;
  assert.match(body, /SetShowPointDataLabel\(0, 1, false, false, false, true\)/);
});

test('GH500 verify: the post-write read of the doughnut point with percent on is accepted; without it, refused', () => {
  const op = opOf();
  const after = flags => ({ primary: obs([chart('C1', 'doughnut', { ...POINTS(), '0:1': lbl('POINT', flags) })]) });
  assert.equal(fam.verifyPrimitive(op, null, after({ showPercent: true })).ok, true);
  assert.equal(fam.verifyPrimitive(op, null, after({})).ok, false);
});
