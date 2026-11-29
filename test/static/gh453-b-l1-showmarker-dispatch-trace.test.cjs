'use strict';

/**
 * GH #453 "B" L1 (a LIVE finding): a `markers.show` write on a
 * line chart with a hidden group marker (chart-level showMarker + series[1].marker.symbol in one
 * task) came back `OPERATION_FAILED`, `statuses: [DISPATCHED_OUTCOME_UNKNOWN]` on the the production host /13
 * window -- with NO way to tell which step (the write gate, the Bridge write() call itself, or
 * the generic L1/preservation check) actually failed. the ask: the SAME named, scoped
 * dispatch-result lift docx-driver.cjs's generic path already does for `rowStage` (table/row),
 * mirroring the G12 clearStale trace -- the command body's RAW `showMarker`
 * Bridge result surfaced onto the dispatch result's own top level, so a harness report can see
 * WHICH stage failed. Explicitly scoped to tracing, NOT the core executor/verification layer
 * (the requirement: "the core executor / verification stay unchanged, the trace shows in the harness report").
 *
 * This file proves, offline (no DS):
 *   RED    before this round, chart-format.cjs's commandBody collapsed the Bridge result to a
 *          bare string (`applied[].ret`), and docx-driver.cjs's dispatch() never read it -- a
 *          caller reading `r.showMarker` off the dispatch result got `undefined`, regardless of
 *          which stage actually failed.
 *   GREEN  `showMarkerLiftOf(command, result)` (the extracted, exported, pure function the
 *          generic path now calls) reproduces the lift correctly for every named shape
 *          `__eoGh453BLineChartShowMarkerWrite` can actually return (ok:true | gate-fail |
 *          write-fail), filters to ONLY the four named primitive fields (never a blanket
 *          pass-through of an arbitrary `result.showMarker` shape), and is scoped to
 *          `family:'chart-format', action:'format_chart'` ONLY -- no other family's `result` is
 *          read this way.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { commandBody } = require('../../src/adapters/docx/families/chart-format.cjs');

const chartFormatCommand = { meta: { family: 'chart-format', action: 'format_chart' } };
const otherCommand = { meta: { family: 'table', action: 'row' } };

test('GREEN: a successful showMarker write lifts { ok: true } onto the dispatch result', () => {
  const lifted = driver.showMarkerLiftOf(chartFormatCommand, { ok: true, applied: [], showMarker: { ok: true } });
  assert.deepEqual(lifted, { ok: true });
});

test('GREEN: a gate-fail (__eoBridgeWriteGate refusal) lifts ok/stage/reason/mutation, the EXACT shape __eoGh453BLineChartShowMarkerWrite returns on that branch', () => {
  const raw = { ok: false, stage: 'bridge-write-gate', reason: 'PATCH_VERSION_MISMATCH', mutation: 'NONE' };
  const lifted = driver.showMarkerLiftOf(chartFormatCommand, { ok: true, applied: [], showMarker: raw });
  assert.deepEqual(lifted, { ok: false, stage: 'bridge-write-gate', reason: 'PATCH_VERSION_MISMATCH', mutation: 'NONE' });
});

test('GREEN: a write-fail (the underlying Bridge write() call itself refused/threw) lifts the SAME four fields, from the Object.assign({stage:"bridge-write"}, w) shape', () => {
  const raw = { ok: false, stage: 'bridge-write', reason: 'BRIDGE:chart-not-found', uncertain: true, mutation: 'UNKNOWN' };
  const lifted = driver.showMarkerLiftOf(chartFormatCommand, { ok: true, applied: [], showMarker: raw });
  assert.deepEqual(lifted, { ok: false, stage: 'bridge-write', reason: 'BRIDGE:chart-not-found', mutation: 'UNKNOWN' }, '`uncertain` is NOT one of the four named fields -- never a blanket pass-through');
});

test('GREEN: a command that never touched showMarker (result.showMarker is null) lifts nothing', () => {
  assert.equal(driver.showMarkerLiftOf(chartFormatCommand, { ok: true, applied: [] }), null);
});

test('RED CONTROL: the SAME raw showMarker shape on a DIFFERENT family/action (e.g. table/row) is NOT lifted -- the scoping is real, never a blanket pass-through of result.showMarker', () => {
  const raw = { ok: false, stage: 'bridge-write', reason: 'BRIDGE:chart-not-found', mutation: 'UNKNOWN' };
  assert.equal(driver.showMarkerLiftOf(otherCommand, { ok: true, applied: [], showMarker: raw }), null);
});

test('RED CONTROL: a non-object / malformed showMarker (defensive against a future shape change) lifts nothing rather than throwing', () => {
  for (const bad of [null, undefined, 'ok', 42, true, []]) {
    assert.doesNotThrow(() => driver.showMarkerLiftOf(chartFormatCommand, { ok: true, applied: [], showMarker: bad }));
    assert.equal(driver.showMarkerLiftOf(chartFormatCommand, { ok: true, applied: [], showMarker: bad }), null);
  }
});

test('RED CONTROL: a non-object / missing command.meta never throws', () => {
  assert.doesNotThrow(() => driver.showMarkerLiftOf(null, { showMarker: { ok: true } }));
  assert.equal(driver.showMarkerLiftOf(null, { showMarker: { ok: true } }), null);
  assert.equal(driver.showMarkerLiftOf({}, { showMarker: { ok: true } }), null);
});

test('END-TO-END: chart-format.cjs\'s own commandBody() source actually returns a top-level `showMarker` key -- the SAME raw shape showMarkerLiftOf expects, read from the REAL source, not assumed', () => {
  const src = commandBody({ anchorText: 'x', ordinal: 0, chartIndex: 0, calls: [{ fn: 'docx.chart.lineChart.showMarker.write/v1', bridge: true, show: true }], bridgeLineChartShowMarkerWrite: true });
  // the body is a DS-session script (uses Api.*), but its own static shape must carry the
  // literal 'showMarker:' key on every return path reachable after the bridge branch -- a plain
  // source-text check, the same discipline docx-gh450-u4-bridge-prelude-dedup.test.cjs's own
  // "read fresh, not a memory" test uses.
  assert.match(src, /return \{ ok: true, applied, showMarker: showMarkerResult, axisScale: axisScaleResult, barGap: barGapResult \};/, 'the final success return must carry the named showMarker field');
  assert.match(src, /showMarkerResult = w;/, 'the bridge branch must capture the RAW result, not just push a collapsed string');
});

test('RED CONTROL (pre-round shape, reconstructed only to prove the defect this round fixes): a commandBody that only pushed a collapsed ret string gives showMarkerLiftOf nothing to lift', () => {
  // the OLD shape: applied.push({ fn, via: 'bridge', ret: 'bridge:chart-not-found' }); return { ok: true, applied };
  // -- no top-level showMarker field at all, so even a correct showMarkerLiftOf has nothing to read.
  const oldShapeResult = { ok: true, applied: [{ fn: 'docx.chart.lineChart.showMarker.write/v1', via: 'bridge', ret: 'bridge:chart-not-found' }] };
  assert.equal(driver.showMarkerLiftOf(chartFormatCommand, oldShapeResult), null, 'the collapsed-string shape carries no stage/reason for a harness to read');
});
