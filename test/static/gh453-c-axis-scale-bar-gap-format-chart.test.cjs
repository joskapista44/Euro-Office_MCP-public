'use strict';

/**
 * GH #453 C U2 (offline): format_chart's value-axis scale (axes.val.min / max / majorUnit / minorUnit) and the clustered-column bar { gapWidth, overlap } -- plan (accept + the named refusals), storedMismatches (judged from the STORED
 * chart facts), requestGate (kind / stored axis / min-below-max against the stored bound), the runtime hard gates at classify() / resolve(), the SATISFIED hold, callsOf order + fields, lower()'s Bridge flags, the commandBody source, the
 * driver's lift. The Bridge handlers themselves are docx-gh453-c-axis-scale-bar-gap-bridge-16.test.cjs's.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const cf = require('../../src/adapters/docx/families/chart-format.cjs');
const { storedChartFacts } = require('../../src/adapters/docx/chart-stored-xml.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const W = require('../../src/server/docx-write-tools.cjs');

const ANCHOR = 'GH453C anchor';
const sel = { afterParagraph: ANCHOR };
const plan = step => cf.plan({ intent: 'format_chart', selector: sel, ...step }, 0);
const op = step => { const p = plan(step); assert.equal(p.ok, true, p.detail); return p.operation; };
const refused = (step, re) => { const p = plan(step); assert.equal(p.ok, false, JSON.stringify(step)); assert.match(p.detail, re, JSON.stringify(step)); };

/** the stored chart facts of a hand-built chart part: type 'bar' | 'line', optional scale pieces and gap/overlap */
function formatOf({ type = 'bar', min, max, majorUnit, minorUnit, gapWidth, overlap, noVal = false } = {}) {
  const level = type === 'line' ? '<c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/></c:ser><c:marker val="1"/></c:lineChart>'
    : `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/></c:ser>${gapWidth === undefined ? '' : `<c:gapWidth val="${gapWidth}"/>`}${overlap === undefined ? '' : `<c:overlap val="${overlap}"/>`}</c:barChart>`;
  const sc = `<c:scaling><c:orientation val="minMax"/>${max === undefined ? '' : `<c:max val="${max}"/>`}${min === undefined ? '' : `<c:min val="${min}"/>`}</c:scaling>`;
  const val = noVal ? '' : `<c:valAx><c:axId val="20"/>${sc}<c:delete val="0"/><c:axPos val="l"/>${majorUnit === undefined ? '' : `<c:majorUnit val="${majorUnit}"/>`}${minorUnit === undefined ? '' : `<c:minorUnit val="${minorUnit}"/>`}</c:valAx>`;
  return storedChartFacts(`<c:chartSpace><c:chart><c:plotArea>${level}<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/></c:catAx>${val}</c:plotArea></c:chart></c:chartSpace>`);
}

test('plan: accepted and normalised; preservationMode NONE (a Bridge-only, no-live-read field like markers)', () => {
  const o = op({ axes: { val: { min: 0.5, max: 20, majorUnit: 5, minorUnit: 1 } }, bar: { gapWidth: 80, overlap: -20 } });
  assert.deepEqual(o.axes.val, { min: 0.5, max: 20, majorUnit: 5, minorUnit: 1 }); assert.deepEqual(o.bar, { gapWidth: 80, overlap: -20 }); assert.equal(o.preservationMode, 'NONE');
  assert.equal(op({ bar: { overlap: 0 } }).bar.overlap, 0); assert.equal(op({ axes: { val: { minorUnit: 0.25 } } }).axes.val.minorUnit, 0.25);
  assert.equal(op({ title: 'T' }).preservationMode, 'PRIMITIVE_INTEGRAL', 'a request with no Bridge-only field keeps the full proof');
  assert.equal(op({ axes: { val: { title: 'Y', numFmt: '0' } } }).preservationMode, 'PRIMITIVE_INTEGRAL');
});

test('plan: NAMED refusals -- min >= max, non-positive units, non-finite / non-number / huge, the category-axis scale, the top-level scale keys, a malformed bar', () => {
  refused({ axes: { val: { min: 5, max: 5 } } }, /min-not-below-max/); refused({ axes: { val: { min: 6, max: 5 } } }, /min-not-below-max/);
  refused({ axes: { val: { majorUnit: 0 } } }, /greater than 0/); refused({ axes: { val: { minorUnit: -1 } } }, /greater than 0/);
  for (const bad of ['1', NaN, Infinity, null, true, 1e16]) refused({ axes: { val: { max: bad } } }, /finite number/);
  refused({ axes: { cat: { min: 1 } } }, /axis-scale-not-supported/); refused({ axes: { cat: { majorUnit: 1 } } }, /axis-scale-not-supported/);
  for (const k of ['gapWidth', 'overlap', 'min', 'max', 'majorUnit', 'minorUnit']) refused({ [k]: 1 }, /axis-scale-not-supported/);
  refused({ bar: {} }, /bar must be/); refused({ bar: { gapWidth: 1.5 } }, /gapWidth must be an integer 0\.\.500/); refused({ bar: { gapWidth: 501 } }, /0\.\.500/); refused({ bar: { gapWidth: -1 } }, /0\.\.500/);
  refused({ bar: { overlap: 101 } }, /-100\.\.100/); refused({ bar: { overlap: -101 } }, /-100\.\.100/); refused({ bar: { overlap: 0.5 } }, /integer/); refused({ bar: { x: 1 } }, /bar must be/); refused({ bar: 5 }, /bar must be/);
});

test('plan: storedChartMarkerHold is valid beside scale / bar (internal), refused on a non-Bridge-only step', () => {
  assert.equal(op({ bar: { gapWidth: 80 }, storedChartMarkerHold: true }).storedChartMarkerHolds, true);
  assert.equal(op({ axes: { val: { max: 9 } }, storedChartMarkerHold: true }).storedChartMarkerHolds, true);
  refused({ title: 'T', storedChartMarkerHold: true }, /storedChartMarkerHold is internal/);
});

test('storedMismatches: judged from the STORED facts -- match, miss, absent; numbers compare exactly', () => {
  const o = op({ axes: { val: { min: 0.5, max: 20, majorUnit: 5, minorUnit: 1 } }, bar: { gapWidth: 80, overlap: 20 } });
  const stored = formatOf({ min: '0.500000', max: '20.000000', majorUnit: '5.000000', minorUnit: '1.000000', gapWidth: 80, overlap: 20 });
  assert.deepEqual(cf.storedMismatches(o, stored), []);
  const none = cf.storedMismatches(o, formatOf({}));
  assert.deepEqual(none.map(m => m.part).sort(), ['axes.val.majorUnit', 'axes.val.max', 'axes.val.min', 'axes.val.minorUnit', 'bar.gapWidth', 'bar.overlap']);
  const off = cf.storedMismatches(o, formatOf({ min: 0.5, max: 21, majorUnit: 5, minorUnit: 1, gapWidth: 81, overlap: 20 }));
  assert.deepEqual(off.map(m => m.part).sort(), ['axes.val.max', 'bar.gapWidth']); assert.equal(off.find(m => m.part === 'axes.val.max').have, 21);
  assert.deepEqual(cf.storedMismatches(op({ bar: { overlap: 0 } }), formatOf({ overlap: 0 })), [], 'a stored 0 matches a requested 0');
  assert.equal(cf.storedMismatches(op({ bar: { overlap: 0 } }), formatOf({})).length, 1, 'an ABSENT stored overlap is a miss, not a 0');
  assert.equal(cf.storedMismatches(op({ axes: { val: { max: 3 } } }), formatOf({ noVal: true })).length, 1, 'no stored value axis -> a miss');
});

test('requestGate: bar needs a column chart; the value axis must be stored; min / max stay ordered against the OTHER stored bound', () => {
  const colFmt = formatOf({ type: 'bar', min: 0, max: 10 }); const lineFmt = formatOf({ type: 'line' });
  assert.equal(cf.requestGate(op({ bar: { gapWidth: 5 } }), colFmt, 'bar').ok, true);
  assert.equal(cf.requestGate(op({ bar: { gapWidth: 5 } }), lineFmt, 'line').reason, 'chart-format-bar-gap-needs-a-column-chart');
  assert.equal(cf.requestGate(op({ bar: { gapWidth: 5 } }), formatOf({ type: 'bar' }), 'scatter').ok, false, 'scatter is refused before (marker-only kind)');
  assert.equal(cf.requestGate(op({ axes: { val: { max: 3 } } }), formatOf({ type: 'bar', noVal: true }), 'bar').reason, 'chart-format-value-axis-not-stored');
  assert.equal(cf.requestGate(op({ axes: { val: { min: 10 } } }), colFmt, 'bar').ok, false, 'min == stored max');
  assert.match(cf.requestGate(op({ axes: { val: { min: 11 } } }), colFmt, 'bar').reason, /^chart-format-axis-min-not-below-max:min=11:max=10$/);
  assert.match(cf.requestGate(op({ axes: { val: { max: 0 } } }), colFmt, 'bar').reason, /min-not-below-max/);
  assert.equal(cf.requestGate(op({ axes: { val: { min: 9 } } }), colFmt, 'bar').ok, true); assert.equal(cf.requestGate(op({ axes: { val: { min: 1, max: 2 } } }), colFmt, 'line').ok, true);
  assert.equal(cf.requestGate(op({ axes: { val: { majorUnit: 2 } } }), lineFmt, 'line').ok, true, 'units need only the stored axis');
  const scatter = cf.requestGate(op({ bar: { gapWidth: 5 } }), formatOf({ type: 'bar' }), 'scatter'); assert.equal(scatter.reason, 'chart-format-scatter-only-marker-measured');
});

test('runtime hard gates: classify() and resolve() refuse a scale / bar request on a runtime that does not prove the Bridge write (before any state read)', () => {
  const noGate = { internalGate: {} };
  assert.deepEqual(cf.classify(noGate, op({ axes: { val: { max: 9 } } }), {}), { state: 'FAIL_CLOSED', evidence: { reason: cf.AXISSCALE_GATE_REASON } });
  assert.deepEqual(cf.classify(noGate, op({ bar: { gapWidth: 9 } }), {}), { state: 'FAIL_CLOSED', evidence: { reason: cf.BARGAP_GATE_REASON } });
  assert.equal(cf.AXISSCALE_GATE_REASON, 'chart-axis-scale-write-runtime-not-proven'); assert.equal(cf.BARGAP_GATE_REASON, 'chart-bar-gap-write-runtime-not-proven');
  assert.equal(cf.resolve(noGate, sel, { operation: op({ axes: { val: { max: 9 } } }) }).ambiguity, 'CHART_AXIS_SCALE_WRITE_RUNTIME_NOT_PROVEN');
  assert.equal(cf.resolve(noGate, sel, { operation: op({ bar: { overlap: 9 } }) }).ambiguity, 'CHART_BAR_GAP_WRITE_RUNTIME_NOT_PROVEN');
  const onlyScale = { internalGate: { chartAxisScaleWriteBridge: true } };
  assert.equal(cf.classify(onlyScale, op({ bar: { gapWidth: 9 } }), {}).evidence.reason, cf.BARGAP_GATE_REASON, 'each write has its OWN gate');
  assert.notEqual((cf.classify(onlyScale, op({ axes: { val: { max: 9 } } }), {}).evidence || {}).reason, cf.AXISSCALE_GATE_REASON, 'a proven gate passes through to the state read');
});

test('SATISFIED hold: a stored-before scale / bar-only retry is SATISFIED without ANY runtime proof (a true no-op); a mixed step is not granted it', () => {
  const noGate = { internalGate: {} };
  assert.equal(cf.classify(noGate, op({ axes: { val: { max: 9 } }, storedChartMarkerHold: true }), {}).state, 'SATISFIED');
  assert.equal(cf.classify(noGate, op({ bar: { gapWidth: 9 }, storedChartMarkerHold: true }), {}).state, 'SATISFIED');
  assert.equal(cf.classify(noGate, op({ axes: { val: { max: 9 } }, bar: { gapWidth: 9 }, storedChartMarkerHold: true }), {}).state, 'SATISFIED');
  const forced = { ...op({ axes: { val: { max: 9, title: 'T' } } }), storedChartMarkerHolds: true };
  assert.notEqual(cf.classify(noGate, forced, {}).state, 'SATISFIED', 'a title alongside the scale never inherits the hold');
  const forcedNumFmt = { ...op({ axes: { val: { max: 9, numFmt: '0' } } }), storedChartMarkerHolds: true };
  assert.notEqual(cf.classify(noGate, forcedNumFmt, {}).state, 'SATISFIED');
});

test('callsOf: the two Bridge calls carry ONLY the requested fields, scale then bar, before the series calls', () => {
  const calls = cf.callsOf(op({ series: [{ index: 0, fill: 'ff0000' }], axes: { val: { max: 9, majorUnit: 3 } }, bar: { overlap: 5 }, markers: { show: true } }));
  const fns = calls.map(c => c.fn);
  assert.deepEqual(fns.slice(0, 4), ['docx.chart.lineChart.showMarker.write/v1', 'docx.chart.axisScale.write/v1', 'docx.chart.barGap.write/v1', 'SetSeriesFill']);
  assert.deepEqual(calls[1], { fn: 'docx.chart.axisScale.write/v1', bridge: true, fields: { max: 9, majorUnit: 3 } });
  assert.deepEqual(calls[2], { fn: 'docx.chart.barGap.write/v1', bridge: true, fields: { overlap: 5 } });
  assert.deepEqual(cf.callsOf(op({ axes: { val: { title: 'Y' } } })).map(c => c.fn), ['SetVerAxisTitle'], 'no scale field -> no Bridge call');
});

test('lower(): the Bridge flags are set per call type and absent otherwise; the body source calls each client with chartIndex (+ axis val) and captures the RAW result', () => {
  const t = { kind: 'chart_format', anchorText: ANCHOR, ordinal: 1, chartIndex: 2, pointCounts: {} };
  const both = cf.lower(op({ axes: { val: { max: 9 } }, bar: { gapWidth: 9 } }), t);
  assert.equal(both.meta.bridgeChartAxisScaleWrite, true); assert.equal(both.meta.bridgeChartBarGapWrite, true); assert.equal(both.meta.bridgeLineChartShowMarkerWrite, undefined);
  const scaleOnly = cf.lower(op({ axes: { val: { max: 9 } } }), t); assert.equal(scaleOnly.meta.bridgeChartAxisScaleWrite, true); assert.equal(scaleOnly.meta.bridgeChartBarGapWrite, undefined);
  const plain = cf.lower(op({ title: 'T' }), t); assert.equal(plain.meta.bridgeChartAxisScaleWrite, undefined); assert.equal(plain.meta.bridgeChartBarGapWrite, undefined);
  assert.match(both.body, /__eoGh453CChartAxisScaleWrite\(Object\.assign\(\{ chartIndex: m\.chartIndex, axis: 'val' \}, c\.fields\)\)/);
  assert.match(both.body, /__eoGh453CChartBarGapWrite\(Object\.assign\(\{ chartIndex: m\.chartIndex \}, c\.fields\)\)/);
  assert.match(both.body, /axisScaleResult = w;/); assert.match(both.body, /barGapResult = w;/);
  assert.match(both.body, /return \{ ok: true, applied, showMarker: showMarkerResult, axisScale: axisScaleResult, barGap: barGapResult \};/);
});

test('driver: the gate keys are /16 only; the pre-dispatch refusals are named; the preludes define the helpers and are absent from other commands; the lift re-shapes both results', () => {
  const RI = require('../../src/core/runtime-identity.cjs');
  const r16 = RI.DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_IDS[0]; assert.match(r16, /\/16$/);
  assert.deepEqual(RI.DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_IDS, RI.DOCX_GH453_C_BARGAP_WRITE_RUNTIME_IDS);
  for (const key of ['chartAxisScaleWriteBridge', 'chartBarGapWriteBridge']) {
    assert.equal(driver.internalGateOf(r16)[key], true); assert.equal(driver.internalGateOf(r16.replace(/\/16$/, '/15'))[key], false, 'NEG: /15 does not carry them'); assert.equal(driver.internalGateOf(null)[key], false);
  }
  const r15 = r16.replace(/\/16$/, '/15');
  assert.equal(driver.internalWriteRefusal({ meta: { bridgeChartAxisScaleWrite: true } }, r15).outcome, 'gh453-c-chart-axisscale-write-runtime-not-proven');
  assert.equal(driver.internalWriteRefusal({ meta: { bridgeChartBarGapWrite: true } }, r15).outcome, 'gh453-c-chart-bargap-write-runtime-not-proven');
  assert.equal(driver.internalWriteRefusal({ meta: { bridgeChartAxisScaleWrite: true } }, r16), null);
  assert.match(driver.gh453CChartAxisScaleWriteClientOnly(), /const __eoGh453CChartAxisScaleWrite = /); assert.match(driver.gh453CChartBarGapWriteClientOnly(), /const __eoGh453CChartBarGapWrite = /);
  const cmd = { meta: { family: 'chart-format', action: 'format_chart' } };
  assert.deepEqual(driver.chartScaleGapLiftOf(cmd, { axisScale: { ok: false, stage: 'bridge-write', reason: 'BRIDGE:min-not-below-max', mutation: 'NONE', secret: 'x' }, barGap: { ok: true } }),
    { axisScale: { ok: false, stage: 'bridge-write', reason: 'BRIDGE:min-not-below-max', mutation: 'NONE' }, barGap: { ok: true } });
  assert.deepEqual(driver.chartScaleGapLiftOf({ meta: { family: 'other', action: 'x' } }, { axisScale: { ok: true } }), {}); assert.deepEqual(driver.chartScaleGapLiftOf(cmd, { axisScale: [1] }), {}); assert.deepEqual(driver.chartScaleGapLiftOf(cmd, null), {});
});

test('the tool: the registered schema accepts axes.val scale numbers and bar; a bad shape is refused at this layer; the category-axis scale keeps its NAMED refusal', () => {
  const v = step => W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'format_chart', selector: sel, ...step }] } });
  for (const ok of [{ axes: { val: { min: 0, max: 10, majorUnit: 2, minorUnit: 1 } } }, { bar: { gapWidth: 50, overlap: -10 } }]) { const r = v(ok); assert.equal(r.ok, true, JSON.stringify({ ok, r })); }
  for (const bad of [{ axes: { val: { majorUnit: 0 } } }, { axes: { val: { max: 'x' } } }, { bar: { gapWidth: 501 } }, { bar: { overlap: 1.5 } }, { bar: { zzz: 1 } }]) assert.equal(v(bad).ok, false, JSON.stringify(bad));
  const cat = v({ axes: { cat: { max: 3 } } }); assert.equal(cat.ok, false); assert.match(cat.reason, /axis-scale-not-supported/);
  assert.match(W.DOCX_STEP_SCHEMAS.format_chart.description, /word \/16 Bridge/);
});
