'use strict';

/**
 * Bridge /16, capabilities docx.chart.axisScale.write/v1 + docx.chart.barGap.write/v1 (GH #453 C U2) -- the REAL built block
 * (rev16-candidate/bridge-block.js, derived from the pinned rev15-candidate /15 block by build-rev16.py) run in a fake-engine vm.
 * Offline gate only: the argument validation, the type gate by the MEASURED chart-type element constructor name (CBarChart | CLineChart),
 * the value-axis discovery by constructor name (identity-deduplicated), the call order and the setters actually called, the history
 * point and its ORDER before the first setter, every named refusal and that each pre-write refusal wrote NOTHING, the in-session
 * readback, and the build's determinism and pin. Whether the REAL engine behaves this way is the LIVE harness's own question -- the
 * #453 C technique probe (prod DS, 10/10 STORED) is the measured basis of the names used here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V15 = path.join(DIR, 'rev15-candidate/bridge-block.js');
const V16 = path.join(DIR, 'rev16-candidate/bridge-block.js');
const SCALE = 'docx.chart.axisScale.write/v1';
const GAP = 'docx.chart.barGap.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

// ---- the fake engine: constructor names are the MEASURED ones (CBarChart / CLineChart / CValAx / CScaling / CCatAx) ----
class CScaling { constructor(ev, o = {}) { this.min = null; this.max = null; this.ev = ev; this.o = o; } setMin(v) { this.ev.push('setMin'); if (this.o.throwOn === 'setMin') throw new Error('boom'); this.min = this.o.noop ? this.min : v; } setMax(v) { this.ev.push('setMax'); this.max = v; } }
class CValAx { constructor(ev, o = {}) { this.scaling = new CScaling(ev, o); this.majorUnit = null; this.minorUnit = null; this.ev = ev; } setMajorUnit(v) { this.ev.push('setMajorUnit'); this.majorUnit = v; } setMinorUnit(v) { this.ev.push('setMinorUnit'); this.minorUnit = v; } }
class CCatAx { constructor() { this.x = 1; } }
class CBarChart { constructor(ev, o = {}) { this.gapWidth = 219; this.overlap = -26; this.gapDepth = null; this.ev = ev; this.o = o; } setGapWidth(v) { this.ev.push('setGapWidth'); if (this.o.noop) return; this.gapWidth = v; } setOverlap(v) { this.ev.push('setOverlap'); this.overlap = v; } setGapDepth(v) { this.ev.push('setGapDepth'); this.gapDepth = v; } }
class CLineChart { constructor(ev) { this.marker = false; this.ev = ev; } setMarker(v) { this.ev.push('setMarker'); this.marker = v; } }
class CPieChart {}

function engineOf({ type = 'bar', o = {}, axes, noHistory = false, historyThrows = false, noRaw = false, charts } = {}) {
  const ev = [];
  const typeEl = type === 'bar' ? new CBarChart(ev, o) : type === 'line' ? new CLineChart(ev) : new CPieChart();
  const valAx = new CValAx(ev, o);
  const plotArea = { charts: [typeEl], axId: axes ? axes(valAx) : [new CCatAx(), valAx], valAx, catAx: new CCatAx() };
  const raw = { chart: { plotArea } };
  const logicDoc = noHistory ? undefined : { Create_NewHistoryPoint: () => { ev.push('history'); if (historyThrows) throw new Error('hp'); } };
  const list = charts || [{ private_GetImpl: () => (noRaw ? null : raw), Chart: noRaw ? null : raw }];
  const doc = { GetAllCharts: () => list, Document: logicDoc };
  return { Api: { GetDocument: () => doc }, ev, typeEl, valAx, plotArea };
}
function bridgeOf(apiObj, file = V16) { const src = fs.readFileSync(file, 'utf8'); new vm.Script('(function(Api){' + src + '})').runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); }
const write = (eng, id, args) => JSON.parse(JSON.stringify(bridgeOf(eng.Api).write(id, args)));
const scale = (eng, args) => write(eng, SCALE, { chartIndex: 0, axis: 'val', ...args });
const gap = (eng, args) => write(eng, GAP, { chartIndex: 0, ...args });

test('build: deterministic, pinned /15 input, /16 patchVersion, exactly two new WRITE capabilities on top of /15, the rev15-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev16-candidate/build-rev16.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V16));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev16-candidate/build-rev16.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V16)), after1);
  assert.equal(sha(fs.readFileSync(V15)), JSON.parse(out1).v15_block_sha, 'the rev15-candidate block is untouched');
  const m = bridgeOf({}).manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/16');
  for (const id of [SCALE, GAP]) { const c = m.capabilities.filter(x => x.id === id); assert.equal(c.length, 1, id); assert.equal(c[0].kind, 'WRITE'); assert.equal(c[0].mutation, 'TARGETED'); }
  const old = bridgeOf({}, V15).manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 2);
});

test('axisScale GREEN: all four fields on a column AND a line chart -> the measured setters in a fixed order, the receipt echoes the request', () => {
  for (const type of ['bar', 'line']) {
    const eng = engineOf({ type });
    const r = scale(eng, { min: 0.5, max: 20, majorUnit: 5, minorUnit: 1 });
    assert.equal(r.ok, true, JSON.stringify({ type, r }));
    assert.deepEqual(r.value, { applied: ['min', 'max', 'majorUnit', 'minorUnit'], min: 0.5, max: 20, majorUnit: 5, minorUnit: 1 });
    assert.deepEqual(eng.ev, ['history', 'setMin', 'setMax', 'setMajorUnit', 'setMinorUnit'], 'the history point opens BEFORE the first setter; only the four measured setters');
    assert.equal(eng.valAx.scaling.min, 0.5); assert.equal(eng.valAx.minorUnit, 1);
  }
});

test('axisScale: a SUBSET calls only that subset (min alone never calls setMax / setMinorUnit)', () => {
  const eng = engineOf(); assert.equal(scale(eng, { majorUnit: 10 }).ok, true);
  assert.deepEqual(eng.ev, ['history', 'setMajorUnit']);
  const eng2 = engineOf(); assert.equal(scale(eng2, { max: 7 }).ok, true); assert.deepEqual(eng2.ev, ['history', 'setMax']);
});

test('axisScale: the value axis is found by CONSTRUCTOR NAME among a category axis, identity-deduplicated; none -> value-axis-not-found; two distinct -> value-axis-ambiguous', () => {
  const only = engineOf(); assert.equal(scale(only, { min: 1 }).ok, true);
  const none = engineOf({ axes: () => [new CCatAx()] }); none.plotArea.valAx = undefined; none.plotArea.catAx = new CCatAx();
  const r0 = scale(none, { min: 1 }); assert.equal(r0.reason, 'value-axis-not-found'); assert.deepEqual(none.ev, []);
  const two = engineOf({ axes: v => [v, new CValAx([])] }); const r2 = scale(two, { min: 1 });
  assert.equal(r2.reason, 'value-axis-ambiguous'); assert.deepEqual(two.ev, []);
});

test('axisScale type gate: only CBarChart / CLineChart; anything else -> not-a-bar-or-line-chart naming the observed constructor, nothing written', () => {
  const eng = engineOf({ type: 'pie' }); const r = scale(eng, { min: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'not-a-bar-or-line-chart'); assert.equal(r.typeElCtor, 'CPieChart'); assert.deepEqual(eng.ev, []);
});

test('axisScale bad-args: shape, axis, no field, non-finite / non-number, units <= 0, min >= max (together), range cap', () => {
  const cases = [
    null, 'x', [], {}, { chartIndex: 0 }, { chartIndex: 0, axis: 'val' }, { chartIndex: -1, axis: 'val', min: 1 }, { chartIndex: 1.5, axis: 'val', min: 1 }, { chartIndex: '0', axis: 'val', min: 1 },
    { chartIndex: 0, axis: 'cat', min: 1 }, { chartIndex: 0, axis: 'val', min: '1' }, { chartIndex: 0, axis: 'val', min: NaN }, { chartIndex: 0, axis: 'val', max: Infinity },
    { chartIndex: 0, axis: 'val', majorUnit: 0 }, { chartIndex: 0, axis: 'val', majorUnit: -1 }, { chartIndex: 0, axis: 'val', minorUnit: 0 }, { chartIndex: 0, axis: 'val', min: 1e16 },
  ];
  for (const a of cases) { const eng = engineOf(); const r = write(eng, SCALE, a); assert.equal(r.ok, false, JSON.stringify(a)); assert.equal(r.reason, 'bad-args', JSON.stringify(a)); assert.deepEqual(eng.ev, [], JSON.stringify(a)); }
  for (const [lo, hi] of [[5, 5], [6, 5]]) { const eng = engineOf(); const r = scale(eng, { min: lo, max: hi }); assert.equal(r.reason, 'min-not-below-max'); assert.deepEqual(eng.ev, []); }
});

test('axisScale: min against the axis CURRENT max (and max against the current min) is refused before any write', () => {
  const eng = engineOf(); eng.valAx.scaling.max = 10;
  assert.equal(scale(eng, { min: 10 }).reason, 'min-not-below-max'); assert.equal(scale(eng, { min: 11 }).reason, 'min-not-below-max'); assert.deepEqual(eng.ev, []);
  assert.equal(scale(eng, { min: 9 }).ok, true);
  const eng2 = engineOf(); eng2.valAx.scaling.min = 3; assert.equal(scale(eng2, { max: 3 }).reason, 'min-not-below-max'); assert.deepEqual(eng2.ev, []);
  const eng3 = engineOf(); eng3.valAx.scaling.max = null; assert.equal(scale(eng3, { min: 99 }).ok, true, 'a null current bound never blocks');
});

test('axisScale unsupported-property, chart-not-found, document-unavailable, internal-missing (no raw | missing setter | missing scaling), history refusals -- each BEFORE any write', () => {
  assert.equal(write(engineOf(), SCALE, { chartIndex: 0, axis: 'val', min: 1, title: 'x' }).reason, 'unsupported-property');
  assert.equal(scale(engineOf({ charts: [] }), { min: 1 }).reason, 'chart-not-found');
  assert.equal(scale({ Api: { GetDocument: () => { throw new Error('x'); } }, ev: [] , ...{}}, { min: 1 }).reason, 'document-unavailable');
  assert.equal(scale(engineOf({ noRaw: true }), { min: 1 }).reason, 'internal-missing');
  const noSet = engineOf(); delete CValAx.prototype.setMajorUnit; const r = scale(noSet, { majorUnit: 5 }); CValAx.prototype.setMajorUnit = function (v) { this.ev.push('setMajorUnit'); this.majorUnit = v; };
  assert.equal(r.reason, 'internal-missing'); assert.deepEqual(noSet.ev, []);
  const noScaling = engineOf(); noScaling.valAx.scaling = null; assert.equal(scale(noScaling, { min: 1 }).reason, 'internal-missing');
  const noScalingOk = engineOf(); noScalingOk.valAx.scaling = null; assert.equal(scale(noScalingOk, { majorUnit: 2 }).ok, true, 'units do not need the scaling child');
  const nh = engineOf({ noHistory: true }); const rn = scale(nh, { min: 1 }); assert.equal(rn.reason, 'history-point-unavailable'); assert.deepEqual(nh.ev, []);
  const th = engineOf({ historyThrows: true }); const rt = scale(th, { min: 1 }); assert.equal(rt.reason, 'history-point-threw'); assert.deepEqual(th.ev, ['history'], 'the history point was attempted, no setter ran');
});

test('axisScale write-threw (after the history point) names the fields already applied; a no-op setter -> readback-mismatch', () => {
  const eng = engineOf({ o: { throwOn: 'setMin' } }); const r = scale(eng, { min: 1, max: 9 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw'); assert.deepEqual(r.applied, []);
  const eng2 = engineOf({ o: { noop: true } }); const r2 = scale(eng2, { min: 1 });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'readback-mismatch');
});

test('barGap GREEN: gapWidth + overlap -> setGapWidth then setOverlap ONLY (never setGapDepth), history point first, receipt echoes', () => {
  const eng = engineOf(); const r = gap(eng, { gapWidth: 80, overlap: 20 });
  assert.equal(r.ok, true, JSON.stringify(r)); assert.deepEqual(r.value, { applied: ['gapWidth', 'overlap'], gapWidth: 80, overlap: 20 });
  assert.deepEqual(eng.ev, ['history', 'setGapWidth', 'setOverlap']); assert.equal(eng.typeEl.gapDepth, null, 'setGapDepth is never called');
  const e2 = engineOf(); assert.equal(gap(e2, { overlap: -100 }).ok, true); assert.deepEqual(e2.ev, ['history', 'setOverlap']);
  const e3 = engineOf(); assert.equal(gap(e3, { gapWidth: 0 }).ok, true); assert.equal(gap(engineOf(), { gapWidth: 500, overlap: 100 }).ok, true);
});

test('barGap type gate: a LINE chart (CLineChart) and any other element is refused, naming the constructor; nothing written', () => {
  for (const [type, ctor] of [['line', 'CLineChart'], ['pie', 'CPieChart']]) {
    const eng = engineOf({ type }); const r = gap(eng, { gapWidth: 80 });
    assert.equal(r.ok, false); assert.equal(r.reason, 'not-a-bar-chart'); assert.equal(r.typeElCtor, ctor); assert.deepEqual(eng.ev, []);
  }
});

test('barGap bad-args: no field, non-integer, out of range, wrong type, bad chartIndex', () => {
  const cases = [{}, { chartIndex: 0 }, { chartIndex: 0, gapWidth: 80.5 }, { chartIndex: 0, gapWidth: -1 }, { chartIndex: 0, gapWidth: 501 }, { chartIndex: 0, overlap: 101 }, { chartIndex: 0, overlap: -101 }, { chartIndex: 0, overlap: 1.5 },
    { chartIndex: 0, gapWidth: '80' }, { chartIndex: 0, gapWidth: NaN }, { chartIndex: -1, gapWidth: 80 }, { chartIndex: 0.5, gapWidth: 80 }, null];
  for (const a of cases) { const eng = engineOf(); const r = write(eng, GAP, a); assert.equal(r.ok, false, JSON.stringify(a)); assert.equal(r.reason, 'bad-args', JSON.stringify(a)); assert.deepEqual(eng.ev, []); }
  assert.equal(write(engineOf(), GAP, { chartIndex: 0, gapWidth: 80, axis: 'val' }).reason, 'unsupported-property');
});

test('barGap named refusals and the write-threw / readback paths', () => {
  assert.equal(gap(engineOf({ charts: [] }), { gapWidth: 80 }).reason, 'chart-not-found');
  assert.equal(gap(engineOf({ noRaw: true }), { gapWidth: 80 }).reason, 'internal-missing');
  const nh = engineOf({ noHistory: true }); assert.equal(gap(nh, { gapWidth: 80 }).reason, 'history-point-unavailable'); assert.deepEqual(nh.ev, []);
  assert.equal(gap(engineOf({ historyThrows: true }), { gapWidth: 80 }).reason, 'history-point-threw');
  const noop = engineOf({ o: { noop: true } }); assert.equal(gap(noop, { gapWidth: 80 }).reason, 'readback-mismatch');
  const noSet = engineOf(); noSet.typeEl.setOverlap = undefined; const r = gap(noSet, { overlap: 5 }); assert.equal(r.reason, 'internal-missing'); assert.deepEqual(noSet.ev, []);
});

test('the two capabilities are WRITE-only: read() refuses them, and the block never mentions setGapDepth as a call', () => {
  const eng = engineOf(); const b = bridgeOf(eng.Api);
  for (const id of [SCALE, GAP]) { const r = JSON.parse(JSON.stringify(b.read(id, { chartIndex: 0 }))); assert.equal(r.ok, false); }
  assert.equal((fs.readFileSync(V16, 'utf8').match(/\.setGapDepth\(/g) || []).length, 0);
});
