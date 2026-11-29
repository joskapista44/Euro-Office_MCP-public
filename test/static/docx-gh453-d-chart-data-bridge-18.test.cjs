'use strict';

/**
 * Bridge /18, capability docx.chart.data.write/v1 (GH #453 D U2) -- the REAL built block (rev18-candidate/bridge-block.js, derived from the pinned rev17-candidate /17 block by build-rev18.py) run in a fake-engine vm.
 * Offline gate only: the argument validation, the type gate by the MEASURED chart-type element constructor name, the LENGTH gate (refuse, never resize) read from the chart's own ToJSON caches, the call ORDER (history point,
 * then the public setters, then ONE getXLSXFromCache / setXLSX pair), every named refusal and that each pre-write refusal wrote NOTHING, the post-write failures, the in-session readback and the build's determinism and pin.
 * Whether the REAL engine behaves this way is the LIVE harness's own question -- the #453 D technique probe (prod DS, P4 route (c), 6/6 STORED_CONSISTENT) is the measured basis of the names used here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V17 = path.join(DIR, 'rev17-candidate/bridge-block.js');
const V18 = path.join(DIR, 'rev18-candidate/bridge-block.js');
const ID = 'docx.chart.data.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

class CBarChart {} class CLineChart {} class CPieChart {}
/** a chart with `series` [{ name, values }] and `cats`: ToJSON() reports the CACHES in the engine's own shape (ser[i].tx / cat / val with ptCount + pt), the public setters mutate them, the chart-space records the pair */
function engineOf({ type = 'bar', series = [{ name: 's0', values: [1, 2, 3] }, { name: 's1', values: [4, 5, 6] }], cats = ['c1', 'c2', 'c3'], o = {}, noHistory = false, charts } = {}) {
  const ev = []; const state = { series: series.map(s => ({ name: s.name, values: s.values.slice() })), cats: cats.slice() };
  const typeEl = type === 'bar' ? new CBarChart() : type === 'line' ? new CLineChart() : new CPieChart();
  const pts = a => a.map((v, i) => ({ idx: i, v }));
  const toJSON = () => JSON.stringify({ graphic: { chart: { plotArea: { charts: [{ ser: state.series.map(s => ({
    tx: { strRef: { strCache: { ptCount: 1, pt: pts([s.name]) } } },
    cat: o.noCat ? {} : { strRef: { strCache: { ptCount: state.cats.length, pt: pts(state.cats) } } },
    val: { numRef: { numCache: { ptCount: s.values.length, pt: pts(s.values) } } } })) }] } } } });
  const chartRaw = { chart: { plotArea: { charts: [typeEl] } },
    getXLSXFromCache() { ev.push('getXLSXFromCache'); if (o.buildThrows) throw new Error('boom'); return o.buildNull ? null : { bin: JSON.stringify(state) }; },
    setXLSX(x) { ev.push(['setXLSX', x && x.bin]); if (o.setThrows) throw new Error('boom2'); } };
  if (o.badArity) chartRaw.setXLSX = function (a, b) { ev.push('setXLSX2'); };
  if (o.noBuild) delete chartRaw.getXLSXFromCache;
  const apiChart = { private_GetImpl: () => chartRaw, ToJSON: toJSON,
    SetSeriaValues(v, i) { ev.push(['SetSeriaValues', i, v.slice()]); if (o.valuesThrow) throw new Error('v'); if (!o.valuesNoop) state.series[i].values = v.slice(); },
    SetSeriaName(n, i) { ev.push(['SetSeriaName', i, n]); state.series[i].name = n; },
    SetCategoryName(n, k) { ev.push(['SetCategoryName', k, n]); if (!o.catNoop) state.cats[k] = n; } };
  if (o.noValuesSetter) delete apiChart.SetSeriaValues;
  const logicDoc = noHistory ? undefined : { Create_NewHistoryPoint: () => { ev.push('history'); } };
  const list = charts || [apiChart];
  const doc = { GetAllCharts: () => list, Document: logicDoc };
  return { Api: { GetDocument: () => doc }, ev, state, chartRaw };
}
function bridgeOf(apiObj, file = V18) { const src = fs.readFileSync(file, 'utf8'); new vm.Script('(function(Api){' + src + '})').runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); }
const write = (eng, args) => JSON.parse(JSON.stringify(bridgeOf(eng.Api).write(ID, args)));
const w = (eng, args) => write(eng, { chartIndex: 0, ...args });
const names = ev => ev.map(e => (Array.isArray(e) ? e[0] : e));

test('build: deterministic, pinned /17 input, /18 patchVersion, exactly one new WRITE capability on top of /17, the rev17-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev18-candidate/build-rev18.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V18));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev18-candidate/build-rev18.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V18)), after1);
  assert.equal(sha(fs.readFileSync(V17)), JSON.parse(out1).v17_block_sha, 'the rev17-candidate block is untouched');
  const m = bridgeOf({}).manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/18');
  const c = m.capabilities.filter(x => x.id === ID); assert.equal(c.length, 1); assert.equal(c[0].kind, 'WRITE'); assert.equal(c[0].mutation, 'TARGETED');
  const old = bridgeOf({}, V17).manifest().capabilities.map(x => x.id);
  for (const id of old) assert.ok(m.capabilities.some(x => x.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 1);
});

test('GREEN: values + name + categories on a column AND a line chart -> history point, the public setters (series ascending, values then name, then each category), then ONE getXLSXFromCache / setXLSX pair; receipt names what was applied', () => {
  for (const type of ['bar', 'line']) {
    const eng = engineOf({ type });
    const r = w(eng, { series: [{ index: 1, name: 'B', values: [7, 8, 9] }, { index: 0, values: [10, 20, 30] }], categories: ['x', 'y', 'z'] });
    assert.equal(r.ok, true, JSON.stringify({ type, r }));
    assert.deepEqual(r.value, { applied: ['values:0', 'values:1', 'name:1', 'categories'], workbook: 'rebuilt-from-cache' });
    assert.deepEqual(names(eng.ev), ['history', 'SetSeriaValues', 'SetSeriaValues', 'SetSeriaName', 'SetCategoryName', 'SetCategoryName', 'SetCategoryName', 'getXLSXFromCache', 'setXLSX']);
    assert.deepEqual(eng.ev[1], ['SetSeriaValues', 0, [10, 20, 30]]); assert.deepEqual(eng.ev[2], ['SetSeriaValues', 1, [7, 8, 9]]);
    assert.deepEqual(eng.state.cats, ['x', 'y', 'z']); assert.equal(eng.state.series[1].name, 'B');
    assert.equal(JSON.parse(eng.ev[eng.ev.length - 1][1]).cats[0], 'x', 'the workbook is rebuilt AFTER every setter ran (the pair sees the NEW cache)');
  }
});

test('a SUBSET calls only that subset (name alone never touches values or categories); exactly ONE build pair either way', () => {
  const e1 = engineOf(); assert.equal(w(e1, { series: [{ index: 0, name: 'N' }] }).ok, true); assert.deepEqual(names(e1.ev), ['history', 'SetSeriaName', 'getXLSXFromCache', 'setXLSX']);
  const e2 = engineOf(); assert.equal(w(e2, { categories: ['a', 'b', 'c'] }).ok, true); assert.deepEqual(names(e2.ev), ['history', 'SetCategoryName', 'SetCategoryName', 'SetCategoryName', 'getXLSXFromCache', 'setXLSX']);
  const e3 = engineOf(); assert.equal(w(e3, { series: [{ index: 0, values: [9, 9, 9] }, { index: 1, values: [8, 8, 8] }] }).ok, true); assert.equal(names(e3.ev).filter(x => x === 'setXLSX').length, 1);
});

test('LENGTH gate: a longer / shorter values array, a wrong categories length, an absent series -> named refusals, NOTHING written (refuse, never resize)', () => {
  const cases = [[{ series: [{ index: 0, values: [1, 2] }] }, 'length-mismatch'], [{ series: [{ index: 0, values: [1, 2, 3, 4] }] }, 'length-mismatch'], [{ categories: ['a', 'b'] }, 'length-mismatch'], [{ categories: ['a', 'b', 'c', 'd'] }, 'length-mismatch'], [{ series: [{ index: 2, values: [1, 2, 3] }] }, 'series-not-found'], [{ series: [{ index: 5, name: 'x' }] }, 'series-not-found']];
  for (const [a, reason] of cases) { const eng = engineOf(); const r = w(eng, a); assert.equal(r.ok, false, JSON.stringify(a)); assert.equal(r.reason, reason, JSON.stringify(a)); assert.deepEqual(eng.ev, [], JSON.stringify(a)); }
  const ok = engineOf({ series: [{ name: 'a', values: [1, 2] }] , cats: ['p', 'q'] }); assert.equal(w(ok, { series: [{ index: 0, values: [5, 6] }], categories: ['m', 'n'] }).ok, true, 'a 2-point chart takes a 2-point request');
});

test('categories-ambiguous: series that disagree on the category count are refused before any write; a chart with no readable category cache -> length-mismatch (never a guess)', () => {
  const eng = engineOf(); const orig = eng.Api.GetDocument().GetAllCharts()[0].ToJSON;
  eng.Api.GetDocument().GetAllCharts()[0].ToJSON = () => { const j = JSON.parse(orig()); j.graphic.chart.plotArea.charts[0].ser[1].cat.strRef.strCache.ptCount = 2; return JSON.stringify(j); };
  const r = w(eng, { categories: ['a', 'b', 'c'] }); assert.equal(r.reason, 'categories-ambiguous'); assert.deepEqual(eng.ev, []);
  const nc = engineOf({ o: { noCat: true } }); const r2 = w(nc, { categories: ['a', 'b', 'c'] }); assert.equal(r2.reason, 'length-mismatch'); assert.deepEqual(nc.ev, []);
});

test('type gate: only CBarChart / CLineChart; anything else -> not-a-bar-or-line-chart naming the constructor, nothing written', () => {
  const eng = engineOf({ type: 'pie' }); const r = w(eng, { series: [{ index: 0, name: 'x' }] });
  assert.equal(r.reason, 'not-a-bar-or-line-chart'); assert.equal(r.typeElCtor, 'CPieChart'); assert.deepEqual(eng.ev, []);
});

test('bad-args: shape, no field, series shape, duplicate / out-of-range index, empty / non-numeric / non-finite values, bad names, bad categories, chartIndex', () => {
  const bad = [null, 'x', [], {}, { chartIndex: 0 }, { chartIndex: -1, categories: ['a'] }, { chartIndex: 0.5, categories: ['a'] }, { chartIndex: '0', categories: ['a'] },
    { chartIndex: 0, series: [] }, { chartIndex: 0, series: 'x' }, { chartIndex: 0, series: [{ index: 0 }] }, { chartIndex: 0, series: [{ values: [1] }] }, { chartIndex: 0, series: [{ index: 10, name: 'x' }] }, { chartIndex: 0, series: [{ index: -1, name: 'x' }] },
    { chartIndex: 0, series: [{ index: 0, name: 'x' }, { index: 0, name: 'y' }] }, { chartIndex: 0, series: [{ index: 0, values: [] }] }, { chartIndex: 0, series: [{ index: 0, values: ['1'] }] }, { chartIndex: 0, series: [{ index: 0, values: [NaN] }] },
    { chartIndex: 0, series: [{ index: 0, values: [Infinity] }] }, { chartIndex: 0, series: [{ index: 0, values: [1e16] }] }, { chartIndex: 0, series: [{ index: 0, name: '' }] }, { chartIndex: 0, series: [{ index: 0, name: 'a\nb' }] }, { chartIndex: 0, series: [{ index: 0, name: 5 }] },
    { chartIndex: 0, series: [{ index: 0, name: 'x', extra: 1 }] }, { chartIndex: 0, categories: [] }, { chartIndex: 0, categories: ['a', ''] }, { chartIndex: 0, categories: ['a', 'b\tc'] }, { chartIndex: 0, categories: [1] }, { chartIndex: 0, categories: 'abc' }];
  for (const a of bad) { const eng = engineOf(); const r = write(eng, a); assert.equal(r.ok, false, JSON.stringify(a)); assert.equal(r.reason, 'bad-args', JSON.stringify(a)); assert.deepEqual(eng.ev, [], JSON.stringify(a)); }
  const eng = engineOf(); assert.equal(write(eng, { chartIndex: 0, categories: ['a', 'b', 'c'], title: 'x' }).reason, 'unsupported-property'); assert.deepEqual(eng.ev, []);
});

test('named refusals BEFORE any write: chart-not-found, document-unavailable, internal-missing (no raw | missing setter | missing / wrong-arity build pair), history-point-unavailable', () => {
  assert.equal(w(engineOf({ charts: [] }), { categories: ['a', 'b', 'c'] }).reason, 'chart-not-found');
  assert.equal(w({ Api: { GetDocument: () => { throw new Error('x'); } }, ev: [] }, { categories: ['a'] }).reason, 'document-unavailable');
  const noRaw = engineOf(); noRaw.Api.GetDocument().GetAllCharts()[0].private_GetImpl = () => null; assert.equal(w(noRaw, { categories: ['a', 'b', 'c'] }).reason, 'internal-missing');
  for (const o of [{ noValuesSetter: true }, { noBuild: true }, { badArity: true }]) { const eng = engineOf({ o }); const r = w(eng, { series: [{ index: 0, values: [1, 2, 3] }] }); assert.equal(r.reason, 'internal-missing', JSON.stringify(o)); assert.deepEqual(eng.ev, [], JSON.stringify(o)); }
  const nh = engineOf({ noHistory: true }); assert.equal(w(nh, { series: [{ index: 0, name: 'x' }] }).reason, 'history-point-unavailable'); assert.deepEqual(nh.ev, []);
  const badJson = engineOf(); badJson.Api.GetDocument().GetAllCharts()[0].ToJSON = () => '{"graphic":1}'; assert.equal(w(badJson, { series: [{ index: 0, name: 'x' }] }).reason, 'internal-missing');
});

test('post-write failures are named and UNCERTAIN: a throwing setter (write-threw, names what applied), a null / throwing / rejecting workbook build (workbook-build-failed), a no-op setter (readback-mismatch)', () => {
  const t = engineOf({ o: { valuesThrow: true } }); const r = w(t, { series: [{ index: 0, values: [1, 2, 3] }] }); assert.equal(r.reason, 'write-threw'); assert.deepEqual(r.applied, []); assert.ok(!names(t.ev).includes('setXLSX'), 'the build pair never runs after a failed setter');
  for (const o of [{ buildNull: true }, { buildThrows: true }, { setThrows: true }]) { const eng = engineOf({ o }); const r2 = w(eng, { series: [{ index: 0, name: 'n' }] }); assert.equal(r2.reason, 'workbook-build-failed', JSON.stringify(o)); assert.deepEqual(r2.applied, ['name:0']); }
  assert.equal(w(engineOf({ o: { valuesNoop: true } }), { series: [{ index: 0, values: [9, 9, 9] }] }).reason, 'readback-mismatch');
  assert.equal(w(engineOf({ o: { catNoop: true } }), { categories: ['a', 'b', 'c'] }).reason, 'readback-mismatch');
});

test('the capability is WRITE-only: read() refuses it', () => {
  const eng = engineOf(); const r = JSON.parse(JSON.stringify(bridgeOf(eng.Api).read(ID, { chartIndex: 0 }))); assert.equal(r.ok, false);
});
