'use strict';

/**
 * Bridge /13, capability docx.chart.lineChart.showMarker.write/v1 (GH #453 "B", internal trackerdb9,
 * #ref/#ref) -- the REAL built block (rev13-candidate/bridge-block.js, derived from the pinned
 * rev12-candidate /12 block by build-rev13.py) run in a fake-engine vm. Offline gate only:
 * addressing (a 0-based doc.GetAllCharts() index, re-resolved live), the measured write path (the
 * chart-TYPE level object's own `setMarker`, ONE level above word /11's per-series marker object),
 * the lineNormal-only gate, every named refusal, the readback, and the build's determinism and
 * pin. Whether the REAL engine behaves this way is the LIVE harness's own question (a disposable
 * the production host window, a maintainer's own #ref/#ref) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync } = require('node:child_process');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V12 = path.join(DIR, 'rev12-candidate/bridge-block.js');
const V13 = path.join(DIR, 'rev13-candidate/bridge-block.js');
const SHOW_MARKER_ID = 'docx.chart.lineChart.showMarker.write/v1';
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

// the chart-TYPE level object (`charts[0]` on `chart.plotArea`) -- GH #453 B LIVE's own three
// NAMED candidates (`marker` own boolean; `setMarker`/`setMarkerValue`/`isMarkerChart` proto
// methods), with `marker` as a PLAIN OWN property (matching the REAL engine's own measured shape:
// the diff-based verdict read `booleanOwnPropsOf` straight off this object, never a side-channel
// state carrier -- the SAME discipline docx-gh488-u1b's own `makeMarkerRaw` comment states for the
// per-series marker object).
function makeChartTypeEl(opts = {}) {
  const el = { marker: opts.initialMarker === undefined ? false : opts.initialMarker };
  if (!opts.noSetMarker) {
    el.setMarker = v => { if (opts.throwOn === 'setMarker') throw new Error('boom'); if (opts.events) opts.events.push({ ev: 'setMarker', value: v }); el.marker = opts.setMarkerIsNoop ? el.marker : v; };
  }
  // the two LIVE-measured candidates that changed NOTHING when called (GH #453 B LIVE) -- present
  // on the fixture so a test can assert the handler never reaches for them.
  if (opts.withDecoyCandidates) { el.setMarkerValue = () => { /* measured no-op */ }; el.isMarkerChart = () => true; }
  return el;
}

function makeChartRaw(chartTypeEl, opts = {}) {
  if (opts.noPlotArea) return { chart: {} };
  if (opts.noCharts) return { chart: { plotArea: {} } };
  if (opts.emptyCharts) return { chart: { plotArea: { charts: [] } } };
  return { chart: { plotArea: { charts: [chartTypeEl] } } };
}

function makeApiChart(chartRaw, opts = {}) {
  return { Chart: opts.noRaw ? null : chartRaw, GetChartType: opts.noGetChartType ? undefined : () => (opts.type === undefined ? 'lineNormal' : opts.type) };
}

/** the LOGIC document (`ApiDocument.Document`): `Create_NewHistoryPoint` records itself in `events` (shared with the chart-type element's setMarker) so ORDER is assertable. GH #453 B (2nd the production host /15 window):
 * the group switch alone did not make the document saveable -- the handler opens a history point on this object BEFORE the setter. */
function makeLogicDoc(events, opts = {}) {
  const ld = {};
  if (!opts.noMethod) ld.Create_NewHistoryPoint = d => { if (opts.throwOn) throw new Error('boom'); events.push({ ev: 'history-point', desc: d }); };
  return ld;
}
function fakeEngine({ charts = [], logicDoc } = {}) {
  const events = [];
  const doc = { GetAllCharts: () => charts, Document: logicDoc === null ? undefined : (logicDoc || makeLogicDoc(events)) };
  return { Api: { GetDocument: () => doc }, doc, events };
}

function bridgeOf() {
  const src = fs.readFileSync(V13, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callShowMarker = (apiObj, args) => { const r = bridgeOf()(apiObj).write(SHOW_MARKER_ID, args); return JSON.parse(JSON.stringify(r)); };

test('build: deterministic, pinned /12 input, /13 patchVersion, this capability advertised (alongside the other /13 capability, GH #453 B C-item cantSplit -- see docx-gh453-b-table-row-cantsplit-bridge-13.test.cjs), the rev12-candidate files untouched', () => {
  const out1 = execFileSync('python3', ['-I', path.join(DIR, 'rev13-candidate/build-rev13.py')], { encoding: 'utf8' });
  const after1 = sha(fs.readFileSync(V13));
  const out2 = execFileSync('python3', ['-I', path.join(DIR, 'rev13-candidate/build-rev13.py')], { encoding: 'utf8' });
  assert.equal(out1, out2); assert.equal(sha(fs.readFileSync(V13)), after1);
  const v12Sha = JSON.parse(out1).v12_block_sha;
  assert.equal(sha(fs.readFileSync(V12)), v12Sha, 'the rev12-candidate block is untouched');

  const src = fs.readFileSync(V13, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  assert.equal(m.patchVersion, 'euro-office-bridge-word-v1/9.3.5.0/13');
  const caps = m.capabilities.filter(c => c.id === SHOW_MARKER_ID);
  assert.equal(caps.length, 1); assert.equal(caps[0].kind, 'WRITE'); assert.equal(caps[0].mutation, 'TARGETED');

  const v12Api = {}; new vm.Script('(function(Api){' + fs.readFileSync(V12, 'utf8') + '})').runInNewContext({})(v12Api);
  const old = v12Api.GetEuroOfficeBridge().manifest().capabilities.map(c => c.id);
  for (const id of old) assert.ok(m.capabilities.some(c => c.id === id), `${id} is still advertised`);
  assert.equal(m.capabilities.length, old.length + 3, 'the /13 build adds exactly three new capabilities on top of /12 (this one + cantSplit + clearStale)');
});

test('showMarker: ON -- calls setMarker(true), the chart-type level own `marker` becomes true', () => {
  const chartTypeEl = makeChartTypeEl({ initialMarker: false });
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const r = callShowMarker(eng.Api, { chart: 0, show: true });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(chartTypeEl.marker, true);
  assert.deepEqual(r.value.applied, ['chart-line-group-marker-set']);
  assert.equal(r.value.show, true);
});

test('showMarker: OFF -- calls setMarker(false), round-trips from an already-true starting value', () => {
  const chartTypeEl = makeChartTypeEl({ initialMarker: true });
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const r = callShowMarker(eng.Api, { chart: 0, show: false });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(chartTypeEl.marker, false);
  assert.deepEqual(r.value.applied, ['chart-line-group-marker-set']);
});

test('DECOY CANDIDATES: setMarkerValue/isMarkerChart are never called -- only setMarker is reached', () => {
  const chartTypeEl = makeChartTypeEl({ initialMarker: false, withDecoyCandidates: true });
  let decoyCalled = false;
  chartTypeEl.setMarkerValue = () => { decoyCalled = true; };
  chartTypeEl.isMarkerChart = () => { decoyCalled = true; return true; };
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const r = callShowMarker(eng.Api, { chart: 0, show: true });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(decoyCalled, false, 'the handler calls setMarker only, never the two measured no-op candidates');
});

test('not-a-line-chart: a scatter / bar / unknown chart type is refused before any raw-object reach', () => {
  for (const type of ['scatter', 'bar', 'pie', 'line3D', 'Line3D', 42, null, undefined]) {
    const chartTypeEl = makeChartTypeEl();
    const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl), { type, noGetChartType: type === undefined })] });
    const r = callShowMarker(eng.Api, { chart: 0, show: true });
    assert.equal(r.ok, false, JSON.stringify({ type, r })); assert.equal(r.reason, 'not-a-line-chart');
    assert.equal(chartTypeEl.marker, false, 'no write happened');
  }
});

test('line family: a marker-on / stacked line chart name (not the literal lineNormal) is accepted, in BOTH directions (4th the production host /15 window: the OFF request was refused by the exact-name gate)', () => {
  for (const type of ['lineNormal', 'lineNormalMarker', 'lineStacked', 'lineStackedPer']) {
    for (const show of [true, false]) {
      const chartTypeEl = makeChartTypeEl(); chartTypeEl.marker = !show;
      const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl), { type })] });
      const r = callShowMarker(eng.Api, { chart: 0, show });
      assert.equal(r.ok, true, JSON.stringify({ type, show, r })); assert.equal(chartTypeEl.marker, show);
    }
  }
});

test('unknown (a marker-ON line chart, 5th the production host window): accepted ONLY when the type element is the measured line shape -- setMarker function AND own boolean marker; both directions', () => {
  for (const show of [true, false]) {
    const el = makeChartTypeEl(); el.marker = !show;
    const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(el), { type: 'unknown' })] });
    const r = callShowMarker(eng.Api, { chart: 0, show });
    assert.equal(r.ok, true, JSON.stringify(r)); assert.equal(el.marker, show);
  }
});

test('unknown + a NON-line type element (no setMarker | non-boolean marker | no raw reach) -> refused not-a-line-chart naming unknown, no write', () => {
  const cases = [makeChartTypeEl({ noSetMarker: true }), (() => { const e = makeChartTypeEl(); e.marker = 'yes'; return e; })(), (() => { const e = makeChartTypeEl(); delete e.marker; return e; })()];
  for (const el of cases) {
    const before = JSON.stringify(el, (k, v) => typeof v === 'function' ? 'fn' : v);
    const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(el), { type: 'unknown' })] });
    const r = callShowMarker(eng.Api, { chart: 0, show: true });
    assert.equal(r.ok, false); assert.equal(r.reason, 'not-a-line-chart'); assert.equal(r.chartType, 'unknown');
    assert.equal(JSON.stringify(el, (k, v) => typeof v === 'function' ? 'fn' : v), before, 'no write');
  }
  const eng = fakeEngine({ charts: [makeApiChart(null, { type: 'unknown', noRaw: true })] });
  const r = callShowMarker(eng.Api, { chart: 0, show: true }); assert.equal(r.reason, 'not-a-line-chart'); assert.equal(r.chartType, 'unknown');
});

test('a scatter/bar/pie type NEVER reaches the type element even with a line-shaped element (only "unknown" does)', () => {
  for (const type of ['scatter', 'bar', 'pie']) {
    const el = makeChartTypeEl(); const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(el), { type })] });
    const r = callShowMarker(eng.Api, { chart: 0, show: true }); assert.equal(r.reason, 'not-a-line-chart'); assert.equal(el.marker, false);
  }
});

test('the refusal NAMES the observed chart type (a string, capped), null for a non-string', () => {
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl()), { type: 'scatter' })] });
  assert.equal(callShowMarker(eng.Api, { chart: 0, show: true }).chartType, 'scatter');
  const eng2 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl()), { type: 42 })] });
  assert.equal(callShowMarker(eng2.Api, { chart: 0, show: true }).chartType, null);
});

test('chart-not-found: an empty chart list or an out-of-range index', () => {
  const eng1 = fakeEngine({ charts: [] });
  assert.equal(callShowMarker(eng1.Api, { chart: 0, show: true }).reason, 'chart-not-found');

  const eng2 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl()))] });
  assert.equal(callShowMarker(eng2.Api, { chart: 1, show: true }).reason, 'chart-not-found');
});

test('internal-missing: no raw object at all, no plotArea, no charts[0], or no setMarker on the chart-type object', () => {
  const eng1 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl()), { noRaw: true })] });
  assert.equal(callShowMarker(eng1.Api, { chart: 0, show: true }).reason, 'internal-missing');

  const eng2 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl(), { noPlotArea: true }))] });
  assert.equal(callShowMarker(eng2.Api, { chart: 0, show: true }).reason, 'internal-missing');

  const eng3 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl(), { noCharts: true }))] });
  assert.equal(callShowMarker(eng3.Api, { chart: 0, show: true }).reason, 'internal-missing');

  const eng4 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl(), { emptyCharts: true }))] });
  assert.equal(callShowMarker(eng4.Api, { chart: 0, show: true }).reason, 'internal-missing');

  const noSetMarker = makeChartTypeEl({ noSetMarker: true });
  const eng5 = fakeEngine({ charts: [makeApiChart(makeChartRaw(noSetMarker))] });
  assert.equal(callShowMarker(eng5.Api, { chart: 0, show: true }).reason, 'internal-missing');
});

test('write-threw: a throwing setMarker is named, never swallowed', () => {
  const chartTypeEl = makeChartTypeEl({ throwOn: 'setMarker' });
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const r = callShowMarker(eng.Api, { chart: 0, show: true });
  assert.equal(r.ok, false); assert.equal(r.reason, 'write-threw');
});

test('readback-mismatch: setMarker is accepted (no throw) but the own `marker` property never actually changes', () => {
  const chartTypeEl = makeChartTypeEl({ initialMarker: false, setMarkerIsNoop: true });
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const r = callShowMarker(eng.Api, { chart: 0, show: true });
  assert.equal(r.ok, false); assert.equal(r.reason, 'readback-mismatch');
  assert.equal(chartTypeEl.marker, false, 'the fixture really did not change -- the mismatch is real, not a test bug');
});

test('bad-args: missing/invalid chart index, missing/non-boolean show -- never any engine call', () => {
  const chartTypeEl = makeChartTypeEl();
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const cases = [
    {},
    { chart: 0 },
    { show: true },
    { chart: -1, show: true },
    { chart: 0.5, show: true },
    { chart: 0, show: 'true' },
    { chart: 0, show: 1 },
    { chart: 0, show: null },
  ];
  for (const args of cases) {
    const r = callShowMarker(eng.Api, args);
    assert.equal(r.ok, false, JSON.stringify(args)); assert.equal(r.reason, 'bad-args', JSON.stringify(args));
  }
  assert.equal(chartTypeEl.marker, false, 'no write happened across any bad-args attempt');
});

test('unsupported-property on an extra field, before any engine call', () => {
  const chartTypeEl = makeChartTypeEl();
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))] });
  const r = callShowMarker(eng.Api, { chart: 0, show: true, extra: 1 });
  assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-property');
  assert.equal(chartTypeEl.marker, false);
});

test('document-unavailable when Api.GetDocument throws or returns a document missing GetAllCharts', () => {
  const r1 = callShowMarker({ GetDocument: () => { throw new Error('boom'); } }, { chart: 0, show: true });
  assert.equal(r1.ok, false); assert.equal(r1.reason, 'document-unavailable');
  const r2 = callShowMarker({ GetDocument: () => ({}) }, { chart: 0, show: true });
  assert.equal(r2.ok, false); assert.equal(r2.reason, 'document-unavailable');
});

// ---- GH #453 B (a LIVE finding): the history point -----------------------------------------------------------------------------------------------------------

test('HISTORY POINT: the logic document opens a history point BEFORE setMarker -- the order is [history-point, setMarker], once each, for ON and for OFF', () => {
  for (const [initial, show] of [[false, true], [true, false]]) {
    const events = [];
    const chartTypeEl = makeChartTypeEl({ initialMarker: initial, events });
    const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))], logicDoc: makeLogicDoc(events) });
    const r = callShowMarker(eng.Api, { chart: 0, show });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.deepEqual(events.map(e => e.ev), ['history-point', 'setMarker'], `show=${show}`);
    assert.equal(chartTypeEl.marker, show);
  }
});

test('HISTORY POINT, RED: on the PREVIOUS (rev13 at cc1b5fb2) block the same call opens NO history point -- the test discriminates the fix', () => {
  // the previous block text is embedded here as its OWN sha-pinned build input: rebuilt from the /12 block by the ORIGINAL builder body (the one-line difference is exactly the history-point lines)
  const cur = fs.readFileSync(V13, 'utf8');
  const prev = cur.replace(/ var logicDoc; try \{ logicDoc = doc\.Document; \}[\s\S]*?historyDesc\); \} catch \(e\) \{ return \{ ok: false, reason: "history-point-threw", error: String\(e\)\.slice\(0, 200\) \}; \}/, '');
  assert.notEqual(prev, cur, 'the history-point lines were found and removed');
  const events = [];
  const chartTypeEl = makeChartTypeEl({ initialMarker: false, events });
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))], logicDoc: makeLogicDoc(events) });
  const api = eng.Api; new vm.Script('(function(Api){' + prev + '})').runInNewContext({})(api);
  const r = JSON.parse(JSON.stringify(api.GetEuroOfficeBridge().write(SHOW_MARKER_ID, { chart: 0, show: true })));
  assert.equal(r.ok, true); assert.deepEqual(events.map(e => e.ev), ['setMarker'], 'no history point on the previous block');
});

test('history-point-unavailable: no logic document, or no Create_NewHistoryPoint -- refused BEFORE any write, named, the chart-type object is never touched', () => {
  for (const logicDoc of [null, makeLogicDoc([], { noMethod: true })]) {
    const events = [];
    const chartTypeEl = makeChartTypeEl({ initialMarker: false, events });
    const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))], logicDoc });
    const r = callShowMarker(eng.Api, { chart: 0, show: true });
    assert.equal(r.ok, false, JSON.stringify(r)); assert.equal(r.reason, 'history-point-unavailable');
    assert.equal(chartTypeEl.marker, false); assert.deepEqual(events, [], 'setMarker never reached');
  }
});

test('history-point-threw: a throwing Create_NewHistoryPoint is named (with the error), refused BEFORE the write', () => {
  const events = [];
  const chartTypeEl = makeChartTypeEl({ initialMarker: false, events });
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw(chartTypeEl))], logicDoc: makeLogicDoc(events, { throwOn: true }) });
  const r = callShowMarker(eng.Api, { chart: 0, show: true });
  assert.equal(r.ok, false); assert.equal(r.reason, 'history-point-threw'); assert.match(r.error, /boom/);
  assert.equal(chartTypeEl.marker, false); assert.deepEqual(events, []);
});

test('the history point comes AFTER every earlier refusal (a bad chart / type / raw never opens one) and the history description is the engine\'s own ApiBuilder one when AscDFH exposes it, else undefined', () => {
  const ev1 = [];
  const eng1 = fakeEngine({ charts: [], logicDoc: makeLogicDoc(ev1) });
  assert.equal(callShowMarker(eng1.Api, { chart: 0, show: true }).reason, 'chart-not-found'); assert.deepEqual(ev1, []);
  const ev2 = [];
  const eng2 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl()), { type: 'scatter' })], logicDoc: makeLogicDoc(ev2) });
  assert.equal(callShowMarker(eng2.Api, { chart: 0, show: true }).reason, 'not-a-line-chart'); assert.deepEqual(ev2, []);
  const ev3 = [];
  const eng3 = fakeEngine({ charts: [makeApiChart(makeChartRaw(makeChartTypeEl({ noSetMarker: true })))], logicDoc: makeLogicDoc(ev3) });
  assert.equal(callShowMarker(eng3.Api, { chart: 0, show: true }).reason, 'internal-missing'); assert.deepEqual(ev3, []);
  // description: undefined without AscDFH; the engine's own value with it (the sandbox global, as in the editor page)
  const ev4 = []; const chart4 = makeChartTypeEl({ events: ev4 });
  const eng4 = fakeEngine({ charts: [makeApiChart(makeChartRaw(chart4))], logicDoc: makeLogicDoc(ev4) });
  callShowMarker(eng4.Api, { chart: 0, show: true }); assert.equal(ev4[0].desc, undefined);
  const ev5 = []; const chart5 = makeChartTypeEl({ events: ev5 });
  const eng5 = fakeEngine({ charts: [makeApiChart(makeChartRaw(chart5))], logicDoc: makeLogicDoc(ev5) });
  const sandbox = { AscDFH: { historydescription_Document_ApiBuilder: 4242 } };
  new vm.Script('(function(Api){' + fs.readFileSync(V13, 'utf8') + '})').runInNewContext(sandbox)(eng5.Api);
  eng5.Api.GetEuroOfficeBridge().write(SHOW_MARKER_ID, { chart: 0, show: true }); assert.equal(ev5[0].desc, 4242);
});

test('the client treats the two new refusals as PRE-WRITE (mutation NONE, not uncertain)', () => {
  const { BRIDGE_LINECHART_SHOWMARKER_WRITE_CLIENT_SRC } = require('../../src/drivers/eurooffice/ds-bridge.cjs');
  const run = reason => new vm.Script('(function(){' + BRIDGE_LINECHART_SHOWMARKER_WRITE_CLIENT_SRC + '; return __eoBridgeLineChartShowMarkerWrite({ write: () => ({ ok: false, reason: ' + JSON.stringify(reason) + ' }) }, "x", { show: true }); })()').runInNewContext({});
  for (const reason of ['history-point-unavailable', 'history-point-threw']) { const r = run(reason); assert.deepEqual([r.ok, r.mutation, r.uncertain], [false, 'NONE', false], reason); }
  const post = run('write-threw'); assert.deepEqual([post.mutation, post.uncertain], ['UNKNOWN', true], 'a post-write reason stays uncertain');
});
