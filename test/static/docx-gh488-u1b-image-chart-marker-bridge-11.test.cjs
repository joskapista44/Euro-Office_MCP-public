'use strict';

/**
 * Bridge /11, capabilities (c)+(d) (parent GH #370; GH #426 image alt/title, GH #453 chart marker):
 * docx.image.docPr.altTitle.write/v1 and docx.chart.series.marker.write/v1 -- the REAL built block
 * (rev11-candidate/bridge-block.js, same build-rev11.py as docx-gh450-u3-table-row-grid-bridge-11,
 * which still covers (a)+(b) and the FULL /10->/11 capability-count delta) run in a fake-engine vm.
 *
 * GH488 U1b (a maintainer's #ref kérése): (c)/(d)'s own internal reachability was PROBE-ONLY through
 * test/live/docx-gh488-bridge11-alttitle-chartmarker-internal-write-probe.live.cjs (v1..v7); their
 * MEASURED paths (v6/v7 LIVE, a maintainer's own #ref/#ref) are what this handler encodes:
 *   (c) image -> parent -> docPr chain -> setDescr/setTitle (the ONLY path LIVE-confirmed to
 *       persist on reopen); readback via the PUBLIC ApiDrawing.ToJSON(false, false).docPr.
 *   (d) series marker (createDuplicate + setSymbol/setSize + series.setMarker) -- symbol MUST be
 *       the engine's own enum NUMBER (AscFormat.SYMBOL_*, a maintainer's own LIVE namespace scan), never
 *       the OOXML string (v6 LIVE: the string did NOT persist); readback is the IN-SESSION raw
 *       .symbol/.size own-property only -- no public ToJSON was ever measured on this object.
 * Offline gate only: addressing, the fixed symbolName->enum table (and its refusal on an unknown
 * name), every named refusal, and the build's determinism. Whether the REAL engine behaves this
 * way is the LIVE harness's own question (a disposable the production host window) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const DIR = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const V11 = path.join(DIR, 'rev11-candidate/bridge-block.js');
const IMAGE_ID = 'docx.image.docPr.altTitle.write/v1';
const MARKER_ID = 'docx.chart.series.marker.write/v1';

// AscFormat.SYMBOL_* -- the EXACT table a maintainer's own LIVE global-namespace scan returned (GH488 U1
// v7, #ref): circle 0, dash 1, diamond 2, dot 3, none 4, picture 5, plus 6, square 7, star 8,
// triangle 9, x 10. Duplicated here (not imported) because the handler's own table lives inside
// the generated bridge-block.js string, not in a requirable module.
const SYMBOL_ENUM = { circle: 0, dash: 1, diamond: 2, dot: 3, none: 4, picture: 5, plus: 6, square: 7, star: 8, triangle: 9, x: 10 };

function makeImageRaw(opts = {}) {
  const parent = {};
  const docPr = { descr: null, title: null };
  if (!opts.missingDocPr) parent.docPr = docPr;
  if (!opts.missingParent) {
    if (opts.noSetters) { /* docPr exists, no setters */ } else {
      docPr.setDescr = v => { if (opts.throwOn === 'setDescr') throw new Error('boom'); docPr.descr = v; };
      docPr.setTitle = v => { if (opts.throwOn === 'setTitle') throw new Error('boom'); docPr.title = v; };
    }
  }
  const raw = opts.noRaw ? null : { Drawing: null };
  if (!opts.noRaw) raw.parent = opts.missingParent ? undefined : parent;
  return { raw, docPr };
}

function makeApiImage(imageRaw, opts = {}) {
  return {
    Drawing: opts.noRaw ? null : imageRaw.raw,
    ToJSON: () => (opts.throwOnToJSON ? (() => { throw new Error('boom'); })() : JSON.stringify({ docPr: { descr: imageRaw.docPr.descr, title: imageRaw.docPr.title } })),
  };
}

// `symbol`/`size` are OWN PROPERTIES directly on `raw` -- matching the REAL engine's own measured
// shape (GH488 U1 v6 INTROSPECT: MARKER_LEVEL.matches.ownProps === ['symbol'], no separate state
// object). This matters for `createDuplicate()`: the production handler reads back
// `newMarker.symbol` on whichever object it actually wrote to (the duplicate, when one exists) --
// a side-channel `state` object decoupled from `raw` would silently read the WRONG object's value.
function makeMarkerRaw(opts = {}) {
  const raw = { symbol: null, size: null };
  if (!opts.noSetSymbol) raw.setSymbol = v => { if (opts.throwOn === 'setSymbol') throw new Error('boom'); raw.symbol = v; };
  if (!opts.noSetSize) raw.setSize = v => { if (opts.throwOn === 'setSize') throw new Error('boom'); raw.size = v; };
  if (opts.withDuplicate) raw.createDuplicate = () => makeMarkerRaw({ ...opts, withDuplicate: false }).raw;
  return { raw, state: raw };
}

function makeSeries(markerRaw, opts = {}) {
  const series = { marker: opts.noMarker ? undefined : markerRaw.raw };
  series.setMarker = opts.throwOn === 'setMarker' ? () => { throw new Error('boom'); } : (opts.noSetMarker ? undefined : (() => { /* accepts the (possibly duplicated) marker, no-op: the fake marker object IS the state carrier */ }));
  return series;
}

function makeChartRaw(seriesArray, opts = {}) {
  if (opts.noPlotArea) return { chart: {} };
  if (opts.noCharts) return { chart: { plotArea: {} } };
  if (opts.emptyCharts) return { chart: { plotArea: { charts: [] } } };
  return { chart: { plotArea: { charts: [{ series: seriesArray }] } } };
}

function makeApiChart(chartRaw, opts = {}) {
  return { Chart: opts.noRaw ? null : chartRaw };
}

function fakeEngine({ images = [], charts = [] } = {}) {
  const doc = { GetAllImages: () => images, GetAllCharts: () => charts };
  return { Api: { GetDocument: () => doc }, doc };
}

function bridgeOf() {
  const src = fs.readFileSync(V11, 'utf8');
  const fn = new vm.Script('(function(Api){' + src + '})');
  return apiObj => { fn.runInNewContext({})(apiObj); return apiObj.GetEuroOfficeBridge(); };
}
const callImage = (apiObj, args) => { const r = bridgeOf()(apiObj).write(IMAGE_ID, args); return JSON.parse(JSON.stringify(r)); };
const callMarker = (apiObj, args) => { const r = bridgeOf()(apiObj).write(MARKER_ID, args); return JSON.parse(JSON.stringify(r)); };

test('manifest: both capabilities advertised, kind WRITE, mutation TARGETED', () => {
  const src = fs.readFileSync(V11, 'utf8');
  const api1 = {}; new vm.Script('(function(Api){' + src + '})').runInNewContext({})(api1);
  const m = api1.GetEuroOfficeBridge().manifest();
  const imageCaps = m.capabilities.filter(c => c.id === IMAGE_ID);
  assert.equal(imageCaps.length, 1); assert.equal(imageCaps[0].kind, 'WRITE'); assert.equal(imageCaps[0].mutation, 'TARGETED');
  const markerCaps = m.capabilities.filter(c => c.id === MARKER_ID);
  assert.equal(markerCaps.length, 1); assert.equal(markerCaps[0].kind, 'WRITE'); assert.equal(markerCaps[0].mutation, 'TARGETED');
});

// ---- (c) image docPr alt/title ---------------------------------------------------------------------

test('image altTitle: writes alt and/or title via the docPr chain, readback via the public ToJSON().docPr', () => {
  const imageRaw = makeImageRaw();
  const apiImage = makeApiImage(imageRaw);
  const eng = fakeEngine({ images: [apiImage] });
  const r = callImage(eng.Api, { image: 0, alt: 'ALT', title: 'TITLE' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(imageRaw.docPr.descr, 'ALT');
  assert.equal(imageRaw.docPr.title, 'TITLE');
  assert.deepEqual(r.value.applied, ['image-docpr-alt-set', 'image-docpr-title-set']);
});

test('image altTitle: either alt or title alone is sufficient, the other is left untouched', () => {
  const imageRaw = makeImageRaw();
  imageRaw.docPr.title = 'PRE-EXISTING';
  const apiImage = makeApiImage(imageRaw);
  const eng = fakeEngine({ images: [apiImage] });
  const r = callImage(eng.Api, { image: 0, alt: 'ONLY-ALT' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(imageRaw.docPr.descr, 'ONLY-ALT');
  assert.equal(imageRaw.docPr.title, 'PRE-EXISTING', 'title untouched when only alt was requested');
  assert.deepEqual(r.value.applied, ['image-docpr-alt-set']);
});

test('image altTitle: bad-args when neither alt nor title is given, or image is not a valid index -- before any engine call', () => {
  const imageRaw = makeImageRaw();
  const apiImage = makeApiImage(imageRaw);
  const eng = fakeEngine({ images: [apiImage] });
  assert.equal(callImage(eng.Api, { image: 0 }).reason, 'bad-args');
  assert.equal(callImage(eng.Api, { image: -1, alt: 'x' }).reason, 'bad-args');
  assert.equal(callImage(eng.Api, { image: 0.5, alt: 'x' }).reason, 'bad-args');
  assert.equal(callImage(eng.Api, { image: 0, alt: 42 }).reason, 'bad-args', 'alt must be a string');
  assert.equal(imageRaw.docPr.descr, null, 'no write happened across any bad-args attempt');
});

test('image altTitle: image-not-found / docpr-chain-not-found / internal-missing, named, before any write attempt', () => {
  const eng1 = fakeEngine({ images: [] });
  assert.equal(callImage(eng1.Api, { image: 0, alt: 'x' }).reason, 'image-not-found');

  const noRaw = makeApiImage(makeImageRaw(), { noRaw: true });
  const eng2 = fakeEngine({ images: [noRaw] });
  assert.equal(callImage(eng2.Api, { image: 0, alt: 'x' }).reason, 'internal-missing');

  const noParent = makeApiImage(makeImageRaw({ missingParent: true }));
  const eng3 = fakeEngine({ images: [noParent] });
  assert.equal(callImage(eng3.Api, { image: 0, alt: 'x' }).reason, 'docpr-chain-not-found');

  const noDocPr = makeApiImage(makeImageRaw({ missingDocPr: true }));
  const eng4 = fakeEngine({ images: [noDocPr] });
  assert.equal(callImage(eng4.Api, { image: 0, alt: 'x' }).reason, 'docpr-chain-not-found');

  const noSetters = makeApiImage(makeImageRaw({ noSetters: true }));
  const eng5 = fakeEngine({ images: [noSetters] });
  assert.equal(callImage(eng5.Api, { image: 0, alt: 'x' }).reason, 'internal-missing');
});

test('image altTitle: a throwing setter is write-threw, named', () => {
  const imageRaw = makeImageRaw({ throwOn: 'setDescr' });
  const apiImage = makeApiImage(imageRaw);
  const eng = fakeEngine({ images: [apiImage] });
  assert.equal(callImage(eng.Api, { image: 0, alt: 'x' }).reason, 'write-threw');
});

test('image altTitle: a readback mismatch (ToJSON disagrees with what was written, or itself throws) is readback-mismatch', () => {
  const imageRaw = makeImageRaw();
  imageRaw.docPr.setDescr = v => { imageRaw.docPr.descr = v + '-CORRUPTED'; }; // simulates a write that does not actually land as sent
  const apiImage = makeApiImage(imageRaw);
  const eng = fakeEngine({ images: [apiImage] });
  assert.equal(callImage(eng.Api, { image: 0, alt: 'x' }).reason, 'readback-mismatch');

  const imageRaw2 = makeImageRaw();
  const apiImage2 = makeApiImage(imageRaw2, { throwOnToJSON: true });
  const eng2 = fakeEngine({ images: [apiImage2] });
  assert.equal(callImage(eng2.Api, { image: 0, alt: 'x' }).reason, 'readback-mismatch');
});

test('image altTitle: unsupported-property on an extra field', () => {
  const eng = fakeEngine({ images: [makeApiImage(makeImageRaw())] });
  assert.equal(callImage(eng.Api, { image: 0, alt: 'x', extra: 1 }).reason, 'unsupported-property');
});

// ---- (d) chart series marker ------------------------------------------------------------------------

test('seriesMarker: calls setSymbol with the ENUM NUMBER (never the OOXML string), and setSize, via createDuplicate + setMarker', () => {
  const markerRaw = makeMarkerRaw({ withDuplicate: true });
  const series = makeSeries(markerRaw);
  const chartRaw = makeChartRaw([series]);
  const eng = fakeEngine({ charts: [makeApiChart(chartRaw)] });
  const r = callMarker(eng.Api, { chart: 0, series: 0, symbolName: 'triangle', sizePt: 9 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.value.symbolEnum, SYMBOL_ENUM.triangle);
  assert.notEqual(r.value.symbolEnum, 'triangle', 'the enum NUMBER is what is actually passed to setSymbol, never the string');
});

test('seriesMarker: either symbolName or sizePt alone is sufficient', () => {
  const markerRaw = makeMarkerRaw();
  const series = makeSeries(markerRaw);
  const chartRaw = makeChartRaw([series]);
  const eng = fakeEngine({ charts: [makeApiChart(chartRaw)] });
  const r = callMarker(eng.Api, { chart: 0, series: 0, sizePt: 12 });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(markerRaw.state.size, 12);
  assert.equal(markerRaw.state.symbol, null, 'symbol untouched when only sizePt was requested');
  assert.deepEqual(r.value.applied, ['chart-series-marker-size-set']);
});

test('seriesMarker: unsupported-symbol-name for a name not in the fixed, measured table -- never guessed or coerced', () => {
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw())]))] });
  for (const bad of ['auto', 'TRIANGLE', 'Triangle', 'star-burst', '']) {
    const r = callMarker(eng.Api, { chart: 0, series: 0, symbolName: bad });
    assert.equal(r.ok, false); assert.equal(r.reason, 'unsupported-symbol-name', JSON.stringify(bad));
  }
});

test('seriesMarker: every measured enum NAME from zero\'s own LIVE scan resolves to its own, exact number', () => {
  for (const [name, num] of Object.entries(SYMBOL_ENUM)) {
    const markerRaw = makeMarkerRaw();
    const series = makeSeries(markerRaw);
    const chartRaw = makeChartRaw([series]);
    const eng = fakeEngine({ charts: [makeApiChart(chartRaw)] });
    const r = callMarker(eng.Api, { chart: 0, series: 0, symbolName: name });
    assert.equal(r.ok, true, JSON.stringify(r));
    assert.equal(markerRaw.state.symbol, num, `${name} -> ${num}`);
  }
});

test('seriesMarker: bad-args on a missing chart/series index, an out-of-range sizePt, or neither field given -- before any engine call', () => {
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw())]))] });
  assert.equal(callMarker(eng.Api, { chart: 0, series: 0 }).reason, 'bad-args', 'neither symbolName nor sizePt');
  assert.equal(callMarker(eng.Api, { chart: -1, series: 0, sizePt: 9 }).reason, 'bad-args');
  assert.equal(callMarker(eng.Api, { chart: 0, series: 0, sizePt: 1 }).reason, 'bad-args', 'below ST_MarkerSize minimum 2');
  assert.equal(callMarker(eng.Api, { chart: 0, series: 0, sizePt: 73 }).reason, 'bad-args', 'above ST_MarkerSize maximum 72');
  assert.equal(callMarker(eng.Api, { chart: 0, series: 0, sizePt: 9.5 }).reason, 'bad-args', 'non-integer');
});

test('seriesMarker: chart-not-found / series-not-found / marker-not-found / internal-missing, named, before any write attempt', () => {
  const eng1 = fakeEngine({ charts: [] });
  assert.equal(callMarker(eng1.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'chart-not-found');

  const noRaw = makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw())]), { noRaw: true });
  const eng2 = fakeEngine({ charts: [noRaw] });
  assert.equal(callMarker(eng2.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'internal-missing');

  const emptySeries = makeApiChart(makeChartRaw([]));
  const eng3 = fakeEngine({ charts: [emptySeries] });
  assert.equal(callMarker(eng3.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'series-not-found');

  const noPlotArea = makeApiChart(makeChartRaw([], { noPlotArea: true }));
  const eng4 = fakeEngine({ charts: [noPlotArea] });
  assert.equal(callMarker(eng4.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'series-not-found');

  const noMarker = makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw(), { noMarker: true })]));
  const eng5 = fakeEngine({ charts: [noMarker] });
  assert.equal(callMarker(eng5.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'marker-not-found');

  const noSetSize = makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw({ noSetSize: true }))]));
  const eng6 = fakeEngine({ charts: [noSetSize] });
  assert.equal(callMarker(eng6.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'internal-missing');

  const noSetMarker = makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw(), { noSetMarker: true })]));
  const eng7 = fakeEngine({ charts: [noSetMarker] });
  assert.equal(callMarker(eng7.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'internal-missing');
});

test('seriesMarker: a throwing setSymbol/setSize/setMarker is write-threw, named', () => {
  const eng1 = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw({ throwOn: 'setSymbol' }))]))] });
  assert.equal(callMarker(eng1.Api, { chart: 0, series: 0, symbolName: 'circle' }).reason, 'write-threw');

  const eng2 = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw({ throwOn: 'setSize' })) ]))] });
  assert.equal(callMarker(eng2.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'write-threw');

  const eng3 = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw(), { throwOn: 'setMarker' })]))] });
  assert.equal(callMarker(eng3.Api, { chart: 0, series: 0, sizePt: 9 }).reason, 'write-threw');
});

test('seriesMarker: readback-mismatch when the in-session raw field disagrees with what was written (the marker object is not the one actually mutated)', () => {
  const markerRaw = makeMarkerRaw();
  markerRaw.raw.setSymbol = v => { markerRaw.state.symbol = v + 1; }; // simulates a setter that does not land the exact value
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(markerRaw)]))] });
  assert.equal(callMarker(eng.Api, { chart: 0, series: 0, symbolName: 'circle' }).reason, 'readback-mismatch');
});

test('seriesMarker: unsupported-property on an extra field', () => {
  const eng = fakeEngine({ charts: [makeApiChart(makeChartRaw([makeSeries(makeMarkerRaw())]))] });
  assert.equal(callMarker(eng.Api, { chart: 0, series: 0, sizePt: 9, extra: 1 }).reason, 'unsupported-property');
});
