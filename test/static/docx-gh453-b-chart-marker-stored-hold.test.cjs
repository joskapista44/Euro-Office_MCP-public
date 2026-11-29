'use strict';

/**
 * GH #453 "B" no-op retry (a LIVE finding) -- the SAME class as
 * GH #466 U1-G8's storedRowFlagsHold and GH #424 WRITE's storedPageNumberingHold: a format_chart
 * step that asks ONLY `markers` (the group marker switch) and/or series[].marker (symbol/sizePt)
 * has no live read for either field, so a RETRY of an already-stored request wrote nothing and
 * the save barrier waited for a version change that cannot come (LIVE:
 * task-persistence-barrier-failed / forceSave-unavailable). This file proves the pre-dispatch
 * SATISFIED path: storedChartIndexByAnchor (chart-stored-xml.cjs, the stored-only anchor/
 * ordinal -> chart-index walk) + resolveStoredChartMarkerSteps (docx-write-tools.cjs) +
 * chart-format.cjs's own classify consumption of the resulting storedChartMarkerHold(s) flag.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const cs = require('../../src/adapters/docx/chart-stored-xml.cjs');
const cf = require('../../src/adapters/docx/families/chart-format.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');

// ---- storedChartIndexByAnchor -------------------------------------------------------------------

const p = text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const chartHolder = () => '<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const picHolder = () => '<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
const docXml = (...paras) => `<w:document><w:body>${paras.join('')}</w:body></w:document>`;

test('storedChartIndexByAnchor: 0-based, document-order index, counting EVERY c:chart strictly before the resolved paragraph (not just those after the anchor)', () => {
  const xml = docXml(chartHolder(), p('A1'), chartHolder(), p('B1'), chartHolder());
  assert.equal(cs.storedChartIndexByAnchor(xml, 'A1', 1), 1);
  assert.equal(cs.storedChartIndexByAnchor(xml, 'B1', 1), 2);
});

test('storedChartIndexByAnchor: ordinal 2 correctly skips the first matching slot', () => {
  const xml = docXml(p('A1'), chartHolder(), chartHolder());
  assert.equal(cs.storedChartIndexByAnchor(xml, 'A1', 1), 0);
  assert.equal(cs.storedChartIndexByAnchor(xml, 'A1', 2), 1);
});

test('storedChartIndexByAnchor: null (never a guess) on an ambiguous anchor, a missing anchor, a broken chain (non-empty slot / no chart / two drawings in one slot)', () => {
  assert.equal(cs.storedChartIndexByAnchor(docXml(p('dup'), p('dup'), chartHolder()), 'dup', 1), null);
  assert.equal(cs.storedChartIndexByAnchor(docXml(p('A1'), chartHolder()), 'nope', 1), null);
  assert.equal(cs.storedChartIndexByAnchor(docXml(p('A1'), p('not empty'), chartHolder()), 'A1', 1), null);
  assert.equal(cs.storedChartIndexByAnchor(docXml(p('A1'), picHolder()), 'A1', 1), null, 'a non-chart drawing (image) is not a chart slot');
  assert.equal(cs.storedChartIndexByAnchor(docXml(p('A1'), '<w:p><w:r>' + '<w:drawing><c:chart r:id="x"/></w:drawing>'.repeat(2) + '</w:r></w:p>'), 'A1', 1), null, 'two charts in one slot breaks the chain');
});

test('storedChartIndexByAnchor: a chart nested inside a text box own content (wps:txbx > w:txbxContent) does not corrupt the running count of an UNRELATED, later real chart -- the same nested-<w:p> blind spot storedTextboxAutofitByAnchor had (a follow-up question on a sibling LIVE acceptance run)', () => {
  // the box's own first inner paragraph closes with a NESTED </w:p>; a SECOND <c:chart> physically
  // sits after it but still inside the SAME outer paragraph (before ITS OWN closing </w:p>) -- a
  // naive non-depth-aware split truncates the outer paragraph at the nested close and DISCARDS
  // everything up to the next real top-level <w:p>, silently dropping this chart from the running
  // count even though chartPartsInOrder's own whole-document scan still finds it
  const boxHolderWithTrailingChart = '<w:p><w:r>' +
    '<w:drawing><wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>caption text</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp></w:drawing>' +
    '<w:drawing><c:chart r:id="rIdLost"/></w:drawing>' +
    '</w:r></w:p>';
  const xml = docXml(boxHolderWithTrailingChart, p('CHART ANCHOR'), chartHolder());
  assert.equal(cs.chartPartsInOrder(xml, '').length, 2, 'ground truth: the whole-document scan sees BOTH charts (rIdLost + the real one)');
  assert.equal(cs.storedChartIndexByAnchor(xml, 'CHART ANCHOR', 1), 1, 'rIdLost precedes the resolved paragraph -- the index must count it, not skip it');
});

// ---- resolveStoredChartMarkerSteps ---------------------------------------------------------------

/** a minimal chart part: showMarker + ONE series, with an optional marker symbol/fill */
function chartXml({ showMarker = true, symbol = null, barChart = false } = {}) {
  const markerEl = symbol ? `<c:marker><c:symbol val="${symbol}"/></c:marker>` : '';
  const seriesEl = `<c:ser><c:idx val="0"/><c:order val="0"/>${markerEl}<c:cat><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>`;
  const typeEl = barChart
    ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${seriesEl}<c:axId val="10"/><c:axId val="20"/></c:barChart>`
    : `<c:lineChart>${seriesEl}<c:marker val="${showMarker ? 1 : 0}"/><c:axId val="10"/><c:axId val="20"/></c:lineChart>`;
  return `<c:chartSpace><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>${typeEl}<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;
}

/** a docx package: paragraphs (anchors/chart-holders) in order; chartOpts[i] = the ith chart-holder's chart content */
function pkgOf(paras, chartOpts) {
  const e = new Map(); const docRels = [];
  chartOpts.forEach((o, i) => { const n = i + 1; e.set(`word/charts/chart${n}.xml`, Buffer.from(chartXml(o))); docRels.push(`<Relationship Id="rId${n}" Type="x/chart" Target="charts/chart${n}.xml"/>`); });
  let chartSeen = 0;
  const body = paras.map(para => {
    if (para !== 'CHART') return p(para);
    chartSeen += 1; return `<w:p><w:r><w:drawing><c:chart r:id="rId${chartSeen}"/></w:drawing></w:r></w:p>`;
  }).join('');
  e.set('word/document.xml', Buffer.from(`<w:document><w:body>${body}</w:body></w:document>`));
  e.set('word/_rels/document.xml.rels', Buffer.from(`<Relationships>${docRels.join('')}</Relationships>`));
  return writeZipEntries(e);
}

const step = (afterParagraph, ordinal, extra = {}) => ({ intent: 'format_chart', selector: { afterParagraph, ordinal }, ...extra });
const taskOf = (...steps) => ({ id: 't', steps });
const hold = (t, bytes) => D.resolveStoredChartMarkerSteps(t, bytes);

test('resolveStoredChartMarkerSteps: markers.show already matching -> marked; the marked step plans with storedChartMarkerHolds', () => {
  const bytes = pkgOf(['A1', 'CHART'], [{ showMarker: true }]);
  const t = taskOf(step('A1', 1, { markers: { show: true } }));
  const out = hold(t, bytes);
  assert.notEqual(out, t); assert.equal(out.steps[0].storedChartMarkerHold, true);
  assert.equal(cf.plan(out.steps[0], 0).operation.storedChartMarkerHolds, true);
  assert.equal('storedChartMarkerHolds' in cf.plan(t.steps[0], 0).operation, false, 'NEG: an unmarked step carries nothing');
});

test('resolveStoredChartMarkerSteps: series[].marker.symbol already matching -> marked', () => {
  const bytes = pkgOf(['A1', 'CHART'], [{ symbol: 'circle' }]);
  const t = taskOf(step('A1', 1, { series: [{ index: 0, marker: { symbol: 'circle' } }] }));
  assert.equal(hold(t, bytes).steps[0].storedChartMarkerHold, true);
});

test('resolveStoredChartMarkerSteps: markers.show AND a series marker together, both already matching -> marked', () => {
  const bytes = pkgOf(['A1', 'CHART'], [{ showMarker: true, symbol: 'circle' }]);
  const t = taskOf(step('A1', 1, { markers: { show: true }, series: [{ index: 0, marker: { symbol: 'circle' } }] }));
  assert.equal(hold(t, bytes).steps[0].storedChartMarkerHold, true);
});

test('resolveStoredChartMarkerSteps: a RETRY (the SAME before-package asked twice, two unrelated task objects) marks both -- no state leaks between calls', () => {
  const bytes = pkgOf(['A1', 'CHART'], [{ showMarker: false }]);
  assert.equal(hold(taskOf(step('A1', 1, { markers: { show: false } })), bytes).steps[0].storedChartMarkerHold, true);
  assert.equal(hold(taskOf(step('A1', 1, { markers: { show: false } })), bytes).steps[0].storedChartMarkerHold, true);
});

test('resolveStoredChartMarkerSteps NEG: any difference / any doubt leaves the SAME task object (the ordinary APPLY path)', () => {
  const same = (t, bytes, why) => assert.equal(hold(t, bytes), t, why);
  same(taskOf(step('A1', 1, { markers: { show: false } })), pkgOf(['A1', 'CHART'], [{ showMarker: true }]), 'stored true, request false');
  same(taskOf(step('A1', 1, { series: [{ index: 0, marker: { symbol: 'circle' } }] })), pkgOf(['A1', 'CHART'], [{ symbol: 'square' }]), 'stored square, request circle');
  same(taskOf(step('A1', 1, { markers: { show: true } })), null, 'no before-package');
  same(taskOf(step('A1', 1, { markers: { show: true } })), Buffer.from('not a zip'), 'unreadable package');
  same(taskOf(step('dup', 1, { markers: { show: true } })), pkgOf(['dup', 'dup', 'CHART'], [{ showMarker: true }]), 'ambiguous anchor');
  same(taskOf(step('A1', 2, { markers: { show: true } })), pkgOf(['A1', 'CHART'], [{ showMarker: true }]), 'ordinal out of range -- broken chain');
  same(taskOf({ intent: 'format_chart', selector: { afterParagraph: 'A1', ordinal: 1 }, title: 'T' }), pkgOf(['A1', 'CHART'], [{ showMarker: true }]), 'a non-marker field at all -- not eligible');
  same(taskOf(step('A1', 1, { title: 'T', markers: { show: true } })), pkgOf(['A1', 'CHART'], [{ showMarker: true }]), 'a MIXED step (title + markers) is never eligible, even if markers already matches');
  same(taskOf(step('A1', 1, { series: [{ index: 0, fill: 'C00000' }] })), pkgOf(['A1', 'CHART'], [{}]), 'a series item with fill (not marker) is not eligible');
  same(taskOf({ intent: 'format_text', text: 'x' }), pkgOf(['A1', 'CHART'], [{ showMarker: true }]), 'another intent');
});

test('resolveStoredChartMarkerSteps: only the step that holds is marked in a multi-step task; a REAL change is left untouched -> APPLY', () => {
  const bytes = pkgOf(['A1', 'CHART'], [{ showMarker: true }]);
  const t = taskOf(step('A1', 1, { markers: { show: true } }), step('A1', 1, { markers: { show: false } }));
  const out = hold(t, bytes);
  assert.deepEqual(out.steps.map(s => s.storedChartMarkerHold === true), [true, false]);
});

test('the marker is INTERNAL: a caller\'s request carrying it is refused before any dispatch; plan() accepts it only as true beside markers / series[].marker', () => {
  const v = D.validateDocxWriteRequest({ fileId: '1', task: taskOf(step('A1', 1, { markers: { show: true }, storedChartMarkerHold: true })) });
  assert.equal(v.ok, false, JSON.stringify(v).slice(0, 200));
  assert.equal(cf.plan(step('A1', 1, { markers: { show: true }, storedChartMarkerHold: false }), 0).ok, false);
  assert.equal(cf.plan({ intent: 'format_chart', selector: { afterParagraph: 'A1', ordinal: 1 }, title: 'T', storedChartMarkerHold: true }, 0).ok, false, 'internal flag beside a non-marker field alone is refused');
});

test('classify: storedChartMarkerHolds + a marker-only op -> SATISFIED (stored proof), WITHOUT needing the runtime Bridge gate (no write happens); unmarked -> the ordinary core path', () => {
  const marked = cf.plan(step('A1', 1, { markers: { show: true }, storedChartMarkerHold: true }), 0).operation;
  const s = cf.classify(undefined, marked); // no primary / internalGate at all
  assert.equal(s.state, 'SATISFIED'); assert.equal(s.evidence.proof, 'stored-before-package-holds-every-requested-marker-field');
});

test('classify: a mixed op is never granted SATISFIED even if the internal flag were (incorrectly) forced true -- the single-field guard, not just the flag', () => {
  const mixed = cf.plan(step('A1', 1, { markers: { show: true } }), 0).operation;
  const forced = { ...mixed, title: 'T', storedChartMarkerHolds: true };
  assert.notEqual(cf.classify(undefined, forced).state, 'SATISFIED');
  const seriesMixed = cf.plan(step('A1', 1, { series: [{ index: 0, marker: { symbol: 'circle' }, fill: 'C00000' }] }), 0);
  assert.equal(seriesMixed.ok, true, seriesMixed.detail);
  const forcedSeries = { ...seriesMixed.operation, storedChartMarkerHolds: true };
  assert.notEqual(cf.classify(undefined, forcedSeries).state, 'SATISFIED');
});
