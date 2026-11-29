'use strict';

/**
 * GH #453 U2 (offline): `format_chart` -- the FORMATTING of an EXISTING native chart (families/chart-format.cjs), decided and verified from the STORED chart format (the GH #454 reader), never from a setter's return value.
 * Covers: plan (the contract + the NAMED refusals), classify (SATISFIED / APPLY / the fail-closed reasons, through the REAL normalizeInventory and REAL stored formats), the adapter wiring (REQUIRED enrichment,
 * chartFormats), lower (the page-side body RUNS on a stub document), the in-session verify, the preservation, the post-save STORED verify (docx-write-tools.cjs runChartFormatStoredVerify) with its witness, and the GH #454
 * reader defect the GH #453 U1 run exposed (a c:dLbl point label read as the series' own level).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const cf = require('../../src/adapters/docx/families/chart-format.cjs');
const cs = require('../../src/adapters/docx/chart-stored-xml.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const W = require('../../src/server/docx-write-tools.cjs');

const ANCHOR = 'GH453 anchor';
const MM = 36000;
const CATS = ['Q1', 'Q2', 'Q3'];
const solid = hex => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const ZERO = '<c:dLbls><c:showBubbleSize val="0"/><c:showCatName val="0"/><c:showLegendKey val="0"/><c:showPercent val="0"/><c:showSerName val="0"/><c:showVal val="0"/></c:dLbls>';
const pts = a => `<c:ptCount val="${a.length}"/>${a.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}`;
/** the engine's own shape: `<c:spPr  bwMode="auto">` (an attribute AND a double space), the series' own all-0 dLbls, optional per-point c:dLbl */
function ser(i, name, vals, o = {}) {
  const f = (a) => `<c:f>${a}</c:f>`;
  return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef>${f(`Sheet1!$${String.fromCharCode(66 + i)}$1`)}<c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx><c:spPr  bwMode="auto"><a:prstGeom  prst="rect"><a:avLst></a:avLst></a:prstGeom>${o.fill === undefined ? solid('4472C4') : o.fill}<a:ln>${o.ln || '<a:noFill/>'}</a:ln></c:spPr>${o.marker || ''}${o.dLbls === undefined ? ZERO : o.dLbls}<c:cat><c:strRef>${f('Sheet1!$A$2:$A$4')}<c:strCache>${pts(CATS)}</c:strCache></c:strRef></c:cat><c:val><c:numRef>${f(`Sheet1!$${String.fromCharCode(66 + i)}$2:$${String.fromCharCode(66 + i)}$4`)}<c:numCache><c:formatCode>General</c:formatCode>${pts(vals)}</c:numCache></c:numRef></c:val></c:ser>`;
}
/** a stored chart part; o.type 'bar' | 'line' | 'scatter' | 'pie'; o.title / o.legend / o.valAx (extra) / o.catAx (extra) */
function chartXml(o = {}) {
  const series = o.series || [ser(0, 'Alpha', [10, 20, 30]), ser(1, 'Beta', [1, 2, 3])];
  const body = o.type === 'line' ? `<c:lineChart><c:grouping val="standard"/>${series.join('')}${o.groupMarker === undefined ? '' : `<c:marker val="${o.groupMarker}"/>`}<c:axId val="10"/><c:axId val="20"/></c:lineChart>`
    : o.type === 'scatter' ? `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series.join('')}<c:axId val="10"/><c:axId val="20"/></c:scatterChart>`
    : (o.type === 'pie' ? `<c:pieChart>${series.join('')}</c:pieChart>` : `<c:barChart><c:barDir val="${o.barDir || 'col'}"/><c:grouping val="${o.grouping || 'clustered'}"/>${series.join('')}<c:gapWidth val="219"/><c:axId val="10"/><c:axId val="20"/></c:barChart>`);
  const axes = o.type === 'pie' ? '' : `<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${o.catAx || ''}<c:tickLblPos val="nextTo"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:orientation val="${o.valOrientation || 'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/>${o.valAx || ''}<c:numFmt formatCode="General" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossBetween val="between"/></c:valAx>`;
  return `<c:chartSpace><c:chart>${o.title === undefined ? '' : `<c:title><c:tx><c:rich><a:p><a:r><a:t>${o.title}</a:t></a:r></a:p></c:rich></c:tx></c:title>`}<c:autoTitleDeleted val="0"/><c:plotArea>${body}${axes}</c:plotArea>${o.legend === undefined ? '' : `<c:legend><c:legendPos val="${o.legend}"/></c:legend>`}</c:chart></c:chartSpace>`;
}
const pkgOf = (...xmls) => { const e = new Map(); let body = ''; const rels = []; xmls.forEach((x, i) => { const n = i + 1; e.set(`word/charts/chart${n}.xml`, Buffer.from(x)); rels.push(`<Relationship Id="rId${n}" Target="charts/chart${n}.xml"/>`); body += `<w:p><c:chart r:id="rId${n}"/></w:p>`; }); e.set('word/document.xml', Buffer.from(`<w:body>${body}</w:body>`)); e.set('word/_rels/document.xml.rels', Buffer.from(`<Relationships>${rels.join('')}</Relationships>`)); return writeZipEntries(e); };
const formatsOf = (...xmls) => cs.storedChartFormats(pkgOf(...xmls)).charts;

// ---- the live observation, through the REAL normalizeInventory ------------------------------------------------------------------
const liveChart = (i, previous, over = {}) => ({ index: i, type: 'bar', cx: 150 * MM, cy: 80 * MM, paragraph: '', previous, seriesJson: JSON.stringify([{ name: 'Alpha', values: [10, 20, 30] }, { name: 'Beta', values: [1, 2, 3] }]), categoriesJson: JSON.stringify(CATS), title: null, legend: { present: true, position: 'b' }, ...over });
const obs = (charts, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes: [], charts } }) });
const planOf = step => { const p = cf.plan({ intent: 'format_chart', selector: { afterParagraph: ANCHOR }, ...step }, 0); assert.equal(p.ok, true, p.detail); return p.operation; };
const ctxOf = (xml, over = {}) => ({ enrichment: { chartFormats: { reconciled: true, formats: formatsOf(xml) } }, ...over });
const classify = (step, xml, liveOver = {}, ctxOver = {}) => cf.classify(obs([liveChart(0, ANCHOR, liveOver)]).primary, planOf(step), ctxOf(xml, ctxOver));

// ---- plan ------------------------------------------------------------------------------------------------------------------------

test('plan: the measured parts are accepted and normalised (hex upper-cased, the engine\'s four label flags all set, series sorted)', () => {
  const op = planOf({ title: 'T', legend: { position: 'right' }, series: [{ index: 1, fill: 'c00000' }, { index: 0, line: { color: 'abcdef', widthEmu: 12700 }, dataLabels: { showVal: true } }], axes: { cat: { title: 'C', tickLabelPosition: 'low', majorGridlines: true }, val: { title: 'V', numFmt: '#,##0', orientation: 'maxMin', majorGridlines: true, minorGridlines: true } } });
  assert.deepEqual(op.series.map(s => s.index), [0, 1]); assert.equal(op.series[1].fill, 'C00000'); assert.deepEqual(op.series[0].line, { color: 'ABCDEF', widthEmu: 12700 });
  assert.deepEqual(op.series[0].dataLabels, { showVal: true, showCatName: false, showSerName: false, showPercent: false });
  assert.equal(op.selector.ordinal, 1); assert.equal(op.preservationMode, 'PRIMITIVE_INTEGRAL');
});

// GH #453 "B": a markers.show / series[].marker request downgrades
// preservationMode to NONE -- the group marker switch and the series marker have no in-session
// live proof (this family's own commandBody "RECORDED, never judged" rule), so the generic
// classifyDispatchAttempt() integral-preservation gate must not be required for them; every
// other field keeps the full PRIMITIVE_INTEGRAL side-effect proof.
test('plan: a markers.show or series[].marker request downgrades preservationMode to NONE; every other field keeps PRIMITIVE_INTEGRAL', () => {
  assert.equal(planOf({ markers: { show: true } }).preservationMode, 'NONE');
  assert.equal(planOf({ series: [{ index: 0, marker: { symbol: 'circle' } }] }).preservationMode, 'NONE');
  assert.equal(planOf({ series: [{ index: 0, marker: { fill: 'C00000' } }] }).preservationMode, 'NONE');
  // markers.show AND a series marker in the SAME step -> still NONE, not re-upgraded
  assert.equal(planOf({ markers: { show: true }, series: [{ index: 1, marker: { symbol: 'circle' } }] }).preservationMode, 'NONE');
  // a marker field ALONGSIDE a non-marker field in the same step -> still NONE (the whole op is
  // downgraded, never split per-field -- the family has no mechanism for a per-field mode)
  assert.equal(planOf({ title: 'T', markers: { show: false } }).preservationMode, 'NONE');
  // title/legend/axes/fill/line/dataLabels alone -> unchanged, still the full integral proof
  assert.equal(planOf({ title: 'T' }).preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(planOf({ legend: { position: 'right' } }).preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(planOf({ series: [{ index: 0, fill: 'C00000' }] }).preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(planOf({ series: [{ index: 0, line: { color: 'ABCDEF' } }] }).preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(planOf({ series: [{ index: 0, dataLabels: { showVal: true } }] }).preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(planOf({ axes: { val: { title: 'V' } } }).preservationMode, 'PRIMITIVE_INTEGRAL');
});

test('plan: NAMED refusals, nothing written -- chart data, axis scale, a chart type change, a chart-level data-label request, a series rename; and the generic shape errors', () => {
  const no = (step, re) => { const p = cf.plan({ intent: 'format_chart', selector: { afterParagraph: ANCHOR }, ...step }, 0); assert.equal(p.ok, false, JSON.stringify(step)); assert.match(p.detail, re, JSON.stringify(step)); };
  no({ categories: ['a'] }, /chart-data-edit-desyncs-embedded-workbook/); no({ series: [{ index: 0, values: [1] }] }, /chart-data-edit-desyncs-embedded-workbook/); no({ series: [{ index: 0, name: 'x' }] }, /chart-data-edit-desyncs-embedded-workbook/);
  no({ gapWidth: 10 }, /axis-scale-not-supported/); no({ overlap: 1 }, /axis-scale-not-supported/); no({ axes: { cat: { max: 5 } } }, /axis-scale-not-supported/); // GH #453 C U2: a VALUE-axis scale is OFFERED now (axes.val.max) -- only the category-axis scale and the top-level keys stay refused
  no({ chartType: 'line' }, /chart-type-change-not-supported/); no({ dataLabels: { showVal: true } }, /chart-data-labels-group-level-has-no-visible-effect/);
  no({}, /at least one of/); no({ title: '' }, /title must be/); no({ title: 'a\nb' }, /single-line/); no({ legend: { position: 'top' } }, /legend must be/);
  no({ series: [{ index: 0 }] }, /names no part/); no({ series: [{ index: 10, fill: 'FFFFFF' }] }, /index must be/); no({ series: [{ index: 0, fill: 'FFFFFF' }, { index: 0, fill: '000000' }] }, /named twice/); no({ series: [{ index: 0, fill: 'red' }] }, /6-digit hex/);
  no({ series: [{ index: 0, line: { color: 'FFFFFF', widthEmu: 5 } }] }, /widthEmu/); no({ series: [{ index: 0, marker: {} }] }, /marker must be/); no({ series: [{ index: 0, dataLabels: {} }] }, /dataLabels must be/);
  no({ axes: {} }, /axes must be/); no({ axes: { cat: { numFmt: '0' } } }, /axes\.cat must be/); no({ axes: { val: { majorGridlines: false } } }, /must be true/); no({ axes: { val: { orientation: 'up' } } }, /minMax \| maxMin/); no({ axes: { cat: { tickLabelPosition: 'x' } } }, /tickLabelPosition/);
  no({ bogus: 1 }, /field-unsupported/);
  assert.equal(cf.plan({ intent: 'resize_chart', selector: { afterParagraph: ANCHOR } }, 0).ok, false);
});

// ---- classify (REAL normalizeInventory + REAL stored formats) -------------------------------------------------------------------------

test('classify: APPLY while a requested part is not stored (evidence names the parts + the chart index), SATISFIED once every part is stored', () => {
  const a = classify({ series: [{ index: 0, fill: 'C00000' }], title: 'T' }, chartXml({ title: 'Old' }));
  assert.equal(a.state, 'APPLY'); assert.equal(a.evidence.chartIndex, 0); assert.deepEqual(a.evidence.parts.sort(), ['series[0].fill', 'title']);
  const done = chartXml({ title: 'T', legend: 'r', series: [ser(0, 'Alpha', [10, 20, 30], { fill: solid('C00000'), ln: `<a:solidFill><a:srgbClr val="112233"/></a:solidFill>` }), ser(1, 'Beta', [1, 2, 3])], valAx: '<c:title><c:tx><c:rich><a:p><a:r><a:t>V</a:t></a:r></a:p></c:rich></c:tx></c:title>', catAx: '<c:majorGridlines/>' });
  const s = classify({ title: 'T', legend: { position: 'right' }, series: [{ index: 0, fill: 'c00000', line: { color: '112233' } }], axes: { val: { title: 'V', majorGridlines: true }, cat: { majorGridlines: true } } }, done);
  assert.equal(s.state, 'SATISFIED', JSON.stringify(s));
});

test('classify: the stored comparison reads the series fill from the ENGINE-shaped spPr (an attribute + a double space) -- the shape that made the GH #454 U1 parser return null', () => {
  assert.equal(classify({ series: [{ index: 0, fill: '4472C4' }] }, chartXml({})).state, 'SATISFIED');
  assert.equal(classify({ series: [{ index: 0, fill: '4472C5' }] }, chartXml({})).state, 'APPLY');
});

test('classify: per-point data labels need EVERY point labelled with the requested flags (the stored c:dLbl list); one missing point is APPLY, all points is SATISFIED', () => {
  const dl = (i, v) => `<c:dLbl><c:idx val="${i}"/><c:showBubbleSize val="0"/><c:showCatName val="0"/><c:showLegendKey val="0"/><c:showPercent val="0"/><c:showSerName val="0"/><c:showVal val="${v}"/></c:dLbl>`;
  const withPoints = idxs => chartXml({ series: [ser(0, 'Alpha', [10, 20, 30], { dLbls: `<c:dLbls>${idxs.map(i => dl(i, 1)).join('')}<c:showBubbleSize val="0"/><c:showCatName val="0"/><c:showLegendKey val="0"/><c:showPercent val="0"/><c:showSerName val="0"/><c:showVal val="0"/></c:dLbls>` }), ser(1, 'Beta', [1, 2, 3])] });
  const step = { series: [{ index: 0, dataLabels: { showVal: true } }] };
  assert.equal(classify(step, chartXml({})).state, 'APPLY');
  assert.equal(classify(step, withPoints([0, 1])).state, 'APPLY', 'point 2 has no label');
  assert.equal(classify(step, withPoints([0, 1, 2])).state, 'SATISFIED');
  assert.equal(classify({ series: [{ index: 0, dataLabels: { showVal: false } }] }, withPoints([0, 1, 2])).state, 'APPLY', 'the series is labelled showVal=true, the request is false');
});

test('classify: FAIL_CLOSED, named -- no stored enrichment, an unreconciled join, a chart type outside the measured set, a marker on a bar chart, a series index the chart does not have, an earlier applied write in the task', () => {
  const step = { series: [{ index: 0, fill: 'C00000' }] };
  const reason = r => r.evidence.reason;
  const noEnr = cf.classify(obs([liveChart(0, ANCHOR)]).primary, planOf(step), {});
  assert.equal(noEnr.state, 'FAIL_CLOSED'); assert.match(reason(noEnr), /chart-format-stored-state-unreadable:no-stored-format-enrichment/);
  const unrec = cf.classify(obs([liveChart(0, ANCHOR)]).primary, planOf(step), { enrichment: { chartFormats: { reconciled: false, reason: 'chart-0-title-differs', formats: null } } });
  assert.match(reason(unrec), /stored-state-unreadable:chart-0-title-differs/);
  assert.match(reason(classify(step, chartXml({ type: 'pie' }))), /chart-format-chart-type-unmeasured:pie/);
  assert.match(reason(classify(step, chartXml({ barDir: 'bar' }))), /unmeasured:bar:bar:clustered/); assert.match(reason(classify(step, chartXml({ grouping: 'stacked' }))), /unmeasured:bar:col:stacked/);
  assert.match(reason(classify({ series: [{ index: 0, marker: { fill: 'FF0000' } }] }, chartXml({}))), /chart-format-marker-needs-a-line-chart/);
  assert.equal(classify({ series: [{ index: 0, marker: { fill: 'FF0000' } }] }, chartXml({ type: 'line', series: [ser(0, 'Gamma', [5, 9, 4])] }), { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) }).state, 'APPLY', 'a line chart takes a marker');
  assert.match(reason(classify({ series: [{ index: 5, fill: 'C00000' }] }, chartXml({}))), /series-index-out-of-range:index=5:series=2/);
  assert.match(reason(classify(step, chartXml({}), {}, { priorAppliedThisRun: true })), /stale-after-an-earlier-write/);
  assert.match(reason(cf.classify(obs([liveChart(0, ANCHOR)]).primary, planOf({ series: [{ index: 0, fill: 'C00000' }] }), { enrichment: { chartFormats: { reconciled: true, formats: ['UNOBSERVABLE:chart-format-chart-part-missing:x'] } } })), /stored-format-unreadable:UNOBSERVABLE/);
});

test('classify: the target is resolved by { afterParagraph, ordinal } -- an unknown anchor / a broken chain is FAIL_CLOSED, named', () => {
  const r = cf.classify(obs([liveChart(0, 'other anchor')]).primary, planOf({ title: 'T' }), ctxOf(chartXml({})));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.match(r.evidence.reason, /^chart-format-drawing-chain-broken/);
});

// ---- the adapter wiring ----------------------------------------------------------------------------------------------------------

test('adapter: a task carrying format_chart asks for the REQUIRED package enrichment; every other task keeps NONE (the "0 calls" scope); enrichObservation returns the reconciled chartFormats', async () => {
  assert.equal(docxAdapter.observationRequestFor({ steps: [{ intent: 'format_chart' }] }).enrichment, 'REQUIRED');
  assert.equal(docxAdapter.observationRequestFor({ steps: [{ intent: 'resize_chart' }] }).enrichment, 'NONE');
  const live = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [], charts: [liveChart(0, ANCHOR, { title: 'T' })] } });
  const bytes = pkgOf(chartXml({ title: 'T' }));
  const e = await docxAdapter.enrichObservation(null, live, { readPackage: async () => ({ ok: true, bytes }) });
  assert.equal(e.ok, true); assert.equal(e.enrichment.chartFormats.reconciled, true); assert.equal(e.enrichment.chartFormats.formats[0].plot.type, 'bar');
  const none = await docxAdapter.enrichObservation(null, normalizeInventory({ html: '<p>x</p>', document: { shapes: [], charts: [] } }), { readPackage: async () => ({ ok: true, bytes }) });
  assert.equal(none.enrichment.chartFormats.reconciled, false); assert.equal(none.enrichment.chartFormats.reason, 'no-live-charts');
  const bad = await docxAdapter.enrichObservation(null, normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [], charts: [liveChart(0, ANCHOR, { title: 'Other' })] } }), { readPackage: async () => ({ ok: true, bytes }) });
  assert.equal(bad.ok, true); assert.match(bad.enrichment.chartFormats.reason, /chart-0-title-differs/);
});

// ---- lower: the page-side body RUNS on a stub ------------------------------------------------------------------------------------

test('lower: the body compiles AND runs on a stub document -- each setter once, in the fixed order, per-point label calls = the live point count, the fill / stroke objects prepended', () => {
  const op = planOf({ title: 'T', legend: { position: 'right' }, series: [{ index: 0, fill: 'C00000', line: { color: '000000', widthEmu: 12700 }, dataLabels: { showVal: true } }], axes: { cat: { title: 'C', majorGridlines: true }, val: { title: 'V', numFmt: '0.0', orientation: 'maxMin', majorGridlines: true, minorGridlines: true } } });
  const target = cf.resolve(obs([liveChart(0, ANCHOR)]).primary, op.selector, { operation: op });
  assert.equal(target.ok, true); assert.deepEqual(target.target.pointCounts, { 0: 3 });
  const low = cf.lower(op, target.target);
  assert.equal(low.kind, 'callCommand'); assert.doesNotThrow(() => new vm.Script(`(function(){ ${low.body} })`));
  const calls = [];
  const chart = new Proxy({ GetClassType: () => 'chart' }, { get: (t, n) => (n in t ? t[n] : (n === 'then' || typeof n === 'symbol' ? undefined : (...a) => { calls.push({ n: String(n), a }); })) });
  const para = { GetText: () => '', GetClassType: () => 'paragraph', GetAllDrawingObjects: () => [chart] };
  const anchor = { GetText: () => ANCHOR, GetClassType: () => 'paragraph' };
  const doc = { GetElementsCount: () => 2, GetElement: i => (i === 0 ? anchor : para) };
  const Api = { GetDocument: () => doc, CreateRGBColor: (r, g, b) => ({ r, g, b }), CreateSolidFill: c => ({ fill: c }), CreateStroke: (w, f) => ({ w, f }) };
  const out = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api });
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.deepEqual(calls.map(c => c.n), ['SetTitle', 'SetLegendPos', 'SetSeriesFill', 'SetSeriesOutLine', 'SetShowPointDataLabel', 'SetShowPointDataLabel', 'SetShowPointDataLabel', 'SetHorAxisTitle', 'SetVerAxisTitle', 'SetAxieNumFormat', 'SetVerAxisOrientation', 'SetMajorVerticalGridlines', 'SetMajorHorizontalGridlines', 'SetMinorHorizontalGridlines']);
  assert.deepEqual(calls[2].a[0], { fill: { r: 0xC0, g: 0, b: 0 } }); assert.deepEqual(calls[2].a.slice(1), [0, false]);
  assert.deepEqual(calls[3].a[0], { w: 12700, f: { fill: { r: 0, g: 0, b: 0 } } });
  assert.deepEqual(calls[4].a, [0, 0, false, false, true, false]); assert.deepEqual(calls[6].a, [0, 2, false, false, true, false]);
  assert.deepEqual(calls[9].a, ['0.0', 'left']); assert.deepEqual(calls[10].a, [false]); // maxMin -> bIsMinMax false
  assert.deepEqual(calls[11].a[0], { w: 9525, f: { fill: { r: 0xBF, g: 0xBF, b: 0xBF } } });
  // a missing setter / a setter that throws is a NAMED stop, with what was applied before it
  const stopped = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api: { ...Api, GetDocument: () => ({ ...doc, GetElement: i => (i === 0 ? anchor : { ...para, GetAllDrawingObjects: () => [{ GetClassType: () => 'chart', SetTitle() { throw new Error('boom'); } }] }) }) } });
  assert.deepEqual(JSON.parse(JSON.stringify(stopped)), { ok: false, reason: 'SetTitle-threw', detail: 'boom', applied: [] });
  const missing = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api: { ...Api, GetDocument: () => ({ ...doc, GetElement: i => (i === 0 ? anchor : { ...para, GetAllDrawingObjects: () => [{ GetClassType: () => 'chart' }] }) }) } });
  assert.deepEqual(JSON.parse(JSON.stringify(missing)), { ok: false, reason: 'no-SetTitle', applied: [], listed: 0 });
  assert.equal(cf.preDispatchCheck(op, target.target).ok, true); assert.equal(cf.preDispatchCheck(op, { ...target.target, ordinal: 2 }).ok, false);
});

test('lower (GH #453 U2 round 3): a setter returning false is RECORDED not judged; a wrapper without the setter falls back to doc.GetAllCharts()[chartIndex]; meta carries the chartIndex', () => {
  const op = planOf({ title: 'T' });
  const target = cf.resolve(obs([liveChart(0, ANCHOR)]).primary, op.selector, { operation: op }).target;
  assert.equal(target.chartIndex, 0);
  const low = cf.lower(op, target); assert.equal(low.meta.chartIndex, 0);
  const anchor = { GetText: () => ANCHOR, GetClassType: () => 'paragraph' };
  const wrapper = { GetClassType: () => 'chart' }; // no SetTitle on the paragraph wrapper
  const para = { GetText: () => '', GetClassType: () => 'paragraph', GetAllDrawingObjects: () => [wrapper] };
  const listed = { SetTitle: () => false };
  const doc = { GetElementsCount: () => 2, GetElement: i => (i === 0 ? anchor : para), GetAllCharts: () => [listed] };
  const out = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api: { GetDocument: () => doc } });
  assert.equal(out.ok, true); assert.deepEqual(JSON.parse(JSON.stringify(out.applied)), [{ fn: 'SetTitle', via: 'list', ret: 'false' }]);
});

// ---- the in-session verify + preservation ----------------------------------------------------------------------------------------

test('verifyPrimitive: the live title / legend position are judged; the data (series, categories) must be UNCHANGED; the stored-only parts are named as deferred', () => {
  const op = planOf({ title: 'New', legend: { position: 'right' }, series: [{ index: 0, fill: 'C00000' }] });
  const before = obs([liveChart(0, ANCHOR)]); const after = obs([liveChart(0, ANCHOR, { title: 'New', legend: { present: true, position: 'r' } })]);
  const ok = cf.verifyPrimitive(op, before, after); assert.equal(ok.ok, true); assert.equal(ok.evidence.chartIndex, 0); assert.deepEqual(ok.evidence.deferredToStoredVerify, ['SetSeriesFill']);
  assert.match(cf.verifyPrimitive(op, before, obs([liveChart(0, ANCHOR, { title: 'Old', legend: { present: true, position: 'r' } })])).evidence.reason, /title-not-as-requested/);
  assert.match(cf.verifyPrimitive(op, before, obs([liveChart(0, ANCHOR, { title: 'New', legend: { present: true, position: 'b' } })])).evidence.reason, /legend-position-not-as-requested/);
  assert.match(cf.verifyPrimitive(op, before, obs([liveChart(0, ANCHOR, { title: 'New', legend: { present: true, position: 'r' }, seriesJson: JSON.stringify([{ name: 'Alpha', values: [10, 20, 31] }, { name: 'Beta', values: [1, 2, 3] }]) })])).evidence.reason, /chart-data-changed-by-a-format-write/);
});

test('verifyPreservation: the other charts, the target\'s size / type / data, the shapes / images and the body are untouched; a moved neighbour or a resized target fails', () => {
  const op = planOf({ title: 'New' });
  const two = (over0 = {}, over1 = {}) => obs([liveChart(0, ANCHOR, over0), liveChart(1, '', { previous: '', ...over1 })]);
  assert.equal(cf.verifyPreservation(op, two(), two({ title: 'New' })).ok, true);
  assert.equal(cf.verifyPreservation(op, two(), two({ title: 'New' }, { title: 'moved' })).ok, false, 'another chart changed');
  assert.equal(cf.verifyPreservation(op, two(), two({ title: 'New', cx: 1 })).ok, false, 'the target was resized');
  assert.equal(cf.wholeTaskChecks(op, two())[0].ok, true);
});

// ---- the GH #454 reader defect the U1 run exposed ----------------------------------------------------------------------------------

test('reader (GH #454 fix): a c:dLbl point label is NOT the series\' own level -- the series flags stay 0, the point is listed, a delete inside a point does not delete the series labels', () => {
  const pt = '<c:dLbl><c:idx val="1"/><c:layout></c:layout><c:separator>,</c:separator><c:showBubbleSize val="0"/><c:showCatName val="0"/><c:showLegendKey val="0"/><c:showPercent val="0"/><c:showSerName val="0"/><c:showVal val="1"/></c:dLbl>';
  const f = cs.storedChartFacts(chartXml({ series: [ser(0, 'A', [1, 2, 3], { dLbls: `<c:dLbls>${pt}<c:showBubbleSize val="0"/><c:showCatName val="0"/><c:showLegendKey val="0"/><c:showPercent val="0"/><c:showSerName val="0"/><c:showVal val="0"/></c:dLbls>` })] }));
  const d = f.series[0].dataLabels;
  assert.equal(d.showVal, false); assert.equal(d.series.showVal, false); assert.deepEqual(d.points.map(p => [p.idx, p.showVal]), [[1, true]]); assert.equal(f.series[0].pointCount, 3);
  const del = cs.storedChartFacts(chartXml({ series: [ser(0, 'A', [1, 2, 3], { dLbls: '<c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls>' })] })).series[0].dataLabels;
  assert.equal(d.series.deleted, null); assert.equal(del.series.deleted, null); assert.equal(del.showVal, true); assert.equal(del.points[0].deleted, true);
});

// ---- the post-save STORED verify ----------------------------------------------------------------------------------------------------

const rcpt = (extra = {}) => ({ ok: true, persistence: { state: 'FORCESAVE_CONFIRMED' }, ...extra });
const finalOf = (steps, indexes) => ({ execution: { appliedOperations: steps.map((s, i) => ({ operationId: s.id || `s${i}`, status: 'APPLIED', evidence: { evidence: { chartIndex: indexes[i] } } })) } });
const vOf = (...steps) => ({ fileId: '1', task: { steps } });
const FSTEP = (over = {}) => ({ intent: 'format_chart', selector: { afterParagraph: ANCHOR }, ...over });
const src = bytes => ({ readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'denied' }) });

test('runChartFormatStoredVerify: VERIFIED when the SAVED package holds every requested part and the OTHER chart\'s format did not move', async () => {
  const step = FSTEP({ title: 'New', series: [{ index: 0, fill: 'C00000' }] });
  const before = pkgOf(chartXml({ title: 'Old' }), chartXml({ title: 'Other' }));
  const after = pkgOf(chartXml({ title: 'New', series: [ser(0, 'Alpha', [10, 20, 30], { fill: solid('C00000') }), ser(1, 'Beta', [1, 2, 3])] }), chartXml({ title: 'Other' }));
  const cv = await W.runChartFormatStoredVerify({ corePropertiesSource: src(after), v: vOf(step), r: rcpt(), final: finalOf([step], [0]), prePackageBytes: before });
  assert.equal(cv.status, 'VERIFIED'); assert.deepEqual(cv.mismatches, []); assert.deepEqual(cv.witness, { checked: true, chartCountSame: true, otherChartsFormatMoved: [] });
});

test('runChartFormatStoredVerify: MISMATCH names the part the package does NOT hold (the setter said true, the file did not), and a moved OTHER chart / a changed count is a witness failure', async () => {
  const step = FSTEP({ series: [{ index: 0, fill: 'C00000' }] });
  const before = pkgOf(chartXml({}), chartXml({ title: 'Other' }));
  const same = pkgOf(chartXml({}), chartXml({ title: 'Other' }));
  const miss = await W.runChartFormatStoredVerify({ corePropertiesSource: src(same), v: vOf(step), r: rcpt(), final: finalOf([step], [0]), prePackageBytes: before });
  assert.equal(miss.status, 'MISMATCH'); assert.equal(miss.mismatches[0].part, 'series[0].fill'); assert.equal(miss.mismatches[0].want, 'C00000'); assert.equal(miss.mismatches[0].have, '4472C4');
  const moved = pkgOf(chartXml({ series: [ser(0, 'Alpha', [10, 20, 30], { fill: solid('C00000') }), ser(1, 'Beta', [1, 2, 3])] }), chartXml({ title: 'CHANGED' }));
  const w = await W.runChartFormatStoredVerify({ corePropertiesSource: src(moved), v: vOf(step), r: rcpt(), final: finalOf([step], [0]), prePackageBytes: before });
  assert.equal(w.status, 'MISMATCH'); assert.deepEqual(w.mismatches, []); assert.deepEqual(w.witness.otherChartsFormatMoved, [1]);
  const count = await W.runChartFormatStoredVerify({ corePropertiesSource: src(pkgOf(chartXml({ series: [ser(0, 'Alpha', [10, 20, 30], { fill: solid('C00000') }), ser(1, 'Beta', [1, 2, 3])] }))), v: vOf(step), r: rcpt(), final: finalOf([step], [0]), prePackageBytes: before });
  assert.equal(count.witness.chartCountSame, false); assert.equal(count.status, 'MISMATCH');
});

test('runChartFormatStoredVerify: null when nothing was applied / nothing saved; NOT_MEASURED (named) when the saved package or the chart cannot be read', async () => {
  const step = FSTEP({ title: 'New' }); const pkg = pkgOf(chartXml({ title: 'New' }));
  assert.equal(await W.runChartFormatStoredVerify({ corePropertiesSource: src(pkg), v: vOf({ intent: 'resize_chart' }), r: rcpt(), final: { execution: { appliedOperations: [] } }, prePackageBytes: pkg }), null);
  assert.equal(await W.runChartFormatStoredVerify({ corePropertiesSource: src(pkg), v: vOf(step), r: rcpt(), final: { execution: { appliedOperations: [{ operationId: 's0', status: 'SATISFIED', evidence: {} }] } }, prePackageBytes: pkg }), null, 'a SATISFIED retry wrote nothing');
  assert.equal(await W.runChartFormatStoredVerify({ corePropertiesSource: src(pkg), v: vOf(step), r: { ok: true, persistence: { state: 'NOT_REQUIRED' } }, final: finalOf([step], [0]), prePackageBytes: pkg }), null, 'nothing was saved');
  const nm = async (source, idx = [0]) => (await W.runChartFormatStoredVerify({ corePropertiesSource: source, v: vOf(step), r: rcpt(), final: finalOf([step], idx), prePackageBytes: pkg })).failureReason;
  assert.equal(await nm(null), 'no-broker-package-source'); assert.equal(await nm(src(null)), 'denied'); assert.match(await nm(src(Buffer.from('nope'))), /not-a-zip/);
  assert.match(await nm(src(pkg), [7]), /chart-7-not-located/); assert.match(await nm({ readPackage: async () => { throw new Error('boom'); } }), /threw: boom/);
});

test('applyChartFormatStoredVerify: MISMATCH flips ok + code CHART_FORMAT_NOT_STORED naming the part, NOT_MEASURED flips to CHART_FORMAT_VERIFY_NOT_MEASURED, VERIFIED keeps ok and records persistence.chartFormatStored; null changes nothing', () => {
  const r0 = rcpt();
  const mm = W.applyChartFormatStoredVerify(r0, { status: 'MISMATCH', checked: ['s0'], mismatches: [{ op: 's0', part: 'series[0].fill', want: 'C00000', have: '4472C4' }], witness: { checked: true, chartCountSame: true, otherChartsFormatMoved: [1] } });
  assert.equal(mm.ok, false); assert.equal(mm.code, 'CHART_FORMAT_NOT_STORED'); assert.match(mm.reason, /series\[0\]\.fill \(want "C00000", stored "4472C4"\)/); assert.match(mm.reason, /format moved: \[1\]/); assert.equal(mm.persistence.chartFormatStored.status, 'MISMATCH');
  const nm = W.applyChartFormatStoredVerify(r0, { status: 'NOT_MEASURED', failureReason: 'denied' }); assert.equal(nm.ok, false); assert.equal(nm.code, 'CHART_FORMAT_VERIFY_NOT_MEASURED'); assert.match(nm.reason, /denied/);
  const ok = W.applyChartFormatStoredVerify(r0, { status: 'VERIFIED', mismatches: [] }); assert.equal(ok.ok, true); assert.equal(ok.persistence.chartFormatStored.status, 'VERIFIED');
  assert.equal(W.applyChartFormatStoredVerify(r0, null), r0);
});

// ---- the registered tool ------------------------------------------------------------------------------------------------------------

test('the tool: format_chart validates through the registered schema; a named refusal is the caller\'s message; the description names the verify and the refusals', () => {
  const ok = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [FSTEP({ title: 'T', series: [{ index: 0, fill: 'C00000' }] })] } }); assert.equal(ok.ok, true, JSON.stringify(ok));
  for (const [bad, re] of [[{ gapWidth: 1 }, /axis-scale-not-supported/], [{ categories: ['a'] }, /chart-data-edit-desyncs/], [{ dataLabels: { showVal: true } }, /group-level-has-no-visible-effect/], [{ chartType: 'line' }, /chart-type-change/], [{ series: [{ index: 0, values: [1] }] }, /chart-data-edit-desyncs/], [{ axes: { cat: { max: 3 } } }, /axis-scale-not-supported/]]) {
    const r = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [FSTEP(bad)] } }); assert.equal(r.ok, false, JSON.stringify(bad)); assert.match(r.reason, re, JSON.stringify(bad));
  }
  const d = W.DOCX_STEP_SCHEMAS.format_chart.description;
  assert.match(d, /STORED package after the save/); assert.match(d, /CHART_FORMAT_NOT_STORED/); assert.match(d, /first applied step/);
});

// GH #453 "B" LIVE finding (a maintainer, internal trackerdb9 #ref, prod /11): the `markers` field was added
// to the FAMILY's own plan()/classify()/resolve() and exercised by every static test above through
// `cf.plan()` directly -- never through the REGISTERED tool's own JSON-schema
// (euro-live-in-process-write-bypasses-tool-schema.md's own class: the family is not the caller,
// validateDocxWriteRequest is). The REAL request hit UNKNOWN_FIELD at the schema gate, before the
// family's runtime-not-proven hard gate was ever reached -- this test is the one that would have
// caught it, and must RED against the pre-fix schema (no `markers` key at all).
test('GH #453 "B": the tool: a markers request reaches the registered schema -- NEVER a generic UNKNOWN_FIELD; a bad shape IS refused, named, at this layer (the family never even sees it)', () => {
  const ok = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [FSTEP({ markers: { show: true } })] } });
  assert.equal(ok.ok, true, JSON.stringify(ok));
  assert.doesNotMatch(JSON.stringify(ok), /UNKNOWN_FIELD/);
  const okFalse = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [FSTEP({ markers: { show: false } })] } });
  assert.equal(okFalse.ok, true, JSON.stringify(okFalse));
  for (const bad of [{ markers: {} }, { markers: { show: 'yes' } }, { markers: { show: true, extra: 1 } }, { markers: true }]) {
    const r = W.validateDocxWriteRequest({ fileId: '1', task: { steps: [FSTEP(bad)] } });
    assert.equal(r.ok, false, JSON.stringify(bad));
  }
  const d = W.DOCX_STEP_SCHEMAS.format_chart.description;
  assert.match(d, /markers \{ show \}/); assert.match(d, /word \/13 Bridge/);
});

test('classify: a marker request on a series whose stored marker symbol is `none` is FAIL_CLOSED before any write (the colours would be stored, the marker stays invisible); another symbol / no marker element is unaffected', () => {
  const step = { series: [{ index: 0, marker: { fill: 'FF0000' } }] };
  const line = (marker) => chartXml({ type: 'line', series: [ser(0, 'Gamma', [5, 9, 4], { marker })] });
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const none = classify(step, line('<c:marker><c:symbol val="none"/></c:marker>'), live);
  assert.equal(none.state, 'FAIL_CLOSED'); assert.match(none.evidence.reason, /^chart-format-marker-symbol-none:index=0$/);
  assert.equal(classify(step, line('<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>'), live).state, 'APPLY', 'a visible symbol takes the colours');
  assert.equal(classify(step, line(''), live).state, 'APPLY', 'no marker element');
  assert.equal(classify({ series: [{ index: 0, line: { color: 'FF0000' } }] }, line('<c:marker><c:symbol val="none"/></c:marker>'), live).state, 'APPLY', 'a series LINE request is not a marker request');
  const fmt = formatsOf(line('<c:marker><c:symbol val="none"/></c:marker>'))[0];
  assert.deepEqual(cf.storedMismatches(planOf(step), fmt).map(m => m.part), ['series[0].marker.symbol', 'series[0].marker.fill'], 'the stored verify names the invisible symbol too');
});

test('classify: a VISIBLE symbol is not enough -- the line chart\'s group switch `c:marker val="0"` hides every marker: a marker request is FAIL_CLOSED before any write, named; ON / absent switch and a non-marker request are unaffected', () => {
  const step = { series: [{ index: 0, marker: { fill: 'FF0000' } }] };
  const circle = '<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>';
  const line = (groupMarker, marker = circle) => chartXml({ type: 'line', groupMarker, series: [ser(0, 'Gamma', [5, 9, 4], { marker })] });
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const hidden = classify(step, line('0'), live);
  assert.equal(hidden.state, 'FAIL_CLOSED'); assert.match(hidden.evidence.reason, /^chart-format-marker-group-hidden:index=0$/);
  assert.equal(classify(step, line('1'), live).state, 'APPLY', 'the switch is ON');
  assert.equal(classify(step, line(undefined), live).state, 'APPLY', 'no switch element: not read as hidden (named boundary)');
  assert.match(classify(step, line('0', '<c:marker><c:symbol val="none"/></c:marker>'), live).evidence.reason, /^chart-format-marker-symbol-none:index=0$/, 'the symbol refusal keeps its precedence');
  assert.equal(classify({ series: [{ index: 0, line: { color: 'FF0000' } }] }, line('0'), live).state, 'APPLY', 'a series LINE request is not a marker request');
  assert.equal(formatsOf(line('0'))[0].plot.showMarker, false); assert.equal(formatsOf(line('1'))[0].plot.showMarker, true); assert.equal(formatsOf(line(undefined))[0].plot.showMarker, null);
  assert.ok(cf.storedMismatches(planOf(step), formatsOf(line('0'))[0]).some(m => /chart-level marker switch/.test(m.part)), 'the stored verify names the switch too');
});

test('classify: GH #453 marker-visibility unit -- a scatter chart is a RECOGNIZED kind for the marker branch only, the SAME APPLY/SATISFIED path a line chart already has; every OTHER field is FAIL_CLOSED, named', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const scatter = marker => chartXml({ type: 'scatter', series: [ser(0, 'Gamma', [5, 9, 4], { marker })] });
  const step = { series: [{ index: 0, marker: { fill: 'FF0000' } }] };
  assert.equal(classify(step, scatter(undefined), live).state, 'APPLY', 'a scatter chart takes a marker request, same as line');
  assert.equal(classify(step, scatter('<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:marker>'), live).state, 'SATISFIED');
  const scatterPlain = chartXml({ type: 'scatter' });
  const reason = r => r.evidence.reason;
  assert.match(reason(classify({ title: 'T' }, scatterPlain)), /^chart-format-scatter-only-marker-measured$/);
  assert.match(reason(classify({ legend: { position: 'right' } }, scatterPlain)), /^chart-format-scatter-only-marker-measured$/);
  assert.match(reason(classify({ series: [{ index: 0, fill: 'C00000' }] }, scatterPlain)), /^chart-format-scatter-only-marker-measured$/);
  assert.match(reason(classify({ series: [{ index: 0, line: { color: 'ABCDEF' } }] }, scatterPlain)), /^chart-format-scatter-only-marker-measured$/);
  assert.match(reason(classify({ series: [{ index: 0, dataLabels: { showVal: true } }] }, scatterPlain)), /^chart-format-scatter-only-marker-measured$/);
  assert.match(reason(classify({ axes: { cat: { title: 'C' } } }, scatterPlain)), /^chart-format-scatter-only-marker-measured$/);
  // a marker-only request is NEVER caught by the scatter scope gate (marker is the one field it allows)
  assert.equal(classify(step, scatterPlain, live).state, 'APPLY');
});

// ---- GH #453 U2: series[i].marker.symbol / .sizePt -- the word /11 Bridge, a HARD gate (no existing public-API fallback) ------------

const GATE = { runtime: { internalGate: { chartSeriesMarkerSymbolSizeWriteBridge: true } } };
const obsGated = (charts, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes: [], charts }, ...GATE }) });
const classifyGated = (step, xml, liveOver = {}, ctxOver = {}) => cf.classify(obsGated([liveChart(0, ANCHOR, liveOver)]).primary, planOf(step), ctxOf(xml, ctxOver));

test('plan: marker.symbol / .sizePt -- symbol one of the FIXED set, sizePt an integer 2..72; either alone is enough; an unknown symbol / an out-of-range size is refused, named', () => {
  const op = planOf({ series: [{ index: 0, marker: { symbol: 'triangle' } }] });
  assert.deepEqual(op.series[0].marker, { symbol: 'triangle' });
  assert.deepEqual(planOf({ series: [{ index: 0, marker: { sizePt: 9 } }] }).series[0].marker, { sizePt: 9 });
  assert.deepEqual(planOf({ series: [{ index: 0, marker: { symbol: 'none', sizePt: 2, fill: 'FF0000' } }] }).series[0].marker, { fill: 'FF0000', symbol: 'none', sizePt: 2 });
  assert.deepEqual(cf.MARKER_SYMBOLS, ['circle', 'dash', 'diamond', 'dot', 'none', 'picture', 'plus', 'square', 'star', 'triangle', 'x']);
  const no = (step, re) => { const p = cf.plan({ intent: 'format_chart', selector: { afterParagraph: ANCHOR }, ...step }, 0); assert.equal(p.ok, false, JSON.stringify(step)); assert.match(p.detail, re, JSON.stringify(step)); };
  no({ series: [{ index: 0, marker: { symbol: 'hexagon' } }] }, /marker\.symbol must be one of/);
  no({ series: [{ index: 0, marker: { sizePt: 1 } }] }, /marker\.sizePt must be an integer 2\.\.72/);
  no({ series: [{ index: 0, marker: { sizePt: 73 } }] }, /marker\.sizePt must be an integer 2\.\.72/);
  no({ series: [{ index: 0, marker: { sizePt: 9.5 } }] }, /marker\.sizePt must be an integer/);
});

test('GH #453 U2: classify -- a marker.symbol / .sizePt request FAIL_CLOSEDs, named, when the word /11 Bridge gate is not proven; a fill/line-only marker request never checks it', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const line = marker => chartXml({ type: 'line', series: [ser(0, 'Gamma', [5, 9, 4], { marker })] });
  const circle = '<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>';
  const notProven = classify({ series: [{ index: 0, marker: { symbol: 'triangle' } }] }, line(circle), live);
  assert.equal(notProven.state, 'FAIL_CLOSED'); assert.equal(notProven.evidence.reason, cf.MARKER_GATE_REASON);
  assert.equal(classify({ series: [{ index: 0, marker: { sizePt: 9 } }] }, line(circle), live).evidence.reason, cf.MARKER_GATE_REASON);
  // a document whose internalGate carries OTHER keys but not this one -- still refused, named
  const otherGate = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [], charts: [liveChart(0, ANCHOR, live)] }, runtime: { internalGate: { tableExactHeightWriteBridge: true } } });
  assert.equal(cf.classify(otherGate, planOf({ series: [{ index: 0, marker: { symbol: 'triangle' } }] }), ctxOf(line(circle))).evidence.reason, cf.MARKER_GATE_REASON);
  // fill/line-only: the gate is never consulted, so an UNPROVEN runtime still proceeds to the ordinary state-read (byte-identical to before this unit) -- here APPLY, since the stored marker carries no fill at all
  assert.equal(classify({ series: [{ index: 0, marker: { fill: 'FF0000' } }] }, line(circle), live).state, 'APPLY', 'the gate was never consulted for this fill-only request');
});

test('GH #453 U2: classify -- once the gate is proven, marker.symbol / .sizePt behave exactly like fill/line: APPLY on a mismatch, SATISFIED once the stored symbol+size match; a request to fix an invisible `none` symbol is NOT refused by the marker-symbol-none gate', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const line = marker => chartXml({ type: 'line', series: [ser(0, 'Gamma', [5, 9, 4], { marker })] });
  const circle7 = '<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>';
  const stepBoth = { series: [{ index: 0, marker: { symbol: 'triangle', sizePt: 9 } }] };
  assert.equal(classifyGated(stepBoth, line(circle7), live).state, 'APPLY', 'stored circle/7, requested triangle/9');
  assert.equal(classifyGated(stepBoth, line('<c:marker><c:symbol val="triangle"/><c:size val="9"/></c:marker>'), live).state, 'SATISFIED');
  assert.equal(classifyGated({ series: [{ index: 0, marker: { symbol: 'triangle' } }] }, line('<c:marker><c:symbol val="triangle"/><c:size val="7"/></c:marker>'), live).state, 'SATISFIED', 'sizePt not requested -- unaffected');
  // the `none` -> visible-symbol fix: the SAME request that would be refused fill/line-only (classify test above) now carries its own symbol, so it reaches the ordinary state-read instead
  const noneStored = line('<c:marker><c:symbol val="none"/></c:marker>');
  assert.equal(classifyGated({ series: [{ index: 0, marker: { symbol: 'circle' } }] }, noneStored, live).state, 'APPLY', 'not refused marker-symbol-none -- this request IS the fix');
  assert.equal(classifyGated({ series: [{ index: 0, marker: { symbol: 'none' } }] }, noneStored, live).state, 'SATISFIED', 'explicitly requesting none is honoured, not treated as an error');
  // but a COMBINED fill+symbol request where ONLY fill mismatches still gets the "invisible marker" context right: once resolved to a visible symbol, the fill miss is judged normally
  assert.deepEqual(cf.storedMismatches(planOf({ series: [{ index: 0, marker: { symbol: 'circle', fill: 'FF0000' } }] }), formatsOf(noneStored)[0]).map(m => m.part).sort(), ['series[0].marker.fill', 'series[0].marker.symbol']);
});

test('GH #453 U2b marker-visibility unit: classify -- the gated marker.symbol path takes a scatter chart identically to a line chart (LIVE-measured, docx-gh453-marker-visibility-toggle-probe.live.cjs: `none`/`circle` both persist on scatter)', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const scatter = marker => chartXml({ type: 'scatter', series: [ser(0, 'Gamma', [5, 9, 4], { marker })] });
  const stepCircle = { series: [{ index: 0, marker: { symbol: 'circle' } }] };
  assert.equal(classifyGated(stepCircle, scatter('<c:marker><c:symbol val="none"/></c:marker>'), live).state, 'APPLY', 'stored none, requested circle');
  assert.equal(classifyGated(stepCircle, scatter('<c:marker><c:symbol val="circle"/></c:marker>'), live).state, 'SATISFIED');
  const stepNone = { series: [{ index: 0, marker: { symbol: 'none' } }] };
  assert.equal(classifyGated(stepNone, scatter('<c:marker><c:symbol val="circle"/></c:marker>'), live).state, 'APPLY', 'stored circle, requested none (turning markers OFF)');
  assert.equal(classifyGated(stepNone, scatter('<c:marker><c:symbol val="none"/></c:marker>'), live).state, 'SATISFIED');
});

test('GH #453 U2: resolve -- the SAME gate check, named ambiguity, before any target-matching; hasMarkerSymbolSize is exported and reads op.series[].marker only', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const op = planOf({ series: [{ index: 0, marker: { symbol: 'triangle' } }] });
  const r = cf.resolve(obs([liveChart(0, ANCHOR, live)]).primary, op.selector, { operation: op });
  assert.equal(r.ok, false); assert.equal(r.ambiguity, 'CHART_SERIES_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_NOT_PROVEN');
  const rGated = cf.resolve(obsGated([liveChart(0, ANCHOR, live)]).primary, op.selector, { operation: op });
  assert.equal(rGated.ok, true, JSON.stringify(rGated));
  assert.equal(cf.hasMarkerSymbolSize(op), true);
  assert.equal(cf.hasMarkerSymbolSize(planOf({ series: [{ index: 0, marker: { fill: 'FF0000' } }] })), false);
  assert.equal(cf.hasMarkerSymbolSize(planOf({ title: 'T' })), false, 'no series at all');
});

test('GH #453 U2: lower -- meta.bridgeChartSeriesMarkerWrite is true ONLY when at least one series names symbol/sizePt; a fill/line-only / title-only step stays WITHOUT the flag', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const opBoth = planOf({ series: [{ index: 0, marker: { symbol: 'triangle', sizePt: 9 }, fill: 'C00000' } ] });
  const target = cf.resolve(obsGated([liveChart(0, ANCHOR, live)]).primary, opBoth.selector, { operation: opBoth }).target;
  const low = cf.lower(opBoth, target);
  assert.equal(low.meta.bridgeChartSeriesMarkerWrite, true);
  const opFillOnly = planOf({ series: [{ index: 0, fill: 'C00000' }] });
  const t2 = cf.resolve(obs([liveChart(0, ANCHOR, live)]).primary, opFillOnly.selector, { operation: opFillOnly }).target;
  assert.equal(cf.lower(opFillOnly, t2).meta.bridgeChartSeriesMarkerWrite, undefined);
  const opTitle = planOf({ title: 'T' });
  const t3 = cf.resolve(obs([liveChart(0, ANCHOR, live)]).primary, opTitle.selector, { operation: opTitle }).target;
  assert.equal(cf.lower(opTitle, t3).meta.bridgeChartSeriesMarkerWrite, undefined);
});

test('GH #453 U2: commandBody -- the Bridge call carries the matched chartIndex and the series index, is skipped if missing (whole command aborts, named), and never blocks a SIBLING public-API call on the same series', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const opBoth = planOf({ series: [{ index: 0, fill: 'C00000', marker: { symbol: 'triangle', sizePt: 9 } }] });
  const target = cf.resolve(obsGated([liveChart(0, ANCHOR, live)]).primary, opBoth.selector, { operation: opBoth }).target;
  const low = cf.lower(opBoth, target);
  const bridgeCalls = [];
  const anchor = { GetText: () => ANCHOR, GetClassType: () => 'paragraph' };
  const chart = { GetClassType: () => 'chart', SetSeriesFill: () => true };
  const para = { GetText: () => '', GetClassType: () => 'paragraph', GetAllDrawingObjects: () => [chart] };
  const doc = { GetElementsCount: () => 2, GetElement: i => (i === 0 ? anchor : para) };
  const Api = { GetDocument: () => doc, CreateRGBColor: (r, g, b) => ({ r, g, b }), CreateSolidFill: c => ({ fill: c }), CreateStroke: (w, f) => ({ w, f }) };
  const bridgeStub = fields => { bridgeCalls.push(fields); return { ok: true }; };
  const out = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api, __eoGh453ChartSeriesMarkerWrite: bridgeStub });
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.deepEqual(JSON.parse(JSON.stringify(bridgeCalls)), [{ chart: 0, series: 0, symbolName: 'triangle', sizePt: 9 }]);
  assert.deepEqual(JSON.parse(JSON.stringify(out.applied)), [{ fn: 'SetSeriesFill', via: 'paragraph', ret: 'true' }, { fn: 'docx.chart.series.marker.write/v1', via: 'bridge', ret: 'ok' }]);
  // missing Bridge client: the whole command aborts, named, the SAME discipline a missing public setter already uses
  const missing = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api });
  assert.deepEqual(JSON.parse(JSON.stringify(missing)), { ok: false, reason: 'no-docx.chart.series.marker.write/v1', applied: [{ fn: 'SetSeriesFill', via: 'paragraph', ret: 'true' }], listed: 0 });
});

// ---- GH #453 "B": markers.show -- the chart-TYPE level group marker switch, the word /13 Bridge (a SECOND, independent hard gate) ----------------

const GATE_SHOWMARKER = { runtime: { internalGate: { lineChartShowMarkerWriteBridge: true } } };
const obsGatedShowMarker = (charts, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes: [], charts }, ...GATE_SHOWMARKER }) });
const classifyGatedShowMarker = (step, xml, liveOver = {}, ctxOver = {}) => cf.classify(obsGatedShowMarker([liveChart(0, ANCHOR, liveOver)]).primary, planOf(step), ctxOf(xml, ctxOver));
const GATE_BOTH = { runtime: { internalGate: { chartSeriesMarkerSymbolSizeWriteBridge: true, lineChartShowMarkerWriteBridge: true } } };
const obsGatedBoth = (charts, html = `<p>${ANCHOR}</p>`) => ({ primary: normalizeInventory({ html, document: { shapes: [], charts }, ...GATE_BOTH }) });

test('plan: markers -- { show: boolean } is accepted and normalised; a missing/non-boolean show or an extra key is refused, named', () => {
  assert.deepEqual(planOf({ markers: { show: true } }).markers, { show: true });
  assert.deepEqual(planOf({ markers: { show: false } }).markers, { show: false });
  const no = (step, re) => { const p = cf.plan({ intent: 'format_chart', selector: { afterParagraph: ANCHOR }, ...step }, 0); assert.equal(p.ok, false, JSON.stringify(step)); assert.match(p.detail, re, JSON.stringify(step)); };
  no({ markers: {} }, /markers must be \{ show: boolean \}/);
  no({ markers: { show: 'true' } }, /markers must be \{ show: boolean \}/);
  no({ markers: { show: true, extra: 1 } }, /markers must be \{ show: boolean \}/);
  // markers alone (no series/title/legend/axes) is a complete, standalone request
  assert.deepEqual(cf.plan({ intent: 'format_chart', selector: { afterParagraph: ANCHOR }, markers: { show: true } }, 0).operation.markers, { show: true });
});

test('GH #453 "B": classify -- a markers request FAIL_CLOSEDs, named, when the word /13 Bridge gate is not proven; once proven, behaves like every other part: APPLY on a mismatch, SATISFIED once the stored switch matches', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const line = groupMarker => chartXml({ type: 'line', groupMarker, series: [ser(0, 'Gamma', [5, 9, 4])] });
  const notProven = classify({ markers: { show: true } }, line('0'), live);
  assert.equal(notProven.state, 'FAIL_CLOSED'); assert.equal(notProven.evidence.reason, cf.SHOWMARKER_GATE_REASON);
  // a document whose internalGate carries OTHER keys but not this one -- still refused, named
  const otherGate = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [], charts: [liveChart(0, ANCHOR, live)] }, runtime: { internalGate: { chartSeriesMarkerSymbolSizeWriteBridge: true } } });
  assert.equal(cf.classify(otherGate, planOf({ markers: { show: true } }), ctxOf(line('0'))).evidence.reason, cf.SHOWMARKER_GATE_REASON);
  // proven: APPLY when the stored switch disagrees, SATISFIED once it matches
  assert.equal(classifyGatedShowMarker({ markers: { show: true } }, line('0'), live).state, 'APPLY', 'stored OFF, requested ON');
  assert.equal(classifyGatedShowMarker({ markers: { show: true } }, line('1'), live).state, 'SATISFIED');
  assert.equal(classifyGatedShowMarker({ markers: { show: false } }, line('1'), live).state, 'APPLY', 'stored ON, requested OFF');
  assert.equal(classifyGatedShowMarker({ markers: { show: false } }, line('0'), live).state, 'SATISFIED');
  assert.deepEqual(cf.storedMismatches(planOf({ markers: { show: true } }), formatsOf(line('0'))[0]).map(m => m.part), ['markers.show']);
});

test('GH #453 "B": classify -- markers is refused, named, on a scatter or bar chart (the group switch does not exist there); never checks the runtime gate for those', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const scatter = chartXml({ type: 'scatter', series: [ser(0, 'Gamma', [5, 9, 4])] });
  const bar = chartXml({ type: 'bar', series: [ser(0, 'Gamma', [5, 9, 4])] });
  // scatter: caught by the EXISTING scatter-only-marker gate (requestGate's own nonMarkerField check), before the runtime gate would even matter
  assert.match(classifyGatedShowMarker({ markers: { show: true } }, scatter, live).evidence.reason, /^chart-format-scatter-only-marker-measured$/);
  // bar: the NEW, markers-specific refusal
  assert.match(classifyGatedShowMarker({ markers: { show: true } }, bar, live).evidence.reason, /^chart-format-markers-needs-a-line-chart$/);
});

test('GH #453 "B": classify -- the group-hidden refusal is bypassed ONLY when the SAME task also requests markers.show:true; absent or show:false, the OLD refusal stands unchanged', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const circle = '<c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>';
  const line = groupMarker => chartXml({ type: 'line', groupMarker, series: [ser(0, 'Gamma', [5, 9, 4], { marker: circle })] });
  const seriesMarkerOnly = { series: [{ index: 0, marker: { fill: 'FF0000' } }] };
  // no markers field at all -- byte-identical to the pre-existing behaviour (already covered above, re-asserted here for the combined-gate context)
  assert.match(classify(seriesMarkerOnly, line('0'), live).evidence.reason, /^chart-format-marker-group-hidden:index=0$/);
  // markers.show:false -- still hidden on purpose, the refusal stands (asking to format a marker while explicitly keeping the group off is not a fix)
  const bothGateOp = { ...seriesMarkerOnly, markers: { show: false } };
  assert.match(cf.classify(obsGatedBoth([liveChart(0, ANCHOR, live)]).primary, planOf(bothGateOp), ctxOf(line('0'))).evidence.reason, /^chart-format-marker-group-hidden:index=0$/);
  // markers.show:true in the SAME task -- the switch write fixes the hidden group, so the series marker request is no longer refused for that reason
  const fixOp = { ...seriesMarkerOnly, markers: { show: true } };
  assert.equal(cf.classify(obsGatedBoth([liveChart(0, ANCHOR, live)]).primary, planOf(fixOp), ctxOf(line('0'))).state, 'APPLY');
  // the switch is already ON: markers.show:true is SATISFIED for that part, and the series marker request is judged normally (not refused)
  assert.equal(cf.classify(obsGatedBoth([liveChart(0, ANCHOR, live)]).primary, planOf(fixOp), ctxOf(line('1'))).state, 'APPLY', 'the marker fill still mismatches, even though the switch is already on');
});

test('GH #453 "B": resolve -- the SAME gate check, named ambiguity, before any target-matching; hasShowMarker is exported and reads op.markers only', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const op = planOf({ markers: { show: true } });
  const r = cf.resolve(obs([liveChart(0, ANCHOR, live)]).primary, op.selector, { operation: op });
  assert.equal(r.ok, false); assert.equal(r.ambiguity, 'CHART_LINECHART_SHOWMARKER_WRITE_RUNTIME_NOT_PROVEN');
  const rGated = cf.resolve(obsGatedShowMarker([liveChart(0, ANCHOR, live)]).primary, op.selector, { operation: op });
  assert.equal(rGated.ok, true, JSON.stringify(rGated));
  assert.equal(cf.hasShowMarker(op), true);
  assert.equal(cf.hasShowMarker(planOf({ series: [{ index: 0, marker: { fill: 'FF0000' } }] })), false);
  assert.equal(cf.hasShowMarker(planOf({ title: 'T' })), false, 'no markers at all');
});

test('GH #453 "B": lower -- meta.bridgeLineChartShowMarkerWrite is true ONLY when the request carries markers; it is INDEPENDENT of bridgeChartSeriesMarkerWrite (each flag fires on its own call type only)', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const opShowOnly = planOf({ markers: { show: true } });
  const t1 = cf.resolve(obsGatedShowMarker([liveChart(0, ANCHOR, live)]).primary, opShowOnly.selector, { operation: opShowOnly }).target;
  const low1 = cf.lower(opShowOnly, t1);
  assert.equal(low1.meta.bridgeLineChartShowMarkerWrite, true);
  assert.equal(low1.meta.bridgeChartSeriesMarkerWrite, undefined, 'no series symbol/size request -- that flag stays unset');
  const opSymbolOnly = planOf({ series: [{ index: 0, marker: { symbol: 'triangle' } }] });
  const t2 = cf.resolve(obsGated([liveChart(0, ANCHOR, live)]).primary, opSymbolOnly.selector, { operation: opSymbolOnly }).target;
  const low2 = cf.lower(opSymbolOnly, t2);
  assert.equal(low2.meta.bridgeChartSeriesMarkerWrite, true);
  assert.equal(low2.meta.bridgeLineChartShowMarkerWrite, undefined, 'no markers request -- that flag stays unset');
  const opBoth = planOf({ markers: { show: true }, series: [{ index: 0, marker: { symbol: 'triangle' } }] });
  const t3 = cf.resolve(obsGatedBoth([liveChart(0, ANCHOR, live)]).primary, opBoth.selector, { operation: opBoth }).target;
  const low3 = cf.lower(opBoth, t3);
  assert.equal(low3.meta.bridgeLineChartShowMarkerWrite, true);
  assert.equal(low3.meta.bridgeChartSeriesMarkerWrite, true);
});

test('GH #453 "B": commandBody -- the markers.show Bridge call carries the matched chartIndex and the requested boolean, dispatches through its OWN client (never the series-marker one), is skipped if missing (whole command aborts, named), and can land alongside the series-marker call in one task', () => {
  const live = { series: JSON.stringify([{ name: 'Gamma', values: [5, 9, 4] }]) };
  const opShowOnly = planOf({ markers: { show: true } });
  const target = cf.resolve(obsGatedShowMarker([liveChart(0, ANCHOR, live)]).primary, opShowOnly.selector, { operation: opShowOnly }).target;
  const low = cf.lower(opShowOnly, target);
  const showCalls = []; const markerCalls = [];
  const anchor = { GetText: () => ANCHOR, GetClassType: () => 'paragraph' };
  const chart = { GetClassType: () => 'chart' };
  const para = { GetText: () => '', GetClassType: () => 'paragraph', GetAllDrawingObjects: () => [chart] };
  const doc = { GetElementsCount: () => 2, GetElement: i => (i === 0 ? anchor : para) };
  const Api = { GetDocument: () => doc, CreateRGBColor: (r, g, b) => ({ r, g, b }), CreateSolidFill: c => ({ fill: c }), CreateStroke: (w, f) => ({ w, f }) };
  const showStub = fields => { showCalls.push(fields); return { ok: true }; };
  const markerStub = fields => { markerCalls.push(fields); return { ok: true }; };
  const out = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api, __eoGh453BLineChartShowMarkerWrite: showStub, __eoGh453ChartSeriesMarkerWrite: markerStub });
  assert.equal(out.ok, true, JSON.stringify(out));
  assert.deepEqual(JSON.parse(JSON.stringify(showCalls)), [{ chart: 0, show: true }]);
  assert.deepEqual(markerCalls, [], 'the series-marker client is never reached for a markers-only request');
  assert.deepEqual(JSON.parse(JSON.stringify(out.applied)), [{ fn: 'docx.chart.lineChart.showMarker.write/v1', via: 'bridge', ret: 'ok' }]);
  // missing client: the whole command aborts, named, the SAME discipline the series-marker client already uses
  const missing = vm.runInNewContext(`(function(){ ${low.body} })()`, { Api });
  assert.deepEqual(JSON.parse(JSON.stringify(missing)), { ok: false, reason: 'no-docx.chart.lineChart.showMarker.write/v1', applied: [], listed: 0 });
  // combined: markers.show FIRST, then the series-marker call -- both clients invoked, in that order
  const opBoth = planOf({ markers: { show: true }, series: [{ index: 0, marker: { symbol: 'triangle' } }] });
  const targetBoth = cf.resolve(obsGatedBoth([liveChart(0, ANCHOR, live)]).primary, opBoth.selector, { operation: opBoth }).target;
  const lowBoth = cf.lower(opBoth, targetBoth);
  const order = [];
  const showStub2 = fields => { order.push('show'); return { ok: true }; };
  const markerStub2 = fields => { order.push('marker'); return { ok: true }; };
  const outBoth = vm.runInNewContext(`(function(){ ${lowBoth.body} })()`, { Api, __eoGh453BLineChartShowMarkerWrite: showStub2, __eoGh453ChartSeriesMarkerWrite: markerStub2 });
  assert.equal(outBoth.ok, true, JSON.stringify(outBoth));
  assert.deepEqual(order, ['show', 'marker']);
});
