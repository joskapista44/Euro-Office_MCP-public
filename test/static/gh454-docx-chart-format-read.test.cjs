'use strict';

/**
 * GH #454 U2 (offline): read_charts' rows gain `format` -- the plot type detail, the axes, every series' fill / line / marker / data labels / workbook references, the legend, the title and the embedded workbook's
 * agreement with each series' cache -- all from the STORED word/charts/chartN.xml + word/embeddings/*.xlsx (the engine ToJSON has no axis title, reports a stored axis max / min as null and reads only the chart-type
 * element's own c:dLbls, which a series' own c:dLbls overrides: GH #454 U1 LIVE). Every field is null when it is not stored (never a default); the stored list is joined to the live rows by position and RECONCILED.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const cs = require('../../src/adapters/docx/chart-stored-xml.cjs');
const { writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');
const { readOnce, FORMATS } = require('../../src/server/read-tools.cjs');

const pts = arr => `<c:ptCount val="${arr.length}"/>${arr.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}`;
const solid = hex => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const ZERO_LBLS = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>';

/** one series; o.spPr / o.marker / o.dLbls are raw fragments placed where OOXML puts them; o.noFormulas drops the c:f */
function ser(i, name, cats, vals, o = {}) {
  const col = String.fromCharCode(66 + i); const f = (s) => (o.noFormulas ? '' : `<c:f>${s}</c:f>`);
  return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef>${f(`Sheet1!$${col}$1`)}<c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx>${o.spPr || ''}${o.marker || ''}${o.dLbls === undefined ? ZERO_LBLS : o.dLbls}<c:cat><c:strRef>${f(`Sheet1!$A$2:$A$${cats.length + 1}`)}<c:strCache>${pts(cats)}</c:strCache></c:strRef></c:cat><c:val><c:numRef>${f(`Sheet1!$${col}$2:$${col}$${vals.length + 1}`)}<c:numCache><c:formatCode>General</c:formatCode>${pts(vals)}</c:numCache></c:numRef></c:val></c:ser>`;
}
const CATS = ['Q1', 'Q2', 'Q3'];
/** a whole chart part; o.group = the chart-type element's own c:dLbls fragment, o.valAx / o.catAx = extra axis children, o.title / o.legend toggles */
function chartXml(o = {}) {
  const series = o.series || [ser(0, 'Alpha', CATS, [10, 20, 30], { spPr: `<c:spPr>${solid('C00000')}<a:ln w="12700" cap="flat">${solid('000000')}<a:prstDash val="dash"/></a:ln></c:spPr>` }), ser(1, 'Beta', CATS, [1, 2, 3], {})];
  return `<c:chartSpace><c:chart>${o.noTitle ? '' : `<c:title><c:tx><c:rich><a:p><a:r><a:t>${o.title || 'Main'}</a:t></a:r></a:p></c:rich></c:tx></c:title>`}<c:autoTitleDeleted val="${o.noTitle ? 1 : 0}"/><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series.join('')}${o.group === undefined ? '' : o.group}<c:gapWidth val="219"/><c:overlap val="-26"/><c:axId val="10"/><c:axId val="20"/></c:barChart><c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/>${o.max === undefined ? '' : `<c:max val="${o.max}"/><c:min val="${o.min}"/>`}</c:scaling><c:delete val="${o.deleteVal ? 1 : 0}"/><c:axPos val="l"/><c:majorGridlines/><c:title><c:tx><c:rich><a:p><a:r><a:t>Vertical</a:t></a:r></a:p></c:rich></c:tx></c:title><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossBetween val="between"/>${o.majorUnit === undefined ? '' : `<c:majorUnit val="${o.majorUnit}"/>`}</c:valAx></c:plotArea>${o.noLegend ? '' : '<c:legend><c:legendPos val="b"/></c:legend>'}</c:chart>${o.noExternal ? '' : '<c:externalData r:id="rId1"/>'}</c:chartSpace>`;
}
const SST = '<sst><si><t>Q1</t></si><si><t>Q2</t></si><si><t>Q3</t></si><si><t>Alpha</t></si><si><t>Beta</t></si></sst>';
const sheetXml = vals => `<worksheet><sheetData><row r="1"><c r="B1" t="s"><v>3</v></c><c r="C1" t="s"><v>4</v></c></row><row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2"><v>${vals[0]}</v></c><c r="C2"><v>1</v></c></row><row r="3"><c r="A3" t="s"><v>1</v></c><c r="B3"><v>${vals[1]}</v></c><c r="C3"><v>2</v></c></row><row r="4"><c r="A4" t="s"><v>2</v></c><c r="B4"><v>${vals[2]}</v></c><c r="C4"><v>3</v></c></row></sheetData></worksheet>`;
const xlsx = vals => writeZipEntries(new Map([['xl/workbook.xml', Buffer.from('<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')], ['xl/_rels/workbook.xml.rels', Buffer.from('<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')], ['xl/sharedStrings.xml', Buffer.from(SST)], ['xl/worksheets/sheet1.xml', Buffer.from(sheetXml(vals))]]));

/** a docx package with the given charts in BODY order: [{ xml, workbook (Buffer | null | 'missing') }] */
function pkgOf(charts) {
  const e = new Map(); const docRels = []; let body = '';
  charts.forEach((c, i) => {
    const n = i + 1; e.set(`word/charts/chart${n}.xml`, Buffer.from(c.xml)); docRels.push(`<Relationship Id="rId${100 + n}" Type="x/chart" Target="charts/chart${n}.xml"/>`); body += `<w:p><w:r><w:drawing><c:chart r:id="rId${100 + n}"/></w:drawing></w:r></w:p>`;
    if (c.workbook !== undefined) { e.set(`word/charts/_rels/chart${n}.xml.rels`, Buffer.from(`<Relationships><Relationship Id="rId1" Target="../embeddings/Microsoft_Excel_Sheet${n}.xlsx"/></Relationships>`)); if (c.workbook !== 'missing' && c.workbook !== null) e.set(`word/embeddings/Microsoft_Excel_Sheet${n}.xlsx`, c.workbook); }
  });
  e.set('word/document.xml', Buffer.from(`<w:document><w:body>${body}</w:body></w:document>`)); e.set('word/_rels/document.xml.rels', Buffer.from(`<Relationships>${docRels.join('')}</Relationships>`));
  return writeZipEntries(e);
}
const one = (o, wb = xlsx([10, 20, 30])) => cs.storedChartFormats(pkgOf([{ xml: chartXml(o), workbook: wb }])).charts[0];

// ---- plot + axes + legend + title -------------------------------------------------------------------------------------

test('format.plot / axes / legend / title: the stored plot detail and every axis field; min / max / majorUnit are null when NOT stored, and the stored numbers when they are', () => {
  const a = one({});
  assert.deepEqual({ type: a.plot.type, barDir: a.plot.barDir, grouping: a.plot.grouping, gapWidth: a.plot.gapWidth, overlap: a.plot.overlap, varyColors: a.plot.varyColors }, { type: 'bar', barDir: 'col', grouping: 'clustered', gapWidth: 219, overlap: -26, varyColors: false });
  const val = a.axes.find(x => x.kind === 'val'); const cat = a.axes.find(x => x.kind === 'cat');
  assert.equal(val.title, 'Vertical'); assert.equal(val.numFmt, '#,##0'); assert.equal(val.numFmtSourceLinked, false); assert.equal(val.majorGridlines, true); assert.equal(val.deleted, false); assert.equal(val.position, 'l');
  assert.equal(val.min, null); assert.equal(val.max, null); assert.equal(val.majorUnit, null, 'not stored -> null, never a default');
  assert.equal(cat.title, null); assert.equal(cat.numFmt, null); assert.equal(cat.majorGridlines, false);
  assert.deepEqual(a.legend, { position: 'b', overlay: null }); assert.deepEqual(a.title, { text: 'Main' }); assert.equal(a.autoTitleDeleted, false);
  const b = one({ max: 1200, min: 0, majorUnit: 200, deleteVal: true, noTitle: true, noLegend: true }); const v2 = b.axes.find(x => x.kind === 'val');
  assert.equal(v2.max, 1200); assert.equal(v2.min, 0); assert.equal(v2.majorUnit, 200); assert.equal(v2.deleted, true); assert.equal(b.title, null); assert.equal(b.legend, null); assert.equal(b.autoTitleDeleted, true);
});

test('format.plot: a combo chart lists every plot type, an empty / garbage part reads as all-null, never throws', () => {
  const combo = cs.storedChartFacts('<c:chartSpace><c:chart><c:plotArea><c:barChart><c:barDir val="col"/></c:barChart><c:lineChart><c:grouping val="standard"/></c:lineChart></c:plotArea></c:chart></c:chartSpace>');
  assert.deepEqual(combo.plot.types, ['bar', 'line']); assert.equal(combo.plot.type, 'bar');
  const none = cs.storedChartFacts('not xml at all');
  assert.equal(none.plot.type, null); assert.deepEqual(none.axes, []); assert.deepEqual(none.series, []); assert.equal(none.legend, null); assert.equal(none.title, null); assert.equal(none.plot.gapWidth, null);
});

// ---- series ---------------------------------------------------------------------------------------------------------------

test('format.series: fill kind + colour, line width / dash / own fill, marker, ref formulas; a fill that is ONLY inside the a:ln is NOT the series fill; no spPr / no fill -> null', () => {
  const a = one({});
  assert.deepEqual(a.series[0].fill, { kind: 'solid', color: 'C00000' }); assert.equal(a.series[0].line.widthEmu, 12700); assert.equal(a.series[0].line.dash, 'dash'); assert.deepEqual(a.series[0].line.fill, { kind: 'solid', color: '000000' });
  assert.equal(a.series[1].fill, null, 'no c:spPr -> null, not a guessed colour'); assert.equal(a.series[1].line, null);
  assert.deepEqual(a.series[0].ref, { name: 'Sheet1!$B$1', cat: 'Sheet1!$A$2:$A$4', val: 'Sheet1!$B$2:$B$4' }); assert.equal(a.series[0].name, 'Alpha');
  const lineOnly = one({ series: [ser(0, 'A', CATS, [1, 2, 3], { spPr: `<c:spPr><a:ln w="9525">${solid('FF0000')}</a:ln></c:spPr>` })] });
  assert.equal(lineOnly.series[0].fill, null, 'the red is the LINE colour'); assert.equal(lineOnly.series[0].line.fill.color, 'FF0000');
});

test('format.series: fill kinds -- scheme colour, noFill, gradient, pattern, picture', () => {
  const f = frag => cs.fillOf(`<c:spPr>${frag}</c:spPr>`);
  assert.deepEqual(f('<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>'), { kind: 'solid', color: 'scheme:accent1' });
  assert.deepEqual(f('<a:noFill/>'), { kind: 'none', color: null });
  assert.deepEqual(f('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs></a:gsLst></a:gradFill>'), { kind: 'gradient', color: '112233' });
  assert.equal(f('<a:pattFill prst="pct5"/>').kind, 'pattern'); assert.equal(f('<a:blipFill/>').kind, 'picture'); assert.equal(f('<a:effectLst/>'), null);
});

test('format.series: the marker (symbol / size / its own fill) is read from the marker, never taken as the series fill -- even when it comes BEFORE the series spPr', () => {
  const mk = '<c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr>' + solid('00B050') + '</c:spPr></c:marker>';
  const a = one({ series: [ser(0, 'A', CATS, [1, 2, 3], { marker: mk, spPr: `<c:spPr>${solid('C00000')}</c:spPr>` })] });
  assert.deepEqual(a.series[0].fill, { kind: 'solid', color: 'C00000' }); assert.equal(a.series[0].marker.symbol, 'circle'); assert.equal(a.series[0].marker.size, 7); assert.deepEqual(a.series[0].marker.fill, { kind: 'solid', color: '00B050' });
  const before = one({ series: [`<c:ser><c:idx val="0"/><c:order val="0"/>${mk}<c:spPr>${solid('C00000')}</c:spPr></c:ser>`] });
  assert.equal(before.series[0].fill.color, 'C00000'); assert.equal(before.series[0].marker.fill.color, '00B050');
});

// ---- data labels: both levels + the effective one ---------------------------------------------------------------------------

test('format.series.dataLabels: the series\' OWN c:dLbls overrides the chart-type element\'s -- the GH #454 U1 live finding (stored showVal 0 at series level, true at group level)', () => {
  const group = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>';
  const a = one({ group });
  const d = a.series[0].dataLabels;
  assert.equal(d.showVal, false, 'effective = the series\' own all-0 dLbls'); assert.equal(d.source, 'series'); assert.equal(d.series.showVal, false); assert.equal(d.group.showVal, true);
  assert.equal(a.plot.groupDataLabels.showVal, true);
  const inherit = one({ group, series: [ser(0, 'A', CATS, [1, 2, 3], { dLbls: '' })] }).series[0].dataLabels;
  assert.equal(inherit.showVal, true); assert.equal(inherit.source, 'group'); assert.equal(inherit.series, null);
  const none = one({ series: [ser(0, 'A', CATS, [1, 2, 3], { dLbls: '' })] }).series[0].dataLabels;
  assert.equal(none.showVal, null); assert.equal(none.source, 'none'); assert.equal(none.group, null);
});

test('format.series.dataLabels: a labels block that is deleted is effectively off; numFmt / position are read; a bare <c:showVal/> is the schema default true', () => {
  const del = one({ series: [ser(0, 'A', CATS, [1, 2, 3], { dLbls: '<c:dLbls><c:delete val="1"/></c:dLbls>' })] }).series[0].dataLabels;
  assert.equal(del.showVal, false); assert.equal(del.source, 'series');
  const rich = one({ series: [ser(0, 'A', CATS, [1, 2, 3], { dLbls: '<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:dLblPos val="outEnd"/><c:showVal/><c:showCatName val="0"/></c:dLbls>' })] }).series[0].dataLabels;
  assert.equal(rich.showVal, true); assert.equal(rich.position, 'outEnd'); assert.deepEqual(rich.numFmt, { formatCode: '#,##0', sourceLinked: false });
});

// ---- the embedded workbook -----------------------------------------------------------------------------------------------

test('format.workbook: a faithful workbook MATCHES every series (name, categories, values) through the c:f formulas; a changed cell is a MISMATCH on exactly that series', () => {
  const ok = one({}).workbook;
  assert.equal(ok.readable, true); assert.deepEqual(ok.sheets, ['Sheet1']); assert.deepEqual(ok.series.map(s => s.matchesCache), ['MATCH', 'MATCH']); assert.equal(ok.part, 'word/embeddings/Microsoft_Excel_Sheet1.xlsx');
  assert.deepEqual(ok.series[0], { index: 0, matchesCache: 'MATCH', name: 'MATCH', categories: 'MATCH', values: 'MATCH' });
  const bad = one({}, xlsx([10, 21, 30])).workbook;
  assert.equal(bad.series[0].matchesCache, 'MISMATCH'); assert.equal(bad.series[0].values, 'MISMATCH'); assert.equal(bad.series[0].categories, 'MATCH'); assert.equal(bad.series[1].matchesCache, 'MATCH');
  assert.equal(one({}, xlsx([10, 21, 30])).series[0].matchesCache, 'MISMATCH', 'the per-series verdict is also on the series row');
});

test('format.workbook: no externalData -> null; a missing / unreadable workbook part -> readable false with a NAMED reason and NOT-RESOLVABLE (never MATCH); a series with no formulas -> NOT-RESOLVABLE', () => {
  assert.equal(one({ noExternal: true }, undefined).workbook, null);
  const missing = one({}, 'missing').workbook; assert.equal(missing.readable, false); assert.equal(missing.reason, 'workbook-part-missing'); assert.ok(missing.series.every(s => s.matchesCache === 'NOT-RESOLVABLE'));
  const notZip = one({}, Buffer.from('not a zip')).workbook; assert.equal(notZip.readable, false); assert.equal(notZip.reason, 'workbook-not-a-zip');
  const noF = one({ series: [ser(0, 'A', CATS, [10, 20, 30], { noFormulas: true })] }).workbook; assert.equal(noF.series[0].matchesCache, 'NOT-RESOLVABLE');
});

// ---- the join --------------------------------------------------------------------------------------------------------------

const liveRow = (over = {}) => ({ index: 0, series: [{ name: 'Alpha', values: [10, 20, 30] }, { name: 'Beta', values: [1, 2, 3] }], categories: CATS, title: 'Main', ...over });
const stored = (...xs) => cs.storedChartFormats(pkgOf(xs.map(x => ({ xml: chartXml(x), workbook: xlsx([10, 20, 30]) }))));

test('attachChartFormat: a reconciled join returns one format per chart WITHOUT the internal join keys', () => {
  const r = cs.attachChartFormat([liveRow()], stored({}));
  assert.equal(r.reconciled, true); assert.equal(r.formats.length, 1); assert.equal(r.formats[0].plot.type, 'bar'); assert.equal(r.formats[0].join, undefined);
});

test('attachChartFormat: count, series count, series names, categories and a readable title each break the join with ONE named reason (no partial join)', () => {
  const s = stored({});
  assert.match(cs.attachChartFormat([liveRow(), liveRow()], s).reason, /^chart-count-differs:live=2:stored=1$/);
  assert.match(cs.attachChartFormat([liveRow({ series: [{ name: 'Alpha', values: [] }] })], s).reason, /^chart-0-series-count-differs/);
  assert.match(cs.attachChartFormat([liveRow({ series: [{ name: 'Alpha', values: [] }, { name: 'Other', values: [] }] })], s).reason, /^chart-0-series-names-differ$/);
  assert.match(cs.attachChartFormat([liveRow({ categories: ['x'] })], s).reason, /^chart-0-categories-differ$/);
  assert.match(cs.attachChartFormat([liveRow({ title: 'Another' })], s).reason, /^chart-0-title-differs$/);
  assert.match(cs.attachChartFormat([liveRow({ title: null })], s).reason, /^chart-0-title-differs$/);
  for (const r of [cs.attachChartFormat([liveRow({ title: 'Another' })], s)]) { assert.equal(r.reconciled, false); assert.equal(r.formats, null); }
});

test('attachChartFormat: an UNOBSERVABLE live title does not break the join; a live series gap leaves that row null (the stored format is not attached to an unreconciled row); a chart with its own gap keeps it', () => {
  const s = stored({});
  assert.equal(cs.attachChartFormat([liveRow({ title: 'UNOBSERVABLE:title-sources-disagree' })], s).reconciled, true);
  const gapped = cs.attachChartFormat([liveRow({ series: 'UNOBSERVABLE:chart-json-unparsable' })], s); assert.equal(gapped.reconciled, true); assert.equal(gapped.formats[0], null);
  const own = cs.attachChartFormat([liveRow()], { charts: ['UNOBSERVABLE:chart-format-chart-part-missing:word/charts/chart9.xml'] }); assert.equal(own.reconciled, true); assert.match(own.formats[0], /chart-part-missing/);
  assert.equal(cs.attachChartFormat(null, s).reason, 'live-charts-unreadable'); assert.equal(cs.attachChartFormat([liveRow()], { gap: 'UNOBSERVABLE:x' }).reason, 'UNOBSERVABLE:x');
});

// ---- GH #453 U3: scatter charts carry no live categories (LIVE finding, internal trackerdb9) -------------------------------

/** a minimal scatter chart part: 2 series, each its own c:xVal (no c:cat exists on a scatter series at all) */
function scatterChartXml() {
  const one = (i, name, xs, ys) => { const col = String.fromCharCode(66 + i); return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${col}$1</c:f><c:strCache>${pts([name])}</c:strCache></c:strRef></c:tx><c:xVal><c:numRef><c:f>Sheet1!$B$1:$D$1</c:f><c:numCache>${pts(xs)}</c:numCache></c:numRef></c:xVal><c:yVal><c:numRef><c:f>Sheet1!$${col}$2:$${col}$4</c:f><c:numCache>${pts(ys)}</c:numCache></c:numRef></c:yVal></c:ser>`; };
  return `<c:chartSpace><c:chart><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${one(0, 'Alpha', ['c1', 'c2', 'c3'], [10, 20, 30])}${one(1, 'Beta', ['c1', 'c2', 'c3'], [1, 2, 3])}<c:axId val="10"/><c:axId val="20"/></c:scatterChart></c:plotArea></c:chart></c:chartSpace>`;
}
const scatterLiveRow = (over = {}) => ({ index: 0, series: [{ name: 'Alpha', values: [10, 20, 30] }, { name: 'Beta', values: [1, 2, 3] }], categories: [], title: null, ...over });

test('attachChartFormat: a scatter plot (stored side) reconciles even though its live categories is structurally [] while the stored join categories (the c:xVal fallback) is not -- series name/count still matter', () => {
  const s = cs.storedChartFormats(pkgOf([{ xml: scatterChartXml() }]));
  assert.equal(s.charts[0].plot.type, 'scatter'); assert.deepEqual(s.charts[0].join.categories, ['c1', 'c2', 'c3']); // the stored side DOES carry non-empty categories via the c:xVal fallback
  const r = cs.attachChartFormat([scatterLiveRow()], s);
  assert.equal(r.reconciled, true, r.reason); assert.equal(r.formats[0].plot.type, 'scatter');
  // a mismatch that is NOT the structural categories gap still breaks the join on a scatter chart
  assert.match(cs.attachChartFormat([scatterLiveRow({ series: [{ name: 'Alpha', values: [10, 20, 30] }, { name: 'Other', values: [1, 2, 3] }] })], s).reason, /^chart-0-series-names-differ$/);
});

test('attachChartFormat: a NON-scatter plot still breaks on a categories mismatch (RED CONTROL for the scatter carve-out: the carve-out must not widen past `scatter`)', () => {
  const s = stored({});
  assert.equal(s.charts[0].plot.type, 'bar');
  assert.match(cs.attachChartFormat([liveRow({ categories: ['x'] })], s).reason, /^chart-0-categories-differ$/);
});

test('storedChartFormats: the chart order is the BODY order (document.xml), not the part-file order; a package that is not a zip / has no document.xml is one named gap', () => {
  const e = new Map(); e.set('word/charts/chart1.xml', Buffer.from(chartXml({ title: 'First part' }))); e.set('word/charts/chart2.xml', Buffer.from(chartXml({ title: 'Second part' })));
  e.set('word/document.xml', Buffer.from('<w:body><w:p><c:chart r:id="rId2"/></w:p><w:p><c:chart r:id="rId1"/></w:p></w:body>')); e.set('word/_rels/document.xml.rels', Buffer.from('<Relationships><Relationship Id="rId1" Target="charts/chart1.xml"/><Relationship Id="rId2" Target="charts/chart2.xml"/></Relationships>'));
  assert.deepEqual(cs.storedChartFormats(writeZipEntries(e)).charts.map(c => c.title.text), ['Second part', 'First part']);
  assert.match(cs.storedChartFormats(Buffer.from('nope')).gap, /not-a-zip/); assert.match(cs.storedChartFormats(writeZipEntries(new Map([['x', Buffer.from('1')]]))).gap, /document-xml-missing/);
});

// ---- the real pipeline -----------------------------------------------------------------------------------------------------

const rawChart = (over = {}) => ({ index: 0, type: 'bar', cx: 5400000, cy: 3000000, paragraph: 'anchor', previous: null, seriesJson: JSON.stringify([{ name: 'Alpha', values: [10, 20, 30] }, { name: 'Beta', values: [1, 2, 3] }]), categoriesJson: JSON.stringify(CATS), title: 'Main', legend: { present: true, position: 'b' }, ...over });
async function readCharts(charts, source) {
  const bound = { readLive: async () => ({ ok: true, payload: { html: '<p>anchor</p>', document: { shapes: [], charts } } }) };
  const r = await readOnce(FORMATS.docx, bound, { fileId: '1', operation: 'read_charts' }, 'docx', source);
  assert.equal(r.ok, true, JSON.stringify(r));
  return r.result;
}

test('read_charts (real pipeline): each row carries `format` from the stored package; the earlier fields are untouched', async () => {
  const res = await readCharts([rawChart()], { readPackage: async () => ({ ok: true, bytes: pkgOf([{ xml: chartXml({ max: 1200, min: 0 }), workbook: xlsx([10, 20, 30]) }]) }) });
  const row = res.charts[0];
  assert.equal(row.type, 'bar'); assert.equal(row.title, 'Main'); assert.deepEqual(row.legend, { present: true, position: 'b' }); assert.equal(row.series[0].name, 'Alpha'); assert.equal(row.widthEmu, 5400000);
  assert.equal(row.format.plot.gapWidth, 219); assert.equal(row.format.axes.find(a => a.kind === 'val').max, 1200); assert.equal(row.format.series[0].fill.color, 'C00000'); assert.equal(row.format.workbook.series[0].matchesCache, 'MATCH');
});

test('read_charts: no package source / a failed read / an unreconciled join -> `format` is ONE named gap on every row (the live fields still returned)', async () => {
  const a = await readCharts([rawChart(), rawChart({ index: 1 })], null);
  assert.match(String(a.charts[0].format), /^UNOBSERVABLE:chart-format-stored-read-unavailable:no-broker-package-source$/); assert.equal(a.charts[1].format, a.charts[0].format); assert.equal(a.charts[0].series[0].name, 'Alpha');
  const failed = await readCharts([rawChart()], { readPackage: async () => ({ ok: false, detail: 'denied' }) }); assert.match(String(failed.charts[0].format), /stored-read-unavailable:denied/);
  const threw = await readCharts([rawChart()], { readPackage: async () => { throw new Error('boom'); } }); assert.match(String(threw.charts[0].format), /zip read threw: boom/);
  const un = await readCharts([rawChart({ title: 'Wrong title' })], { readPackage: async () => ({ ok: true, bytes: pkgOf([{ xml: chartXml({}), workbook: xlsx([10, 20, 30]) }]) }) });
  assert.match(String(un.charts[0].format), /^UNOBSERVABLE:chart-format-stored-join-unreconciled:chart-0-title-differs$/); assert.equal(un.charts[0].title, 'Wrong title');
});

test('the tool description says it: `format`, that the engine ToJSON lacks the axis title and reads only the chart-type c:dLbls, that a gap is named and nothing is a default', () => {
  // R2: the docx_read operation catalogue moved verbatim from read-tools.cjs to docx-read-contract.cjs (its entries now one level shallower)
  const src = require('node:fs').readFileSync(require.resolve('../../src/server/docx-read-contract.cjs'), 'utf8');
  const line = src.split('\n').find(l => l.startsWith('  read_charts: { status: STATUS.ACCEPTED, args: {}, evidence'));
  assert.match(line, /GH #454 U2/); assert.match(line, /`format`/); assert.match(line, /series\\' own c:dLbls overrides/); assert.match(line, /null when not stored/); assert.match(line, /ONE named UNOBSERVABLE gap/);
});
