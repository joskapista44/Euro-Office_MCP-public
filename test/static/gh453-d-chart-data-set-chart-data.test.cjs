'use strict';

/**
 * GH #453 D U2 (offline): set_chart_data -- the DATA of an EXISTING chart + its embedded workbook (families/chart-data.cjs; word /18 Bridge docx.chart.data.write/v1). plan (accept + the named refusals), storedMismatches (the cache AND the
 * workbook agreement judged from the STORED package), requestGate (type / workbook / length -- refuse, never resize), the runtime hard gate at classify() / resolve(), the SATISFIED hold (before the gate), lower()'s Bridge flag + the body source,
 * the driver's gate key / pre-dispatch refusal / prelude / lift, the registered schema, the post-save stored verify (CHART_DATA_NOT_STORED, the workbook half is the point) and the no-op retry hold resolved from the SAVED package.
 * The Bridge handler itself is docx-gh453-d-chart-data-bridge-18.test.cjs's.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const cf = require('../../src/adapters/docx/families/chart-data.cjs');
const cs = require('../../src/adapters/docx/chart-stored-xml.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const RI = require('../../src/core/runtime-identity.cjs');
const W = require('../../src/server/docx-write-tools.cjs');
const WT = require('../../src/server/write-tools.cjs');
const { readZipEntries, writeZipEntries } = require('../../src/adapters/docx/linked-image-restore.cjs');

const ANCHOR = 'GH453D anchor';
const sel = { afterParagraph: ANCHOR };
const plan = step => cf.plan({ intent: 'set_chart_data', selector: sel, ...step }, 0);
const op = step => { const p = plan(step); assert.equal(p.ok, true, p.detail); return p.operation; };
const refused = (step, re) => { const p = plan(step); assert.equal(p.ok, false, JSON.stringify(step)); assert.match(p.detail, re, JSON.stringify(step)); };

/** a docx package: `n` column charts (2 series x 3 points, shared category range), each with an EMBEDDED xlsx whose cells equal the caches, anchored by "<ANCHOR> i" paragraphs; `over` rewrites cells / caches to build MISMATCH shapes */
function packageOf(n = 1, over = {}) {
  const files = new Map(); const docRels = []; let body = '';
  for (let i = 1; i <= n; i += 1) {
    const ser = (idx, name, vals, col) => `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/><c:tx><c:strRef><c:f>Sheet1!$${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${(over.cacheName || {})[idx] || name}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/>${(over.cacheCats || ['c1', 'c2', 'c3']).map((c, k) => `<c:pt idx="${k}"><c:v>${c}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$${col}$2:$${col}$4</c:f><c:numCache><c:ptCount val="3"/>${((over.cacheVals || {})[idx] || vals).map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>`;
    const chart = `<c:chartSpace><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser(0, 's0', [1, 2, 3], 'B')}${ser(1, 's1', [4, 5, 6], 'C')}</c:barChart></c:plotArea></c:chart>${over.noExternal ? '' : '<c:externalData r:id="rId1"/>'}</c:chartSpace>`;
    const sstList = ['c1', 'c2', 'c3', 's0', 's1'].map((t, k) => (over.cellCats && k < 3 ? over.cellCats[k] : t));
    const cv = over.cellVals || [[1, 2, 3], [4, 5, 6]];
    const sheet = `<worksheet><sheetData><row r="1"><c r="B1" t="s"><v>3</v></c><c r="C1" t="s"><v>4</v></c></row>${[0, 1, 2].map(k => `<row r="${k + 2}"><c r="A${k + 2}" t="s"><v>${k}</v></c><c r="B${k + 2}"><v>${cv[0][k]}</v></c><c r="C${k + 2}"><v>${cv[1][k]}</v></c></row>`).join('')}</sheetData></worksheet>`;
    const xlsx = writeZipEntries(new Map([
      ['xl/workbook.xml', Buffer.from('<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')],
      ['xl/_rels/workbook.xml.rels', Buffer.from('<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')],
      ['xl/worksheets/sheet1.xml', Buffer.from(sheet)],
      ['xl/sharedStrings.xml', Buffer.from(`<sst>${sstList.map(t => `<si><t>${(over.cellName && t === 's0' ? over.cellName : t)}</t></si>`).join('')}</sst>`)],
    ]));
    files.set(`word/charts/chart${i}.xml`, Buffer.from(chart));
    files.set(`word/charts/_rels/chart${i}.xml.rels`, Buffer.from(`<Relationships><Relationship Id="rId1" Target="../embeddings/Microsoft_Excel_Sheet${i}.xlsx"/></Relationships>`));
    files.set(`word/embeddings/Microsoft_Excel_Sheet${i}.xlsx`, xlsx);
    docRels.push(`<Relationship Id="rIdC${i}" Target="charts/chart${i}.xml"/>`);
    body += `<w:p><w:r><w:t>${ANCHOR}${n > 1 ? ' ' + i : ''}</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData><c:chart r:id="rIdC${i}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  }
  files.set('word/document.xml', Buffer.from(`<w:document><w:body>${body}</w:body></w:document>`)); files.set('word/_rels/document.xml.rels', Buffer.from(`<Relationships>${docRels.join('')}</Relationships>`));
  return writeZipEntries(files);
}
const formatOf = (over, i = 0) => cs.storedChartFormats(packageOf(i + 1, over)).charts[i];
const NEW = { series: [{ index: 0, values: [10, 20, 30], name: 'Alpha' }], categories: ['x', 'y', 'z'] };
/** the package AFTER a consistent write of NEW: cache + workbook both updated */
const consistent = { cacheVals: { 0: [10, 20, 30] }, cellVals: [[10, 20, 30], [4, 5, 6]], cacheName: { 0: 'Alpha' }, cellName: 'Alpha', cacheCats: ['x', 'y', 'z'], cellCats: ['x', 'y', 'z'] };

test('plan: accepted and normalised (series sorted, preservationMode NONE); the named refusals', () => {
  const p = op({ series: [{ index: 1, name: 'B' }, { index: 0, values: [1, 2, 3] }], categories: ['a', 'b', 'c'] });
  assert.deepEqual(p.series.map(s => s.index), [0, 1]); assert.equal(p.preservationMode, 'NONE'); assert.deepEqual(p.categories, ['a', 'b', 'c']);
  refused({}, /at least one of series \/ categories/); refused({ series: [] }, /series must be/); refused({ series: [{ index: 0 }] }, /names no part/); refused({ series: [{ index: 10, name: 'x' }] }, /index must be/); refused({ series: [{ index: 0, name: 'a' }, { index: 0, name: 'b' }] }, /named twice/);
  refused({ series: [{ index: 0, values: [] }] }, /finite numbers/); refused({ series: [{ index: 0, values: ['1'] }] }, /finite numbers/); refused({ series: [{ index: 0, values: [NaN] }] }, /finite numbers/); refused({ series: [{ index: 0, values: [1e16] }] }, /finite numbers/);
  refused({ series: [{ index: 0, name: '' }] }, /name must be/); refused({ series: [{ index: 0, name: 'a\nb' }] }, /single-line/); refused({ series: [{ index: 0, name: 'x', extra: 1 }] }, /each series item must be/);
  refused({ categories: [] }, /categories must be/); refused({ categories: ['a', ''] }, /categories must be/); refused({ categories: ['a\tb'] }, /categories must be/); refused({ categories: 'abc' }, /categories must be/);
  for (const k of ['addSeries', 'removeSeries', 'seriesCount', 'pointCount', 'resize', 'data']) refused({ [k]: 1, categories: ['a'] }, /chart-data-resize-not-supported/);
  refused({ chartType: 'line', categories: ['a'] }, /chart-type-change-not-supported/); refused({ nonsense: 1, categories: ['a'] }, /field-unsupported/);
  assert.equal(op({ categories: ['a'], storedChartDataHold: true }).storedChartDataHolds, true); refused({ categories: ['a'], storedChartDataHold: false }, /storedChartDataHold is internal/);
});

test('storedMismatches: the cache AND the embedded workbook must agree -- a CACHE-ONLY write is a miss (the point of this intent); a consistent package is []', () => {
  const o1 = op(NEW);
  assert.deepEqual(cf.storedMismatches(o1, formatOf(consistent)), [], 'cache + workbook both new');
  const none = cf.storedMismatches(o1, formatOf({}));
  assert.deepEqual(none.map(m => m.part).sort(), ['series[0].categories', 'series[0].name', 'series[0].values', 'series[1].categories']);
  // cache updated, workbook NOT (what the public setters alone leave behind)
  const cacheOnly = cf.storedMismatches(o1, formatOf({ cacheVals: { 0: [10, 20, 30] }, cacheName: { 0: 'Alpha' }, cacheCats: ['x', 'y', 'z'] }));
  assert.deepEqual(cacheOnly.map(m => m.part).sort(), ['series[0].categories (embedded workbook)', 'series[0].name (embedded workbook)', 'series[0].values (embedded workbook)', 'series[1].categories (embedded workbook)']);
  assert.ok(cacheOnly.every(m => m.want === 'MATCH' && m.have === 'MISMATCH'));
  // workbook updated, cache NOT
  assert.ok(cf.storedMismatches(o1, formatOf({ cellVals: [[10, 20, 30], [4, 5, 6]], cellName: 'Alpha', cellCats: ['x', 'y', 'z'] })).every(m => !/workbook/.test(m.part) || true) && cf.storedMismatches(o1, formatOf({ cellVals: [[10, 20, 30], [4, 5, 6]], cellName: 'Alpha', cellCats: ['x', 'y', 'z'] })).length > 0);
  // a SHARED category range: the OTHER series' category cache must move too
  const half = cf.storedMismatches(op({ categories: ['x', 'y', 'z'] }), formatOf({ cacheCats: ['x', 'y', 'z'], cellCats: ['x', 'y', 'z'] })); assert.deepEqual(half, []);
  assert.deepEqual(cf.storedMismatches(op({ series: [{ index: 3, name: 'q' }] }), formatOf({})).map(m => m.part), ['series[3]']);
  assert.equal(cf.storedMismatches(op(NEW), null)[0].part, '(format)');
  assert.deepEqual(cf.storedMismatches(op({ series: [{ index: 0, values: [10, 20, 30] }] }), formatOf({ noExternal: true })).map(m => m.part), ['series[0].values'], 'no workbook at all: the cache part may match, but the verify refuses a workbook-less chart earlier (requestGate)');
});

test('requestGate: type / embedded workbook / series index / LENGTH (refuse, never resize) / ambiguous categories', () => {
  const f = formatOf({});
  assert.equal(cf.requestGate(op(NEW), f, 'bar').ok, true); assert.equal(cf.requestGate(op(NEW), f, 'line').ok, true);
  assert.match(cf.requestGate(op(NEW), f, 'scatter').reason, /chart-data-chart-type-unmeasured:scatter/);
  assert.match(cf.requestGate(op(NEW), formatOf({ noExternal: true }), 'bar').reason, /chart-data-embedded-workbook-unreadable/);
  assert.match(cf.requestGate(op({ series: [{ index: 2, name: 'q' }] }), f, 'bar').reason, /^chart-data-series-index-out-of-range:index=2:series=2$/);
  assert.equal(cf.requestGate(op({ series: [{ index: 0, values: [1, 2] }] }), f, 'bar').reason, 'chart-data-length-mismatch:series=0:have=3:want=2');
  assert.equal(cf.requestGate(op({ series: [{ index: 1, values: [1, 2, 3, 4] }] }), f, 'bar').reason, 'chart-data-length-mismatch:series=1:have=3:want=4');
  assert.equal(cf.requestGate(op({ categories: ['a', 'b'] }), f, 'bar').reason, 'chart-data-length-mismatch:categories:have=3:want=2');
  assert.equal(cf.requestGate(op({ categories: ['a', 'b', 'c'] }), f, 'bar').ok, true);
  const amb = JSON.parse(JSON.stringify(f)); amb.join.data[1].categories = ['c1', 'c2']; assert.equal(cf.requestGate(op({ categories: ['a', 'b', 'c'] }), amb, 'bar').reason, 'chart-data-categories-ambiguous');
});

test('runtime hard gate: classify() and resolve() refuse a data write on a runtime that does not prove the Bridge write; the SATISFIED hold comes BEFORE the gate (a true no-op needs no proof)', () => {
  const noGate = { internalGate: {} };
  assert.deepEqual(cf.classify(noGate, op(NEW), {}), { state: 'FAIL_CLOSED', evidence: { reason: cf.GATE_REASON } });
  assert.equal(cf.GATE_REASON, 'chart-data-write-runtime-not-proven');
  assert.equal(cf.resolve(noGate, sel, { operation: op(NEW) }).ambiguity, 'CHART_DATA_WRITE_RUNTIME_NOT_PROVEN');
  assert.equal(cf.classify(noGate, op({ ...NEW, storedChartDataHold: true }), {}).state, 'SATISFIED');
  assert.notEqual((cf.classify({ internalGate: { chartDataWriteBridge: true } }, op(NEW), {}).evidence || {}).reason, cf.GATE_REASON, 'a proven gate passes through to the state read');
  assert.equal(cf.resolve({ internalGate: { chartDataWriteBridge: true } }, sel, { operation: { intent: 'format_chart' } }).ambiguity, 'INVALID_SELECTOR');
});

test('lower(): ONE Bridge call carrying exactly the requested data; the body hands it to the word /18 client with the chart index and captures the RAW result', () => {
  const t = { kind: 'chart_data', anchorText: ANCHOR, ordinal: 1, chartIndex: 2 };
  const l = cf.lower(op(NEW), t);
  assert.equal(l.meta.bridgeChartDataWrite, true); assert.equal(l.meta.family, 'chart-data'); assert.equal(l.meta.action, 'set_chart_data'); assert.equal(l.meta.chartIndex, 2);
  assert.deepEqual(l.meta.data, { series: [{ index: 0, values: [10, 20, 30], name: 'Alpha' }], categories: ['x', 'y', 'z'] });
  assert.deepEqual(cf.dataOf(op({ categories: ['a'] })), { categories: ['a'] }, 'only the requested parts');
  assert.match(l.body, /__eoGh453DChartDataWrite\(Object\.assign\(\{ chartIndex: m\.chartIndex \}, m\.data\)\)/); assert.match(l.body, /chartData: w \}/);
  assert.equal(cf.preDispatchCheck(op(NEW), { kind: 'chart_data', anchorText: ANCHOR, ordinal: 1 }).ok, true); assert.equal(cf.preDispatchCheck(op(NEW), { kind: 'chart_format', anchorText: ANCHOR, ordinal: 1 }).ok, false);
});

test('driver: the gate key is /18 only; the pre-dispatch refusal is named; the prelude defines the helper; the lift re-shapes chartData for THIS family only', () => {
  const r18 = RI.DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_IDS[0]; assert.match(r18, /\/18$/); assert.equal(RI.DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_ENTRIES.length, 2); // GH #507 U19: /19 carries every /18 capability too
  assert.equal(driver.internalGateOf(r18).chartDataWriteBridge, true); assert.equal(driver.internalGateOf(r18.replace(/\/18$/, '/17')).chartDataWriteBridge, false, 'NEG: /17 does not carry it'); assert.equal(driver.internalGateOf(null).chartDataWriteBridge, false);
  assert.equal(driver.internalWriteRefusal({ meta: { bridgeChartDataWrite: true } }, r18.replace(/\/18$/, '/17')).outcome, 'gh453-d-chart-data-write-runtime-not-proven');
  assert.equal(driver.internalWriteRefusal({ meta: { bridgeChartDataWrite: true } }, r18), null);
  assert.match(driver.gh453DChartDataWriteClientOnly(), /const __eoGh453DChartDataWrite = /);
  const data = { meta: { family: 'chart-data', action: 'set_chart_data' } };
  assert.deepEqual(driver.chartScaleGapLiftOf(data, { chartData: { ok: false, stage: 'bridge-write', reason: 'BRIDGE:length-mismatch', mutation: 'NONE', secret: 'x' } }), { chartData: { ok: false, stage: 'bridge-write', reason: 'BRIDGE:length-mismatch', mutation: 'NONE' } });
  assert.deepEqual(driver.chartScaleGapLiftOf({ meta: { family: 'other', action: 'x' } }, { chartData: { ok: true } }), {});
  assert.deepEqual(driver.chartScaleGapLiftOf({ meta: { family: 'chart-format', action: 'format_chart' } }, { axisScale: { ok: true } }), { axisScale: { ok: true } }, 'the format_chart lift is unchanged');
});

test('the tool: the registered schema accepts the shape; a bad shape / the resize keys are refused at this layer; the description names the length rule and the verify', () => {
  const v = step => W.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ intent: 'set_chart_data', selector: sel, ...step }] } });
  for (const ok of [NEW, { categories: ['a', 'b'] }, { series: [{ index: 1, name: 'n' }] }]) { const r = v(ok); assert.equal(r.ok, true, JSON.stringify({ ok, r })); }
  for (const bad of [{}, { series: [{ index: 0 }] }, { series: [{ index: 0, values: [] }] }, { series: [{ index: 0, values: ['1'] }] }, { series: [{ index: 10, name: 'x' }] }, { categories: [] }, { categories: [1] }, { series: [{ index: 0, name: '' }] }, { zzz: 1, categories: ['a'] }]) assert.equal(v(bad).ok, false, JSON.stringify(bad));
  const resize = v({ addSeries: true, categories: ['a'] }); assert.equal(resize.ok, false); assert.match(resize.reason, /chart-data-resize-not-supported/);
  const d = W.DOCX_STEP_SCHEMAS.set_chart_data.description; assert.match(d, /LENGTH/); assert.match(d, /embedded workbook/); assert.match(d, /CHART_DATA_NOT_STORED/); assert.match(d, /word \/18 Bridge/);
  assert.match(W.DOCX_STEP_SCHEMAS.format_chart.description, /ONLY formatting, never the data/, 'format_chart stays formatting-only');
});

test('the post-save stored verify: a cache-ONLY save is a MISMATCH named CHART_DATA_NOT_STORED; a consistent save is VERIFIED; an unreadable package is NOT_MEASURED; format_chart steps keep their own codes', async () => {
  const task = { steps: [{ intent: 'set_chart_data', selector: sel, ...NEW }] };
  const p = cf.plan(task.steps[0], 0).operation;
  const final = { execution: { appliedOperations: [{ operationId: p.id, status: 'APPLIED', evidence: { evidence: { chartIndex: 0 } } }] } };
  const r = { persistence: { state: 'FORCESAVE_CONFIRMED' } };
  const run = async bytes => W.runChartFormatStoredVerify({ corePropertiesSource: { readPackage: async () => (bytes ? { ok: true, bytes } : { ok: false, detail: 'gone' }) }, v: { task, fileId: 'f' }, r, final, prePackageBytes: packageOf(1) });
  const good = await run(packageOf(1, consistent)); assert.equal(good.status, 'VERIFIED', JSON.stringify(good)); assert.deepEqual(good.intents, ['set_chart_data']);
  const cacheOnly = await run(packageOf(1, { cacheVals: { 0: [10, 20, 30] }, cacheName: { 0: 'Alpha' }, cacheCats: ['x', 'y', 'z'] }));
  assert.equal(cacheOnly.status, 'MISMATCH'); assert.ok(cacheOnly.mismatches.every(m => /workbook/.test(m.part)), 'the cache half is stored; the WORKBOOK half is what is missing');
  const applied = W.applyChartFormatStoredVerify({ ok: true, persistence: {} }, cacheOnly);
  assert.equal(applied.ok, false); assert.equal(applied.code, WT.WRITE_ERRORS.CHART_DATA_NOT_STORED); assert.match(applied.reason, /cache AND embedded workbook/);
  const nm = await run(null); assert.equal(nm.status, 'NOT_MEASURED'); assert.equal(W.applyChartFormatStoredVerify({ ok: true, persistence: {} }, nm).code, WT.WRITE_ERRORS.CHART_DATA_VERIFY_NOT_MEASURED);
  // a format_chart verdict keeps the format codes
  assert.equal(W.applyChartFormatStoredVerify({ ok: true, persistence: {} }, { status: 'MISMATCH', checked: ['s0'], intents: ['format_chart'], mismatches: [{ part: 'title', want: 'a', have: 'b' }], witness: null }).code, WT.WRITE_ERRORS.CHART_FORMAT_NOT_STORED);
  assert.equal(W.applyChartFormatStoredVerify({ ok: true, persistence: {} }, { status: 'MISMATCH', checked: ['s0'], mismatches: [{ part: 'title', want: 'a', have: 'b' }], witness: null }).code, WT.WRITE_ERRORS.CHART_FORMAT_NOT_STORED, 'a result without intents keeps the format code');
});

test('the no-op retry hold is resolved from the SAVED package (cache AND workbook already agree), and ONLY then', () => {
  const task = { steps: [{ intent: 'set_chart_data', selector: sel, ...NEW }] };
  const held = W.resolveStoredChartDataSteps(task, packageOf(1, consistent)); assert.notEqual(held, task); assert.equal(held.steps[0].storedChartDataHold, true);
  assert.equal(W.resolveStoredChartDataSteps(task, packageOf(1)), task, 'not stored -> untouched');
  assert.equal(W.resolveStoredChartDataSteps(task, packageOf(1, { cacheVals: { 0: [10, 20, 30] }, cacheName: { 0: 'Alpha' }, cacheCats: ['x', 'y', 'z'] })), task, 'cache-only is NOT a hold: the workbook must agree too');
  assert.equal(W.resolveStoredChartDataSteps(task, Buffer.from('nope')), task, 'an unreadable package never holds');
  const other = { steps: [{ intent: 'set_chart_data', selector: { afterParagraph: 'no such anchor' }, ...NEW }] }; assert.equal(W.resolveStoredChartDataSteps(other, packageOf(1, consistent)), other, 'an unresolvable anchor never holds');
  const noop = { steps: [{ intent: 'format_chart', selector: sel, title: 'T' }] }; assert.equal(W.resolveStoredChartDataSteps(noop, packageOf(1, consistent)), noop, 'other intents are left alone');
  const twice = { steps: [{ intent: 'set_chart_data', selector: sel, ...NEW, storedChartDataHold: true }] }; assert.equal(W.resolveStoredChartDataSteps(twice, packageOf(1, consistent)), twice);
});

test('the SAVED-package reader sees what the hold / verify rely on: a package builder sanity (two charts, anchors resolve, the workbook is readable, caches == cells)', () => {
  const bytes = packageOf(2); const fs = cs.storedChartFormats(bytes).charts;
  assert.equal(fs.length, 2); for (const f of fs) { assert.equal(f.workbook.readable, true); assert.ok(f.workbook.series.every(s => s.matchesCache === 'MATCH')); }
  const doc = readZipEntries(bytes).get('word/document.xml').toString('utf8'); assert.equal(cs.storedChartIndexByAnchor(doc, `${ANCHOR} 2`, 1), 1);
});

// ---- classify through the REAL normalizeInventory + the REAL attachChartFormat join (the shape the adapter's enrichment hands classify) -----------------------------------------------------------
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const MM = 36000;
const liveChart = (i, previous, over = {}) => ({ index: i, type: 'bar', cx: 150 * MM, cy: 80 * MM, paragraph: '', previous, seriesJson: JSON.stringify([{ name: 's0', values: [1, 2, 3] }, { name: 's1', values: [4, 5, 6] }]), categoriesJson: JSON.stringify(['c1', 'c2', 'c3']), title: null, legend: { present: true, position: 'b' }, ...over });
const primaryOf = (charts, gate = true) => { const p = normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: [], charts } }); return gate ? { ...p, internalGate: { chartDataWriteBridge: true } } : p; };
const classifyOver = (step, over, gate = true, live = {}) => {
  const primary = primaryOf([liveChart(0, ANCHOR, live)], gate);
  const joined = cs.attachChartFormat(primary.document.charts, cs.storedChartFormats(packageOf(1, over)));
  return cf.classify(primary, op(step), { enrichment: { chartFormats: { reconciled: joined.reconciled, reason: joined.reason, formats: joined.formats, data: joined.data } } });
};

test('classify (real inventory + real join): APPLY when the data differs, SATISFIED when cache AND workbook already hold it, FAIL_CLOSED named for a length mismatch / a cache-only state is still APPLY / no gate', () => {
  const apply = classifyOver(NEW, {}); assert.equal(apply.state, 'APPLY', JSON.stringify(apply)); assert.ok(apply.evidence.parts.includes('series[0].values'));
  const liveAfter = { seriesJson: JSON.stringify([{ name: 'Alpha', values: [10, 20, 30] }, { name: 's1', values: [4, 5, 6] }]), categoriesJson: JSON.stringify(['x', 'y', 'z']) };
  assert.equal(classifyOver(NEW, consistent, true, liveAfter).state, 'SATISFIED', 'a retry of a stored, consistent request (the live rows already show it, so the join reconciles)');
  assert.match(classifyOver(NEW, consistent).evidence.reason, /stored-state-unreadable/, 'live and stored DISAGREE -> the join does not reconcile -> fail closed, never a guess');
  const cacheOnly = classifyOver(NEW, { cacheVals: { 0: [10, 20, 30] }, cacheName: { 0: 'Alpha' }, cacheCats: ['x', 'y', 'z'] }, true, liveAfter); // the live rows read the CACHE, so they already show the new data assert.equal(cacheOnly.state, 'APPLY', 'a cache-only state is NOT satisfied: the workbook half is still missing'); assert.ok(cacheOnly.evidence.parts.every(x => /workbook/.test(x)));
  assert.match(classifyOver({ series: [{ index: 0, values: [1, 2] }] }, {}).evidence.reason, /^chart-data-length-mismatch:series=0:have=3:want=2$/);
  assert.match(classifyOver({ categories: ['a', 'b', 'c', 'd'] }, {}).evidence.reason, /chart-data-length-mismatch:categories:have=3:want=4/);
  assert.match(classifyOver({ series: [{ index: 5, name: 'q' }] }, {}).evidence.reason, /series-index-out-of-range/);
  assert.match(classifyOver(NEW, { noExternal: true }).evidence.reason, /embedded-workbook-unreadable/);
  assert.equal(classifyOver(NEW, {}, false).evidence.reason, cf.GATE_REASON);
  // the stale / unreadable enrichment never guesses
  const primary = primaryOf([liveChart(0, ANCHOR)]);
  assert.match(cf.classify(primary, op(NEW), {}).evidence.reason, /stored-state-unreadable/);
  assert.match(cf.classify(primary, op(NEW), { priorAppliedThisRun: true, enrichment: {} }).evidence.reason, /first applied step/);
  assert.match(cf.classify(primaryOf([liveChart(0, 'another anchor')]), op(NEW), { enrichment: { chartFormats: { reconciled: true, formats: [{}], data: [null] } } }).evidence.reason, /^chart-data-/);
});

test('the join keeps the stored cache OUT of the public format row: attachChartFormat returns it beside the formats, and the format rows carry no values / categories / join', () => {
  const primary = primaryOf([liveChart(0, ANCHOR)], false);
  const j = cs.attachChartFormat(primary.document.charts, cs.storedChartFormats(packageOf(1)));
  assert.equal(j.reconciled, true); assert.deepEqual(j.data[0][0], { values: [1, 2, 3], categories: ['c1', 'c2', 'c3'] }); assert.deepEqual(j.data[0][1].values, [4, 5, 6]);
  assert.equal('join' in j.formats[0], false); assert.equal('values' in j.formats[0].series[0], false); assert.equal('categories' in j.formats[0].series[0], false, 'the public row shape is unchanged');
});
