'use strict';

const { norm } = require('../inventory.cjs');
const { pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { chartRows } = require('./chart-insert.cjs');
const { shapeRows } = require('./shape-insert.cjs');
const { imageRows } = require('./image.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { planSelector, chainFinderSource } = require('./drawing-resolve.cjs');
const { targetRow, chartTypeGate, chartKey } = require('./chart-format.cjs');

/**
 * DOCX `chart-data` family (GH #453 D U2, NEW_CAPABILITY): set_chart_data -- the DATA of an EXISTING native chart: series VALUES, series NAMES and the CATEGORY labels, written so the SAVED chart cache AND the SAVED embedded workbook
 * (word/embeddings/*.xlsx) AGREE. format_chart refuses chart data by name ("NEVER the chart's data": the engine's public setters write the cache but NOT the workbook -- GH #453 U1 LIVE, workbook matchesCache MISMATCH); this is the
 * separate, Bridge-routed intent that closes that gap, so format_chart's own contract stays untouched.
 *
 * THE CONTRACT IS THE GH #453 D TECHNIQUE PROBE (prod DS, 6/6 STORED_CONSISTENT, P4 route (c)): the word /18 Bridge capability docx.chart.data.write/v1 calls the public ApiChart setters (SetSeriaValues / SetSeriaName /
 * SetCategoryName) and then rebuilds the embedded workbook from that cache with ONE chart-space getXLSXFromCache() / setXLSX(<its return>) pair. Without /18 a request is refused by name (chart-data-write-runtime-not-proven), never
 * falling back to a cache-only write that would leave the workbook behind.
 *
 * REQUEST (addressed by the SAME { afterParagraph, ordinal? } chain walk as resize_chart / format_chart):
 *     series      [{ index, values?: number[], name?: string }]   values REPLACE the series' point values (same COUNT -- a request never resizes the data); name replaces the series name
 *     categories  string[]                                          replaces the category labels (same COUNT, shared by every series)
 * REFUSED BY NAME, nothing written: a values array / categories array whose LENGTH differs from the stored point / category count (chart-data-length-mismatch -- no resize: the engine's resize behaviour is not measured and a data write must
 * never change the shape of the data), a series index the chart does not have, adding / removing a series, a chart type outside the measured set (column / line), a chart with no readable embedded workbook, a pending-revision target.
 *
 * THE VERIFY is the STORED package after the save (docx-write-tools.cjs runChartFormatStoredVerify, the GH #454 reader): for every requested part the stored CACHE equals the request AND the embedded WORKBOOK cell agrees with that cache
 * (format.workbook.series[i] name / categories / values === 'MATCH') -- the workbook agreement is the whole point of this intent.
 */

const INTENTS = Object.freeze(['set_chart_data']);
const MAX_SERIES_INDEX = 9;
const MAX_POINTS = 1000;
const MAX_TEXT = 200;
const MAX_ABS = 1e15;
const PLAIN_TEXT_RE = /^[^\r\n\t]*$/;
const TOP_KEYS = ['intent', 'id', 'dependsOn', 'selector', 'series', 'categories', 'storedChartDataHold'];
const REFUSAL = Object.freeze({
  RESIZE: 'chart-data-resize-not-supported (a request never changes the NUMBER of series, points or categories -- adding / removing a series or a point is not offered; nothing is written)',
  CHART_TYPE: 'chart-type-change-not-supported (nothing is written)',
});
const RESIZE_KEYS = ['addSeries', 'removeSeries', 'seriesCount', 'pointCount', 'resize', 'data'];

const plainKeys = (o, allowed) => !!o && typeof o === 'object' && !Array.isArray(o) && Object.keys(o).every(k => allowed.includes(k));
const isText = v => typeof v === 'string' && !!norm(v) && v.length <= MAX_TEXT && PLAIN_TEXT_RE.test(v);
const isNum = v => typeof v === 'number' && Number.isFinite(v) && Math.abs(v) <= MAX_ABS;

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a chart-data intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  const bad = d => ({ ok: false, detail: `step ${index} (set_chart_data): ${d}` });
  for (const k of Object.keys(step)) {
    if (RESIZE_KEYS.includes(k)) return bad(REFUSAL.RESIZE);
    if (k === 'chartType' || k === 'type') return bad(REFUSAL.CHART_TYPE);
    if (!TOP_KEYS.includes(k)) return { ok: false, detail: `field-unsupported: step ${index} (set_chart_data).${k}` };
  }
  const op = { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'NONE', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  let parts = 0;
  if (step.series !== undefined) {
    if (!Array.isArray(step.series) || step.series.length < 1 || step.series.length > MAX_SERIES_INDEX + 1) return bad(`series must be 1..${MAX_SERIES_INDEX + 1} items { index, values?, name? }`);
    const seen = new Set(); const out = [];
    for (const s of step.series) {
      if (!plainKeys(s, ['index', 'values', 'name'])) return bad('each series item must be { index, values?, name? }');
      if (!Number.isInteger(s.index) || s.index < 0 || s.index > MAX_SERIES_INDEX) return bad(`series.index must be an integer 0..${MAX_SERIES_INDEX}`);
      if (seen.has(s.index)) return bad(`series.index ${s.index} is named twice`);
      seen.add(s.index);
      if (s.values === undefined && s.name === undefined) return bad(`series ${s.index} names no part (values / name)`);
      const item = { index: s.index };
      if (s.values !== undefined) {
        if (!Array.isArray(s.values) || s.values.length < 1 || s.values.length > MAX_POINTS || !s.values.every(isNum)) return bad(`series ${s.index}.values must be 1..${MAX_POINTS} finite numbers (|n| <= ${MAX_ABS})`);
        item.values = s.values.slice();
      }
      if (s.name !== undefined) { if (!isText(s.name)) return bad(`series ${s.index}.name must be a non-empty single-line string of at most ${MAX_TEXT} characters`); item.name = s.name; }
      out.push(item);
    }
    op.series = out.sort((a, b) => a.index - b.index); parts += 1;
  }
  if (step.categories !== undefined) {
    if (!Array.isArray(step.categories) || step.categories.length < 1 || step.categories.length > MAX_POINTS || !step.categories.every(isText)) return bad(`categories must be 1..${MAX_POINTS} non-empty single-line strings of at most ${MAX_TEXT} characters`);
    op.categories = step.categories.slice(); parts += 1;
  }
  if (parts === 0) return bad('at least one of series / categories is required');
  // storedChartDataHold is internal-only (set ONLY by docx-write-tools.cjs from the SAVED package) -- a caller-supplied value is a named refusal, never silently ignored
  if (step.storedChartDataHold !== undefined) { if (step.storedChartDataHold !== true) return bad('storedChartDataHold is internal'); op.storedChartDataHolds = true; }
  return { ok: true, operation: op };
}

// ---- the stored format judgement (pure: classify before, the post-save verify after) -------------------------------------------------------------------------------

const sameNum = (a, b) => typeof a === 'number' && typeof b === 'number' && a === b;
/**
 * The requested parts that the STORED format does NOT yet hold -> [{ part, want, have }]; [] = every requested part is stored AND the embedded workbook agrees with the cache (SATISFIED, or the stored verify's PASS).
 * A part is judged TWICE: the stored cache equals the request, and the workbook's own per-series agreement status for that part is 'MATCH' -- a cache-only write fails the second.
 */
function storedMismatches(op, format) {
  const out = []; const miss = (part, want, have) => out.push({ part, want, have: have === undefined ? null : have });
  if (!format || typeof format !== 'object') return [{ part: '(format)', want: 'readable', have: null }];
  const wb = format.workbook && format.workbook.readable === true && Array.isArray(format.workbook.series) ? format.workbook : null;
  const wbStatus = (i, key) => (wb && wb.series[i] ? wb.series[i][key] : null);
  const cacheOf = i => (format.join && Array.isArray(format.join.data) && format.join.data[i] ? format.join.data[i] : {});
  for (const s of op.series || []) {
    const row = Array.isArray(format.series) ? format.series[s.index] : null;
    if (!row) { miss(`series[${s.index}]`, 'present', null); continue; }
    if (s.values !== undefined) {
      const have = Array.isArray(cacheOf(s.index).values) ? cacheOf(s.index).values : null;
      if (!have || have.length !== s.values.length || !s.values.every((v, k) => sameNum(have[k], v))) miss(`series[${s.index}].values`, s.values, have);
      else if (wbStatus(s.index, 'values') !== 'MATCH') miss(`series[${s.index}].values (embedded workbook)`, 'MATCH', wbStatus(s.index, 'values'));
    }
    if (s.name !== undefined) {
      if (row.name !== s.name) miss(`series[${s.index}].name`, s.name, row.name);
      else if (wbStatus(s.index, 'name') !== 'MATCH') miss(`series[${s.index}].name (embedded workbook)`, 'MATCH', wbStatus(s.index, 'name'));
    }
  }
  if (op.categories !== undefined) {
    const rows = Array.isArray(format.series) ? format.series : [];
    if (rows.length === 0) miss('categories', op.categories, null);
    rows.forEach((row, i) => {
      const have = Array.isArray(cacheOf(i).categories) ? cacheOf(i).categories : null;
      if (!have || have.length !== op.categories.length || !op.categories.every((c, k) => have[k] === c)) miss(`series[${i}].categories`, op.categories, have);
      else if (wbStatus(i, 'categories') !== 'MATCH') miss(`series[${i}].categories (embedded workbook)`, 'MATCH', wbStatus(i, 'categories'));
    });
  }
  return out;
}

/** the request's shape against the STORED data: a series index must exist, a values array keeps the stored point count, categories keep the shared category count -- a request never resizes */
function requestGate(op, format, kind) {
  if (kind !== 'bar' && kind !== 'line') return { ok: false, reason: `chart-data-chart-type-unmeasured:${kind}` };
  if (!format.workbook || format.workbook.readable !== true) return { ok: false, reason: `chart-data-embedded-workbook-unreadable:${format.workbook ? (format.workbook.reason || 'unreadable') : 'no-embedded-workbook'}` };
  const rows = Array.isArray(format.series) ? format.series : [];
  for (const s of op.series || []) {
    const row = rows[s.index];
    if (!row) return { ok: false, reason: `chart-data-series-index-out-of-range:index=${s.index}:series=${rows.length}` };
    if (s.values !== undefined) {
      const have = Number.isInteger(row.pointCount) ? row.pointCount : 0;
      if (s.values.length !== have) return { ok: false, reason: `chart-data-length-mismatch:series=${s.index}:have=${have}:want=${s.values.length}` };
    }
  }
  if (op.categories !== undefined) {
    const counts = rows.map((r, i) => (format.join && Array.isArray(format.join.data) && format.join.data[i] && Array.isArray(format.join.data[i].categories) ? format.join.data[i].categories.length : 0));
    if (counts.length === 0 || counts.some(c => c !== counts[0])) return { ok: false, reason: 'chart-data-categories-ambiguous' };
    if (op.categories.length !== counts[0]) return { ok: false, reason: `chart-data-length-mismatch:categories:have=${counts[0]}:want=${op.categories.length}` };
  }
  return { ok: true };
}

// ---- classify / resolve ----------------------------------------------------------------------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];
const GATE_REASON = 'chart-data-write-runtime-not-proven';
const gateOk = primary => !!(primary && primary.internalGate && primary.internalGate.chartDataWriteBridge === true);

function classifyCore(primary, op, ctx = {}) {
  // the stored format is read ONCE per observation, from the SAVED package: after an earlier APPLIED write in the same task the session holds unsaved changes the package does not -- the stored comparison would be stale
  if (ctx && ctx.priorAppliedThisRun === true) return { state: 'FAIL_CLOSED', evidence: { reason: 'chart-data-stored-state-stale-after-an-earlier-write-in-this-task (set_chart_data must be the first applied step of its task)' } };
  const t = targetRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `chart-data-${t.reason}`, ...(t.step !== undefined ? { step: t.step } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  const cf = ctx && ctx.enrichment && ctx.enrichment.chartFormats;
  if (!cf || cf.reconciled !== true || !Array.isArray(cf.formats)) return { state: 'FAIL_CLOSED', evidence: { reason: `chart-data-stored-state-unreadable:${(cf && cf.reason) || 'no-stored-format-enrichment'}` } };
  const format = cf.formats[t.row.index];
  if (!format || typeof format !== 'object') return { state: 'FAIL_CLOSED', evidence: { reason: `chart-data-stored-format-unreadable:${typeof format === 'string' ? format : 'missing'}` } };
  const gate = chartTypeGate(format);
  if (!gate.ok) return { state: 'FAIL_CLOSED', evidence: { reason: gate.reason } };
  const withDataForGate = cf.data && cf.data[t.row.index] ? { ...format, join: { data: cf.data[t.row.index] } } : format;
  const req = requestGate(op, withDataForGate, gate.kind);
  if (!req.ok) return { state: 'FAIL_CLOSED', evidence: { reason: req.reason } };
  const withData = cf.data && cf.data[t.row.index] ? { ...format, join: { data: cf.data[t.row.index] } } : format;
  const mismatches = storedMismatches(op, withData);
  if (mismatches.length === 0) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, chartIndex: t.row.index } };
  return { state: 'APPLY', evidence: { anchor: t.anchorText, chartIndex: t.row.index, parts: mismatches.map(m => m.part) } };
}

/** GH #479 U10.v3: a write on an object that is itself a pending change (or lives in a paragraph that is) is refused BEFORE dispatch, named. Only an APPLY decision is subject to it. */
function classify(primary, op, ctx = {}) {
  // no-op retry: the BEFORE package this write already holds stores every requested part AND the workbook agrees (docx-write-tools.cjs resolveStoredChartDataSteps, from the SAVED package, never by a caller) -> SATISFIED before any dispatch,
  // BEFORE the runtime gate: a true no-op needs no Bridge proof, since nothing is written, and a no-op write never advances the document version so the save barrier that waits for one could not succeed.
  if (op.storedChartDataHolds === true) return { state: 'SATISFIED', evidence: { proof: 'stored-before-package-holds-every-requested-data-part-and-the-workbook-agrees' } };
  if (!gateOk(primary)) return { state: 'FAIL_CLOSED', evidence: { reason: GATE_REASON } };
  const result = classifyCore(primary, op, ctx);
  if (result.state !== 'APPLY') return result;
  const t = targetRow(primary, op);
  const blocks = blocksOf(primary);
  const anchorIdx = t.ok ? blocks.findIndex(b => b.kind === 'paragraph' && norm(b.text) === norm(t.anchorText)) : -1;
  const hosts = anchorIdx >= 0 && op.selector && Number.isInteger(op.selector.ordinal) ? [anchorIdx + op.selector.ordinal] : [];
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (!gateOk(primary)) return { ok: false, target: null, selector, ambiguity: 'CHART_DATA_WRITE_RUNTIME_NOT_PROVEN' };
  const t = targetRow(primary, op);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: String(t.reason).toUpperCase().replace(/-/g, '_') };
  return { ok: true, target: { kind: 'chart_data', anchorText: t.anchorText, ordinal: op.selector.ordinal, chartIndex: t.row.index }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'chart_data' && target.anchorText === norm(op.selector.afterParagraph) && target.ordinal === op.selector.ordinal
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'chart-data-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------------------------------------------------------------------------------

/** the ONE Bridge call of a request, as plain data (the page-side body hands it to the word /18 client) */
function dataOf(op) {
  return { ...(op.series ? { series: op.series.map(s => ({ index: s.index, ...(s.values !== undefined ? { values: s.values } : {}), ...(s.name !== undefined ? { name: s.name } : {}) })) } : {}), ...(op.categories ? { categories: op.categories } : {}) };
}

function lower(op, target) {
  const meta = Object.freeze({ family: 'chart-data', action: 'set_chart_data', anchorText: target.anchorText, ordinal: target.ordinal, chartIndex: Number.isInteger(target.chartIndex) ? target.chartIndex : null, data: dataOf(op), bridgeChartDataWrite: true });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** One callCommand: re-resolve the chart (the SAME chain walk), then the ONE Bridge call; its RAW result rides back (`chartData`), never collapsed to a string. A missing Bridge client stops with a NAMED reason. */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  ${chainFinderSource('chart')}
  const para = doc.GetElement(__targetParaIndex);
  const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
  const chart = objs.find(d => { try { return d.GetClassType() === 'chart'; } catch (_e) { return false; } });
  if (!chart) return { ok: false, reason: 'chart-gone-live' };
  const all = typeof doc.GetAllCharts === 'function' ? (doc.GetAllCharts() || []) : [];
  if (typeof __eoGh453DChartDataWrite !== 'function') return { ok: false, reason: 'no-docx.chart.data.write/v1', listed: all.length };
  const w = __eoGh453DChartDataWrite(Object.assign({ chartIndex: m.chartIndex }, m.data));
  return { ok: true, applied: [{ fn: 'docx.chart.data.write/v1', via: 'bridge', ret: w && w.ok === true ? 'ok' : ('bridge:' + (w && w.reason)) }], chartData: w };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------------------------------------------------------------------------------

/** The LIVE observation can only confirm the chart is still there and nothing else moved; the requested data + the workbook agreement are judged by the post-save STORED verify (storedMismatches) and named so in the evidence. */
function verifyPrimitive(op, before, after) {
  const b = targetRow(before && before.primary, op);
  const a = targetRow(after && after.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  return { ok: true, evidence: { anchor: a.anchorText, chartIndex: a.row.index, deferredToStoredVerify: ['docx.chart.data.write/v1'] } };
}

function multisetPreserved(beforeRows, afterRows) {
  const pool = afterRows.map(chartKey);
  for (const r of beforeRows) { const i = pool.indexOf(chartKey(r)); if (i < 0) return false; pool.splice(i, 1); }
  return pool.length === 0;
}

function verifyPreservation(op, before, after) {
  const b = targetRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const beforeCharts = chartRows(before.primary); const afterCharts = chartRows(after && after.primary);
  if (beforeCharts === null || afterCharts === null) return { ok: false, evidence: { reason: 'the chart list is unobservable (before or after)' } };
  const othersBefore = beforeCharts.filter(r => r !== b.row); const othersAfter = afterCharts.filter(r => r !== a.row);
  const chartsOk = othersAfter.length === othersBefore.length && multisetPreserved(othersBefore, othersAfter);
  const targetShapeOk = b.row.type === a.row.type && b.row.widthEmu === a.row.widthEmu && b.row.heightEmu === a.row.heightEmu;
  const shapesOk = (shapeRows(before.primary) || []).length === (shapeRows(after && after.primary) || []).length;
  const imagesOk = (imageRows(before.primary) || []).length === (imageRows(after && after.primary) || []).length;
  const sameBody = JSON.stringify(blocksOf(before.primary).map(bl => canonicalBlock(bl))) === JSON.stringify(blocksOf(after && after.primary).map(bl => canonicalBlock(bl)));
  return { ok: chartsOk && targetShapeOk && shapesOk && imagesOk && sameBody, evidence: { chartsOk, targetShapeOk, shapesOk, imagesOk, sameBody } };
}

function wholeTaskChecks(op, finalObservation) {
  const t = targetRow(finalObservation && finalObservation.primary, op);
  return [{ name: `${op.id}: the chart after "${op.selector.afterParagraph}" is still resolvable after the task`, ok: t.ok }];
}

// refs: none -- a chart data write is not a body text unit a later step can name
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  storedMismatches, requestGate, dataOf, INTENTS, REFUSAL, GATE_REASON,
};
