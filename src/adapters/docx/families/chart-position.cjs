'use strict';

const { norm } = require('../inventory.cjs');
const { chartRows } = require('./chart-insert.cjs');
const { shapeRows } = require('./shape-insert.cjs');
const { imageRows } = require('./image.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { planSelector, chainFinderSource } = require('./drawing-resolve.cjs');
const { targetRow, chartEditKey, multisetPreserved } = require('./chart-edit.cjs');

/**
 * DOCX `chart-position` family (GH #466 U1-G3, NEW_CAPABILITY): set_chart_position -- the wrap and the anchor position of an EXISTING native chart, the sibling of chart-edit.cjs's resize_chart and the chart twin of
 * set_shape_position (shape-edit.cjs). Addressing and chain walk: drawing-resolve.cjs (the SAME { afterParagraph, ordinal? } as every chart intent).
 *
 * LIVE evidence this rests on (prod DS, the GH #466 U1-G3/G4 technique probe, the saved package is the measure): on the PUBLIC ApiChart (an ApiDrawing)
 *   SetWrappingStyle('square') turns an INLINE chart into a wp:anchor with wrapSquare; SetHorPosition('margin', n) / SetVerPosition('paragraph', n) store positionH / positionV posOffset -- no Bridge, no internal object.
 * The live chart row (read_charts) carries NO placement, so every claim is judged from the SAVED package (chart-position-xml.cjs, run by docx-write-tools.cjs): STORED-ONLY, the SAME discipline format_table's alignment uses.
 *
 * Fields: `wrap` ('square' | 'topAndBottom' | 'inFront' | 'behind' -- GH #505 widened from 'square' only, the SAME SetWrappingStyle(name) call shape-insert.cjs already measured on a shape, GH #309; any other kind
 * ('tight' / 'through' / anything else) is refused by name, chart-wrap-not-measured), `horizontal` / `vertical` (exactly ONE of { relativeTo, offsetEmu } | { relativeTo, align } per axis, the
 * set_shape_position frames); at least one of the three. A wrap-less POSITION request on an INLINE chart makes the chart floating FIRST: the product sets wrap 'square' (implied by the position), and the receipt
 * readback says so (wrap 'square', wrapSource 'implied-by-position'); an explicit wrap always wins; a chart that is ALREADY floating keeps its wrap. Whether the chart is inline is read live (the chart's own
 * ToJSON drawingType); an unreadable placement with no explicit wrap is a NAMED refusal, never a guess.
 */

const INTENTS = Object.freeze(['set_chart_position']);
// GH #505: widened from 'square' only -- shape-insert.cjs's own GH #309 LIVE evidence already measured 'topAndBottom' /
// 'inFront' / 'behind' through the SAME public ApiDrawing SetWrappingStyle(name) call (an ApiChart is one too); the engine
// accepts the name directly, no translation. PENDING LIVE confirmation on a chart specifically by test/live/
// docx-gh505-group-chart-wrap-product.live.cjs. 'tight' / 'through' are NOT included: shape-insert.cjs's own measurement
// never offered 'tight' and never measured 'through' either -- this widening does not go further than that.
const WRAPS = Object.freeze(['square', 'topAndBottom', 'inFront', 'behind']);
const POS_H_REL = Object.freeze(['page', 'margin', 'column']);
const POS_V_REL = Object.freeze(['page', 'margin', 'paragraph']);
const POS_H_ALIGN = Object.freeze(['left', 'center', 'right']);
const POS_V_ALIGN = Object.freeze(['top', 'center', 'bottom']);
const MAX_OFFSET_EMU = 400 * 36000;
const isOffsetEmu = v => Number.isInteger(v) && v >= -MAX_OFFSET_EMU && v <= MAX_OFFSET_EMU;
const plainKeys = (o, keys) => !!o && typeof o === 'object' && !Array.isArray(o) && Object.keys(o).length === keys.length && keys.every(k => Object.prototype.hasOwnProperty.call(o, k));
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', 'wrap', 'horizontal', 'vertical']);

function planAxis(axis, name, rels, aligns, index) {
  const fail = why => ({ detail: `step ${index}: set_chart_position ${name} ${why}` });
  if (plainKeys(axis, ['relativeTo', 'offsetEmu'])) {
    if (!rels.includes(axis.relativeTo)) return fail(`relativeTo must be one of ${rels.join(' | ')}`);
    if (!isOffsetEmu(axis.offsetEmu)) return fail(`offsetEmu must be an integer within +-${MAX_OFFSET_EMU}`);
    return { value: Object.freeze({ relativeTo: axis.relativeTo, offsetEmu: axis.offsetEmu }) };
  }
  if (plainKeys(axis, ['relativeTo', 'align'])) {
    if (!rels.includes(axis.relativeTo)) return fail(`relativeTo must be one of ${rels.join(' | ')}`);
    if (!aligns.includes(axis.align)) return fail(`align must be one of ${aligns.join(' | ')}`);
    return { value: Object.freeze({ relativeTo: axis.relativeTo, align: axis.align }) };
  }
  return fail('must be exactly { relativeTo, offsetEmu } or { relativeTo, align }');
}

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a chart-position intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  for (const k of Object.keys(step)) if (!STEP_KEYS.includes(k)) return { ok: false, detail: `field-unsupported: step ${index} (set_chart_position).${k}` };
  if (step.wrap === undefined && step.horizontal === undefined && step.vertical === undefined) return { ok: false, detail: `step ${index}: set_chart_position needs at least one of wrap / horizontal / vertical` };
  const out = {};
  if (step.wrap !== undefined) {
    if (!WRAPS.includes(step.wrap)) return { ok: false, detail: `step ${index}: set_chart_position wrap must be one of ${WRAPS.join(' | ')} (chart-wrap-not-measured: any other wrap kind is not measured on a chart; nothing is written)` };
    out.wrap = step.wrap;
  }
  if (step.horizontal !== undefined) { const h = planAxis(step.horizontal, 'horizontal', POS_H_REL, POS_H_ALIGN, index); if (h.detail) return { ok: false, detail: h.detail }; out.horizontal = h.value; }
  if (step.vertical !== undefined) { const v = planAxis(step.vertical, 'vertical', POS_V_REL, POS_V_ALIGN, index); if (v.detail) return { ok: false, detail: v.detail }; out.vertical = v.value; }
  return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'PRIMITIVE_INTEGRAL', ...out, ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
}

// ---- classify / resolve -------------------------------------------------------------------------

/** the live chart row has no placement: the request is NEVER satisfied-before-dispatch (the saved package is the proof); only a target that does not resolve refuses here */
function classify(primary, op) {
  const t = targetRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `chart-position-${t.reason}`, ...(t.step !== undefined ? { step: t.step } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  return { state: 'APPLY', evidence: { anchor: t.anchorText, ordinal: op.selector.ordinal, storedOnly: true } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const t = targetRow(primary, op);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: String(t.reason).toUpperCase().replace(/-/g, '_') };
  return { ok: true, target: { kind: 'chart_position', anchorText: t.anchorText, ordinal: op.selector.ordinal }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'chart_position' && target.anchorText === norm(op.selector.afterParagraph) && target.ordinal === op.selector.ordinal
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'chart-position-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({
    family: 'chart-position', action: 'set_chart_position', anchorText: target.anchorText, ordinal: target.ordinal,
    ...(op.wrap !== undefined ? { wrap: op.wrap } : {}), ...(op.horizontal ? { horizontal: op.horizontal } : {}), ...(op.vertical ? { vertical: op.vertical } : {}),
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand re-resolving the chart live (never a stale target). Every setter is checked BEFORE the first write (atomic-or-nothing). The wrap goes FIRST (the measured order: a position on an inline chart has no
 * anchor to land on): the explicit wrap, else -- for a position request on a chart whose own ToJSON drawingType reads 'inline' -- 'square'; an unreadable placement with no explicit wrap refuses. A chart that already
 * reads 'anchor' keeps its wrap. PUBLIC API only.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const textOpts = { Numbering: false };
  ${chainFinderSource('chart')}
  const para = doc.GetElement(__targetParaIndex);
  const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
  const chart = objs.find(d => { try { return d.GetClassType() === 'chart'; } catch (_e) { return false; } });
  if (!chart) return { ok: false, reason: 'chart-gone-live' };
  const wantsPosition = !!(m.horizontal || m.vertical);
  const dtOf = () => { try { const j = JSON.parse(chart.ToJSON(false, false)); return j && typeof j.drawingType === 'string' ? j.drawingType : null; } catch (_e) { return null; } };
  let wrap = m.wrap; let implied = false; const dt0 = dtOf();
  if (wrap === undefined && wantsPosition) {
    if (dt0 === 'inline') { wrap = 'square'; implied = true; }
    else if (dt0 !== 'anchor') return { ok: false, reason: 'chart-placement-unreadable-live' };
  }
  if (wrap !== undefined && typeof chart.SetWrappingStyle !== 'function') return { ok: false, reason: 'no-SetWrappingStyle' };
  if (m.horizontal && (m.horizontal.align !== undefined ? typeof chart.SetHorAlign : typeof chart.SetHorPosition) !== 'function') return { ok: false, reason: 'no-horizontal-setter' };
  if (m.vertical && (m.vertical.align !== undefined ? typeof chart.SetVerAlign : typeof chart.SetVerPosition) !== 'function') return { ok: false, reason: 'no-vertical-setter' };
  if (wrap !== undefined && chart.SetWrappingStyle(wrap) === false) return { ok: false, reason: 'setter-false-wrap' };
  if (m.horizontal) {
    const hr = m.horizontal.align !== undefined ? chart.SetHorAlign(m.horizontal.relativeTo, m.horizontal.align) : chart.SetHorPosition(m.horizontal.relativeTo, m.horizontal.offsetEmu);
    if (hr === false) return { ok: false, reason: 'setter-false-horizontal' };
  }
  if (m.vertical) {
    const vr = m.vertical.align !== undefined ? chart.SetVerAlign(m.vertical.relativeTo, m.vertical.align) : chart.SetVerPosition(m.vertical.relativeTo, m.vertical.offsetEmu);
    if (vr === false) return { ok: false, reason: 'setter-false-vertical' };
  }
  return { ok: true, wrap: wrap === undefined ? null : wrap, implied };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: the live chart row has no placement, so there is nothing the live read can prove beyond "the target still resolves" -- the SAVED package decides (persistence.chartPositionStored) */
function verifyPrimitive(op, before, after) {
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  return { ok: true, evidence: { anchor: a.anchorText, widthEmu: a.row.widthEmu, heightEmu: a.row.heightEmu, storedOnly: true } };
}

/** L3: every OTHER chart (full identity), every shape / image count and the body are unchanged; the target's own row may only differ in what this family cannot touch (nothing live), so its identity must be equal too */
function verifyPreservation(op, before, after) {
  const b = targetRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const beforeCharts = chartRows(before.primary); const afterCharts = chartRows(after.primary);
  if (beforeCharts === null || afterCharts === null) return { ok: false, evidence: { reason: 'the chart list is unobservable (before or after)' } };
  const blocks = p => ((p && p.blocks) || []).map(bl => canonicalBlock(bl));
  const chartsOk = afterCharts.length === beforeCharts.length && multisetPreserved(beforeCharts, afterCharts, chartEditKey, () => false);
  const shapesOk = (shapeRows(before.primary) || []).length === (shapeRows(after.primary) || []).length;
  const imagesOk = (imageRows(before.primary) || []).length === (imageRows(after.primary) || []).length;
  const sameBody = JSON.stringify(blocks(before.primary)) === JSON.stringify(blocks(after.primary));
  return { ok: chartsOk && shapesOk && imagesOk && sameBody, evidence: { chartsOk, shapesOk, imagesOk, sameBody } };
}

function wholeTaskChecks(op, finalObservation) {
  const t = targetRow(finalObservation && finalObservation.primary, op);
  return [{ name: `${op.id}: the chart after "${op.selector.afterParagraph}" still resolves (placement is judged from the saved package)`, ok: t.ok }];
}

// refs: none -- a chart position is not a body text unit a later step can name
function producedText() {
  return null;
}

module.exports = { plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, INTENTS, WRAPS, STEP_KEYS };
