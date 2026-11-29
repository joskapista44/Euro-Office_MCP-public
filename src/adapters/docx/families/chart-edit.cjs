'use strict';

const { norm } = require('../inventory.cjs');
const { pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { isExemptObjectEdit, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
const { chartRows, sizeMatches } = require('./chart-insert.cjs');
const { resolveAnchor, shapeRows } = require('./shape-insert.cjs');
const { imageRows } = require('./image.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { planSelector, resolveDrawingChain, chainFinderSource, fieldReadable } = require('./drawing-resolve.cjs');

/**
 * DOCX `chart-edit` family (GH #380 U2b, NEW_CAPABILITY): resize_chart, delete_chart -- editing/removing
 * an EXISTING native chart, the sibling of chart-insert.cjs (which only ever creates a NEW one).
 * Addressing, chain-walk semantics and the ordinal/stacking limit: drawing-resolve.cjs (shared with
 * shape-edit.cjs, whose own header carries the fuller U1/U2a narrative -- not repeated here).
 *
 * resize_chart reuses `ApiDrawing.prototype.SetSize`, the SAME call shape-edit.cjs's resize_shape
 * already uses (both ApiShape and ApiChart are ApiDrawing-based, U1 source-read).
 * delete_chart reuses `ApiDrawing.prototype.Delete()` and the SAME, LIVE-corrected host-paragraph
 * condition (text empty AND no other drawing, never `GetElementsCount() === 0`) -- see shape-edit.cjs's
 * header for the LIVE finding this correction is built on.
 *
 * GH #380 U2a LIVE (test/live/docx-gh380-shape-chart-edit-delete-probe.live.cjs): resize_chart landed in
 * the stored word/charts/chartN.xml (the `wp:extent`); delete_chart's chart part, its `_rels` and its
 * embedded workbook disappear from the saved package with no orphan ([Content_Types].xml does not
 * mention the removed part either) -- the probe's own R5 scope was variant (b) (Delete() + host-paragraph
 * removal) only; delete_chart's own release-acceptance harness (not this unit) is where variant (a)
 * (Delete()-only) gets ITS own measure for a chart specifically, if ever needed -- this family offers
 * only the LIVE-reviewed (b)-with-fallback behaviour, same as shape-edit.cjs's delete_shape.
 *
 * NOT in scope (v1, same as chart-insert.cjs's own NOT-offered list): series/category/title/legend/type
 * changes on an EXISTING chart -- all source-found-but-unmeasured in U1 (SetSeriaValues/SetSeriaName/
 * SetCategoryName/RemoveSeria/ChangeChartType, SetTitle/SetLegendPos on a MEASURED-only-at-creation-time
 * object) -- a later unit, never attempted here.
 */

const EMU_PER_MM = 36000;
const MIN_MM = 10;
const { planDrawingSize, SIZE_KEYS } = require('./drawing-size-fields.cjs'); // GH #466 U1-G2
const MAX_MM = 400;
const isMm = v => Number.isInteger(v) && v >= MIN_MM && v <= MAX_MM;

const INTENTS = Object.freeze(['resize_chart', 'delete_chart']);

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a chart-edit intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  const base = { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  if (step.intent === 'delete_chart') {
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (delete_chart).${extra[0]}` };
    return { ok: true, operation: base };
  }
  const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', ...SIZE_KEYS].includes(k));
  if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (resize_chart).${extra[0]}` };
  const size = planDrawingSize(step, index, 'resize_chart', MIN_MM, MAX_MM); // GH #466 U1-G2: mm pair OR EMU pair, exactly one unit
  if (!size.ok) return size;
  return { ok: true, operation: { ...base, widthEmu: size.widthEmu, heightEmu: size.heightEmu } };
}

// ---- the observation ------------------------------------------------------------------------------

const blocksOf = primary => (primary && primary.blocks) || [];

const { targetRow } = require('./chart-format.cjs');

// ---- classify / resolve ----------------------------------------------------------------------------

function classifyCore(primary, op) {
  const t = targetRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `chart-edit-${t.reason}`, ...(t.step !== undefined ? { step: t.step } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  if (op.intent === 'delete_chart') return { state: 'APPLY', evidence: { anchor: t.anchorText, ordinal: op.selector.ordinal } };
  const row = t.row;
  if (!fieldReadable(row.widthEmu) || !fieldReadable(row.heightEmu)) return { state: 'FAIL_CLOSED', evidence: { reason: 'chart-edit-size-unreadable' } };
  if (sizeMatches(row, op)) return { state: 'SATISFIED', evidence: { anchor: t.anchorText, widthEmu: row.widthEmu, heightEmu: row.heightEmu } };
  return { state: 'APPLY', evidence: { anchor: t.anchorText } };
}

/**
 * GH #479 U10.v3: a delete of an object that is itself a pending change (or lives in a paragraph that is) is refused BEFORE
 * dispatch, named -- see pendingRevisionTargetGate. Only an APPLY decision is subject to it (a SATISFIED retry writes nothing).
 */
function classify(primary, op) {
  const result = classifyCore(primary, op);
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
  const t = targetRow(primary, op);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: String(t.reason).toUpperCase().replace(/-/g, '_') };
  return { ok: true, target: { kind: 'chart_edit', anchorText: t.anchorText, ordinal: op.selector.ordinal }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'chart_edit' && target.anchorText === norm(op.selector.afterParagraph) && target.ordinal === op.selector.ordinal
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'chart-edit-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({
    family: 'chart-edit', action: op.intent, anchorText: target.anchorText, ordinal: target.ordinal,
    ...(op.intent === 'resize_chart' ? { widthEmu: op.widthEmu, heightEmu: op.heightEmu } : {}),
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** One callCommand -- the SAME re-resolution + receipt discipline as shape-edit.cjs's commandBody, dsClassType 'chart'. */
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
  if (m.action === 'resize_chart') {
    if (typeof chart.SetSize !== 'function') return { ok: false, reason: 'no-SetSize' };
    return { ok: chart.SetSize(m.widthEmu, m.heightEmu) !== false };
  }
  // delete_chart -- the SAME LIVE-corrected host-paragraph condition as shape-edit.cjs's delete_shape.
  if (typeof chart.Delete !== 'function') return { ok: false, reason: 'no-Delete' };
  const deleteRet = chart.Delete();
  if (deleteRet !== true) return { ok: false, reason: 'delete-returned-false' };
  let hostRemoved = null;
  try {
    const after = doc.GetElement(__targetParaIndex);
    const text = after ? String(after.GetText(textOpts) || '').replace(/[\\r\\n]+$/, '') : null;
    let otherDrawings = null;
    try { otherDrawings = typeof after.GetAllDrawingObjects === 'function' ? (after.GetAllDrawingObjects() || []).length : null; } catch (_e3) { otherDrawings = null; }
    if (text === '' && otherDrawings === 0 && typeof after.Delete === 'function') hostRemoved = after.Delete();
    else hostRemoved = false;
  } catch (_e4) { hostRemoved = null; }
  return { ok: true, hostRemoved };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

function verifyPrimitive(op, before, after) {
  if (op.intent === 'delete_chart') {
    const b = targetRow(before && before.primary, op);
    if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
    const afterCharts = chartRows(after && after.primary);
    if (afterCharts === null) return { ok: false, evidence: { reason: 'after-charts-unreadable' } };
    // shape-edit.cjs's own verifyPrimitive carries the fuller reasoning: NOT "the same selector no
    // longer resolves" (a surviving neighbour can shift into this ordinal slot when the host
    // paragraph is removed) -- the deleted chart's own CONTENT fingerprint, position-independent.
    const twins = afterCharts.filter(r => chartContentKey(r) === chartContentKey(b.row)).length;
    const gone = twins === 0;
    // a FAIL names WHY (additive, the verdict is unchanged): a chart of IDENTICAL content still present after the delete -- the target not removed, or an identical-content
    // twin that this position-independent key cannot tell from it
    if (!gone) return { ok: false, evidence: { anchor: b.anchorText, reason: `target-content-still-present:identical-rows=${twins}:before=${(chartRows(before.primary) || []).length}:after=${afterCharts.length}` } };
    return { ok: true, evidence: { anchor: b.anchorText } };
  }
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  return { ok: sizeMatches(a.row, op), evidence: { anchor: a.anchorText, widthEmu: a.row.widthEmu, heightEmu: a.row.heightEmu } };
}

/** Every OTHER chart's full identity -- everything this family could touch (size); the SAME inclusion
 * discipline as shape-edit.cjs's own shapeEditKey (NOT chart-insert.cjs's narrower chartKey, which this
 * family's own write never needs to be blind to). */
const chartEditKey = r => JSON.stringify([r.type, r.widthEmu, r.heightEmu, r.paragraph, r.previous, r.series, r.categories, r.title, r.legend]);

/** The SAME identity, WITHOUT `paragraph`/`previous` -- position-independent (shape-edit.cjs's own
 * shapeContentKey carries the fuller reasoning: a surviving neighbour's `previous` legitimately
 * shifts when the host paragraph between it and the anchor is removed). */
const chartContentKey = r => JSON.stringify([r.type, r.widthEmu, r.heightEmu, r.series, r.categories, r.title, r.legend]);

const { multisetPreserved } = require('../../../shared/multiset.cjs');

function bodyKeyExcept(primary, exceptIndex) {
  return JSON.stringify(blocksOf(primary).filter((_, i) => i !== exceptIndex).map(b => canonicalBlock(b)));
}

function verifyPreservationCore(op, before, after) {
  const b = targetRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const beforeCharts = chartRows(before.primary);
  const afterCharts = chartRows(after && after.primary);
  if (beforeCharts === null || afterCharts === null) return { ok: false, evidence: { reason: 'the chart list is unobservable (before or after)' } };
  const beforeShapes = shapeRows(before.primary) || [];
  const afterShapes = shapeRows(after && after.primary) || [];
  const shapesOk = beforeShapes.length === afterShapes.length;
  const beforeImages = imageRows(before.primary) || [];
  const afterImages = imageRows(after && after.primary) || [];
  const imagesOk = beforeImages.length === afterImages.length;

  if (op.intent === 'delete_chart') {
    // chartContentKey (position-independent), not chartEditKey -- shape-edit.cjs's own delete
    // branch carries the fuller reasoning (a surviving neighbour's `previous` legitimately shifts).
    const isTarget = r => r === b.row;
    const chartsOk = afterCharts.length === beforeCharts.length - 1 && multisetPreserved(beforeCharts, afterCharts, chartContentKey, isTarget);
    const anchorBefore = blocksOf(before.primary).findIndex(blk => blk.kind === 'paragraph' && norm(blk.text) === norm(b.anchorText));
    const targetBlockIndex = anchorBefore >= 0 ? anchorBefore + op.selector.ordinal : -1;
    const beforeBlocks = blocksOf(before.primary);
    const afterBlocks = blocksOf(after && after.primary);
    const paraPresent = targetBlockIndex >= 0 && beforeBlocks[targetBlockIndex] && afterBlocks[targetBlockIndex]
      && afterBlocks[targetBlockIndex].kind === 'paragraph' && norm(afterBlocks[targetBlockIndex].text) === '' && afterBlocks.length === beforeBlocks.length
      && bodyKeyExcept(before.primary, targetBlockIndex) === bodyKeyExcept(after.primary, targetBlockIndex);
    const paraRemoved = targetBlockIndex >= 0 && afterBlocks.length === beforeBlocks.length - 1
      && JSON.stringify(beforeBlocks.slice(0, targetBlockIndex).map(canonicalBlock)) === JSON.stringify(afterBlocks.slice(0, targetBlockIndex).map(canonicalBlock))
      && JSON.stringify(beforeBlocks.slice(targetBlockIndex + 1).map(canonicalBlock)) === JSON.stringify(afterBlocks.slice(targetBlockIndex).map(canonicalBlock));
    const bodyOk = paraPresent || paraRemoved;
    return { ok: chartsOk && shapesOk && imagesOk && bodyOk, evidence: { chartsOk, shapesOk, imagesOk, hostParagraphOutcome: paraPresent ? 'present' : (paraRemoved ? 'removed' : 'neither') } };
  }

  // an edit (resize): the target's OWN row is expected to change -- exclude it from EACH side by
  // its own, freshly re-resolved identity in that observation (shape-edit.cjs's own verifyPreservation
  // carries the fuller comment on why reference equality across two observations cannot do this).
  const a = targetRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const othersBefore = beforeCharts.filter(r => r !== b.row);
  const othersAfter = afterCharts.filter(r => r !== a.row);
  const chartsOk = othersAfter.length === othersBefore.length && multisetPreserved(othersBefore, othersAfter, chartEditKey, () => false);
  const sameBody = JSON.stringify(blocksOf(before.primary).map(bl => canonicalBlock(bl))) === JSON.stringify(blocksOf(after && after.primary).map(bl => canonicalBlock(bl)));
  return { ok: chartsOk && shapesOk && imagesOk && sameBody, evidence: { chartsOk, shapesOk, imagesOk, sameBody } };
}

function wholeTaskChecks(op, finalObservation) {
  if (op.intent === 'delete_chart') {
    // shape-edit.cjs's own wholeTaskChecks carries the fuller reasoning: no `before` at this layer,
    // and a surviving neighbour can shift into the same ordinal slot -- the per-operation L1 is the
    // real proof.
    const rows = chartRows(finalObservation && finalObservation.primary);
    return [{ name: `${op.id}: delete_chart -- charts readable after the task`, ok: Array.isArray(rows) }];
  }
  const t = targetRow(finalObservation.primary, op);
  return [{ name: `${op.id}: the chart after "${op.selector.afterParagraph}" is ${op.widthEmu}x${op.heightEmu} EMU`, ok: t.ok && sizeMatches(t.row, op) }];
}

// refs: none -- a chart's edit/delete is not a body text unit a later step can name
function producedText() {
  return null;
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptObjectEdit(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  targetRow, chartEditKey, chartContentKey, multisetPreserved, INTENTS, MIN_MM, MAX_MM,
};
