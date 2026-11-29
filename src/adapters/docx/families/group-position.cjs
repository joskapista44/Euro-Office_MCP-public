'use strict';

const { norm } = require('../inventory.cjs');
const { resolveAnchor } = require('./shape-insert.cjs');
const { planSelector, chainFinderSource } = require('./drawing-resolve.cjs');
const { canonicalBlock } = require('./table-insert.cjs');
const { shapeRows } = require('./shape-insert.cjs');
const { imageRows } = require('./image.cjs');
const { chartRows } = require('./chart-insert.cjs');

/**
 * DOCX `group-position` family (GH #466 U1-G4, NEW_CAPABILITY): set_group_position -- the wrap, the anchor position and the frame SIZE of an EXISTING floating drawing GROUP (the group twin of set_chart_position / set_shape_position).
 *
 * WHY A SEPARATE INTENT (the card's own decision point, from the code): set_shape_position / resize_shape resolve their target from the LIVE `document.shapes` rows (shape-edit.cjs targetRow -> shapeRows -> resolveDrawingChain), and a
 * group has NO live row -- it is structurally absent from GetAllImages / GetAllShapes (GH #446 LIVE). A `kind: 'group'` on those intents would need a second, row-less resolver inside a 1042-line family whose every L1 / L3 judges
 * shape rows. This family resolves the group the way ungroup_drawing does -- the SAME { afterParagraph, ordinal? } chain walk, the paragraph-level GetAllDrawingObjects() class 'group' (chainFinderSource('group')) -- and judges
 * everything from the SAVED package (group-position-xml.cjs), the chart-position discipline.
 *
 * LIVE evidence this rests on (prod DS, GH #466 U1-G3/G4 technique probe): on the PUBLIC ApiGroup (an ApiDrawing) SetSize(w, h) stores the frame extent (the MEMBERS' own child extents stay -- whether they look
 * proportional is a render question, NOT claimed here), SetWrappingStyle('square'), SetHorPosition / SetVerPosition store wrap / positionH / positionV -- no Bridge. NOT in scope: moving a group's INNER members individually.
 *
 * Fields: `wrap` ('square' | 'topAndBottom' | 'inFront' | 'behind' -- GH #505), `horizontal` / `vertical` (exactly ONE of { relativeTo, offsetEmu } | { relativeTo, align } per axis), `size` { widthEmu, heightEmu } (positive integers); at least one. A group that is not
 * floating (an inline group) is refused by name BEFORE any write (the stored package says so) -- only floating groups were measured.
 */

const INTENTS = Object.freeze(['set_group_position']);
// GH #505: widened from 'square' only, the SAME widening and the SAME reasoning as chart-position.cjs's own WRAPS
// (shape-insert.cjs's GH #309 LIVE evidence on the SAME public ApiDrawing SetWrappingStyle(name) call); PENDING LIVE
// confirmation on a group specifically by test/live/docx-gh505-group-chart-wrap-product.live.cjs.
const WRAPS = Object.freeze(['square', 'topAndBottom', 'inFront', 'behind']);
const POS_H_REL = Object.freeze(['page', 'margin', 'column']);
const POS_V_REL = Object.freeze(['page', 'margin', 'paragraph']);
const POS_H_ALIGN = Object.freeze(['left', 'center', 'right']);
const POS_V_ALIGN = Object.freeze(['top', 'center', 'bottom']);
const MAX_OFFSET_EMU = 400 * 36000;
const SIZE_MIN_EMU = 36000; // 1 mm
const SIZE_MAX_EMU = 400 * 36000; // 400 mm, the range chart-insert / image sizes use
const isOffsetEmu = v => Number.isInteger(v) && v >= -MAX_OFFSET_EMU && v <= MAX_OFFSET_EMU;
const isSizeEmu = v => Number.isInteger(v) && v >= SIZE_MIN_EMU && v <= SIZE_MAX_EMU;
const plainKeys = (o, keys) => !!o && typeof o === 'object' && !Array.isArray(o) && Object.keys(o).length === keys.length && keys.every(k => Object.prototype.hasOwnProperty.call(o, k));
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', 'wrap', 'horizontal', 'vertical', 'size']);

function planAxis(axis, name, rels, aligns, index) {
  const fail = why => ({ detail: `step ${index}: set_group_position ${name} ${why}` });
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
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a group-position intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  for (const k of Object.keys(step)) if (!STEP_KEYS.includes(k)) return { ok: false, detail: `field-unsupported: step ${index} (set_group_position).${k}` };
  if (['wrap', 'horizontal', 'vertical', 'size'].every(k => step[k] === undefined)) return { ok: false, detail: `step ${index}: set_group_position needs at least one of wrap / horizontal / vertical / size` };
  const out = {};
  if (step.wrap !== undefined) {
    if (!WRAPS.includes(step.wrap)) return { ok: false, detail: `step ${index}: set_group_position wrap must be one of ${WRAPS.join(' | ')} (group-wrap-not-measured: any other wrap kind is not measured on a group; nothing is written)` };
    out.wrap = step.wrap;
  }
  if (step.horizontal !== undefined) { const h = planAxis(step.horizontal, 'horizontal', POS_H_REL, POS_H_ALIGN, index); if (h.detail) return { ok: false, detail: h.detail }; out.horizontal = h.value; }
  if (step.vertical !== undefined) { const v = planAxis(step.vertical, 'vertical', POS_V_REL, POS_V_ALIGN, index); if (v.detail) return { ok: false, detail: v.detail }; out.vertical = v.value; }
  if (step.size !== undefined) {
    if (!plainKeys(step.size, ['widthEmu', 'heightEmu']) || !isSizeEmu(step.size.widthEmu) || !isSizeEmu(step.size.heightEmu)) return { ok: false, detail: `step ${index}: set_group_position size must be exactly { widthEmu, heightEmu }, each an integer ${SIZE_MIN_EMU}..${SIZE_MAX_EMU} EMU` };
    out.size = Object.freeze({ widthEmu: step.size.widthEmu, heightEmu: step.size.heightEmu });
  }
  return { ok: true, operation: { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'PRIMITIVE_INTEGRAL', ...out, ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) } };
}

// ---- classify / resolve -------------------------------------------------------------------------

/** the group has no live row: only the ANCHOR paragraph can be checked live; the group itself is walked in the editor (and, before any session, in the saved package -- docx-write-tools.cjs checkStoredGroupPositionTargets) */
function anchorOf(primary, op) {
  const anchor = resolveAnchor(primary, op.selector.afterParagraph);
  return anchor.ok ? { ok: true, anchorText: anchor.target.text } : { ok: false, reason: `anchor-${String(anchor.ambiguity).toLowerCase().replace(/_/g, '-')}` };
}

/** never SATISFIED-before-dispatch (no live read of a group's placement; the saved package is the proof) */
function classify(primary, op) {
  const t = anchorOf(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `group-position-${t.reason}` } };
  return { state: 'APPLY', evidence: { anchor: t.anchorText, ordinal: op.selector.ordinal, storedOnly: true } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const t = anchorOf(primary, op);
  if (!t.ok) return { ok: false, target: null, selector, ambiguity: String(t.reason).toUpperCase().replace(/-/g, '_') };
  return { ok: true, target: { kind: 'group_position', anchorText: t.anchorText, ordinal: op.selector.ordinal }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  return target && target.kind === 'group_position' && target.anchorText === norm(op.selector.afterParagraph) && target.ordinal === op.selector.ordinal
    ? { ok: true }
    : { ok: false, dispatched: false, detail: 'group-position-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({
    family: 'group-position', action: 'set_group_position', anchorText: target.anchorText, ordinal: target.ordinal,
    ...(op.wrap !== undefined ? { wrap: op.wrap } : {}), ...(op.horizontal ? { horizontal: op.horizontal } : {}), ...(op.vertical ? { vertical: op.vertical } : {}), ...(op.size ? { size: op.size } : {}),
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand re-resolving the group live (never a stale target): the { afterParagraph, ordinal } chain walk over the paragraph-level GetAllDrawingObjects(), class 'group'. Every setter is checked BEFORE the first
 * write (atomic-or-nothing). Order: size, wrap, then the positions (a position is relative to the final frame). PUBLIC API only.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const textOpts = { Numbering: false };
  ${chainFinderSource('group')}
  const para = doc.GetElement(__targetParaIndex);
  const objs = typeof para.GetAllDrawingObjects === 'function' ? (para.GetAllDrawingObjects() || []) : [];
  const group = objs.find(d => { try { return d.GetClassType() === 'group'; } catch (_e) { return false; } });
  if (!group) return { ok: false, reason: 'group-gone-live' };
  if (m.size && typeof group.SetSize !== 'function') return { ok: false, reason: 'no-SetSize' };
  if (m.wrap !== undefined && typeof group.SetWrappingStyle !== 'function') return { ok: false, reason: 'no-SetWrappingStyle' };
  if (m.horizontal && (m.horizontal.align !== undefined ? typeof group.SetHorAlign : typeof group.SetHorPosition) !== 'function') return { ok: false, reason: 'no-horizontal-setter' };
  if (m.vertical && (m.vertical.align !== undefined ? typeof group.SetVerAlign : typeof group.SetVerPosition) !== 'function') return { ok: false, reason: 'no-vertical-setter' };
  if (m.size && group.SetSize(m.size.widthEmu, m.size.heightEmu) === false) return { ok: false, reason: 'setter-false-size' };
  if (m.wrap !== undefined && group.SetWrappingStyle(m.wrap) === false) return { ok: false, reason: 'setter-false-wrap' };
  if (m.horizontal) {
    const hr = m.horizontal.align !== undefined ? group.SetHorAlign(m.horizontal.relativeTo, m.horizontal.align) : group.SetHorPosition(m.horizontal.relativeTo, m.horizontal.offsetEmu);
    if (hr === false) return { ok: false, reason: 'setter-false-horizontal' };
  }
  if (m.vertical) {
    const vr = m.vertical.align !== undefined ? group.SetVerAlign(m.vertical.relativeTo, m.vertical.align) : group.SetVerPosition(m.vertical.relativeTo, m.vertical.offsetEmu);
    if (vr === false) return { ok: false, reason: 'setter-false-vertical' };
  }
  return { ok: true };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: the group has no live row, so the live read proves only "the anchor paragraph still resolves" -- the SAVED package decides (persistence.groupPositionStored) */
function verifyPrimitive(op, before, after) {
  const a = anchorOf(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  return { ok: true, evidence: { anchor: a.anchorText, storedOnly: true } };
}

/** L3: the body, and every shape / image / chart COUNT, are unchanged (the group is not a live row; the saved package judges every other drawing by value) */
function verifyPreservation(op, before, after) {
  const b = anchorOf(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = anchorOf(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const blocks = p => ((p && p.blocks) || []).map(bl => canonicalBlock(bl));
  const n = (rowsOf, p) => (rowsOf(p) || []).length;
  const countsOk = n(shapeRows, before.primary) === n(shapeRows, after.primary) && n(imageRows, before.primary) === n(imageRows, after.primary) && n(chartRows, before.primary) === n(chartRows, after.primary);
  const sameBody = JSON.stringify(blocks(before.primary)) === JSON.stringify(blocks(after.primary));
  return { ok: countsOk && sameBody, evidence: { countsOk, sameBody } };
}

function wholeTaskChecks(op, finalObservation) {
  const t = anchorOf(finalObservation && finalObservation.primary, op);
  return [{ name: `${op.id}: the anchor "${op.selector.afterParagraph}" still resolves (the group's placement / size is judged from the saved package)`, ok: t.ok }];
}

// refs: none -- a group position is not a body text unit a later step can name
function producedText() {
  return null;
}

module.exports = { plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, INTENTS, WRAPS, STEP_KEYS, SIZE_MIN_EMU, SIZE_MAX_EMU };
