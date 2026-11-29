'use strict';

const { norm } = require('../inventory.cjs');
const { pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { isExemptObjectEdit, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
const image = require('./image.cjs');
const shapeEdit = require('./shape-edit.cjs');
const { shapeRows } = require('./shape-insert.cjs');
const { chartRows } = require('./chart-insert.cjs');
const { planSelector: planShapeSelector, chainFinderSource, resolveDrawingChain } = require('./drawing-resolve.cjs');
const { storedAnchorZOrder } = require('../image-shape-zorder-xml.cjs');

/**
 * DOCX `z-order` family (GH #447 U2, NEW_CAPABILITY): `set_z_order` -- move an
 * EXISTING floating image or shape to the FRONT of the document's floating layer (the highest
 * `relativeHeight` among every floating object, cross-family: an image and a shape share ONE
 * stacking space, GH #448's own decision).
 *
 * TECHNIQUE (LIVE-measured, GH #447 U1 kor1-kor5, prod DS, 5/5 kor4+kor5 regression green):
 * `SetRelativeHeight` is a confirmed NO-OP on this engine for both ApiImage and ApiShape, on every
 * value tried (kor2: 7168/10000/251659264/0/1024/3072/"7168", all NO-OP). `Copy()` + `AddDrawing()`
 * (into the SAME host paragraph) + `Delete()` (the original) is the ONLY measured technique that
 * moves an object: the re-inserted copy lands with the HIGHEST relativeHeight of its document,
 * siblings untouched, content byte-identical modulo an `id`/`wp14:anchorId`-class attribute (kor5
 * LIVE: image R1 "the single difference is the `id` attribute"; shape R2 "the shape's own text
 * survives, only `id` differs"). "front" is this technique, built as a public write intent.
 *
 * "back" (GH #447 U3c, the complement: refresh every OTHER floating object so the target ends up
 * LOWEST -- kor5 R3's own measured derivation, GENERALISED here beyond the kor1-kor5 probes'
 * caller-controlled test fixture): MEASURED and shipped. The earlier concern (a shape row carries
 * no stable `paragraphIndex` the way an image row does, inventory.cjs's shapeRowOf) applied to the
 * STORED-PACKAGE read-side row, used for RESOLVING a caller's OWN selector -- it does not apply to
 * enumerating "every other" at dispatch time, which this unit does LIVE instead, via `doc
 * .GetAllImages()` / `doc.GetAllShapes()` (GH #447 U3b's own probe measured the position-chain
 * alternative and found it workable too, but this product implementation uses the SIMPLER, more
 * general live engine enumeration: no caller-named anchor text is needed for an "other" object at
 * all). Each entry's own `ToJSON(false, false).drawingType === 'anchor'` (the SAME LIVE field GH
 * #309's own probe established -- `GetWrappingStyle()` does not exist on this engine) filters OUT
 * inline objects before any refresh is attempted; `doc.GetAllImages()`/`doc.GetAllShapes()` are
 * LIVE-measured to list NEITHER a drawing GROUP nor its members at all (GH #446 U1 LIVE, this
 * module's own group-stored-xml.cjs comment) -- a group's own members are therefore
 * STRUCTURALLY, never accidentally, excluded from the refresh, the SAME way they are already
 * excluded from `zOrderOf`'s own tracked population (imageByIndex/shapeByIndex only) for BOTH
 * directions; "back" inherits this SAME pre-existing scope, not a new one. NAMED, NOT COVERED (by
 * EITHER direction, 'front' included, unchanged): a chart's own relativeHeight (this family never
 * reads or writes one, GH #448's own decision -- images and shapes share the ONE tracked stacking
 * space); a group's own stacking position relative to the tracked population (the group itself,
 * and every member inside it, sit OUTSIDE what `doc.GetAllImages()`/`doc.GetAllShapes()` can even
 * see); multi-page continuation is not a concept this family's technique needs to reason about at
 * all (relativeHeight is document-global, not per-page). The refresh is ATOMIC per task: every
 * "other" object's own host box + `Copy`/`Delete` methods are checked BEFORE any mutation runs (a
 * single missing method on ANY "other" refuses the WHOLE step, named, zero objects touched) --
 * never a partial write discovered only after some siblings already moved. The schema's `to` enum
 * therefore offers BOTH `'front'` and `'back'`; `forward`/`backward` (one step at a time within the
 * stack) are NOT part of this unit -- U3c's own kiosztás names them out of scope explicitly.
 *
 * SELECTOR: `kind` is REQUIRED and names which read-side row-set/addressing scheme applies --
 * `'image'` reuses image.cjs's own `{ paragraph, ordinal? }` / `{ index }` shapes (this family's
 * own planImageSelector below, duplicated rather than cross-imported: image.cjs does not export
 * its plan-time validators, the SAME "duplicate the plan-time validator" convention shape-edit.cjs
 * already follows for its own planAxis); `'shape'` reuses drawing-resolve.cjs's shared
 * `{ afterParagraph, ordinal? }` chain selector verbatim (imported, never re-derived -- the SAME
 * selector set_shape_position/resize_shape/etc. already use). `kind` is never inferred from the
 * selector's own shape (the two selector shapes share no field names, so inference would be
 * POSSIBLE -- but this family's own discipline, like every sibling here, never infers an
 * intent-shaping field when the caller can simply be asked to name it).
 *
 * REQUIRES AN ALREADY-FLOATING SOURCE -- the SAME refusal every position/wrap intent in this
 * product already uses ('z-order-requires-floating-source'): relativeHeight has no meaning on an
 * inline object, and Copy()/Delete() on an inline source was never measured by this unit.
 *
 * RELATIVEHEIGHT IS ENRICHMENT-ONLY: GH #448 (the read-side sibling) proved relativeHeight is
 * reachable ONLY through the stored package, never the live ToJSON -- there is no live-row
 * fallback here the way `reconciledAlignOf` (image.cjs, GH #440) has one for align. `classify()`
 * (PRE-dispatch, where the stored package is already settled) reads `ctx.enrichment.zOrder`
 * (adapter.cjs's own `enrichObservation`, REQUIRED policy, requested by this module's own
 * `zOrderWanted`) and FAIL_CLOSED, named, if it is missing or unreconciled -- never guessed from
 * the live row.
 *
 * `verifyPrimitive()` does NOT read it (U2h): a same-session, POST-dispatch read
 * of the stored package cannot be relied on (LIVE-measured: the saved relativeHeight stayed at
 * its pre-dispatch value for 12.5s after dispatch returned, every time) -- and it STRUCTURALLY
 * cannot be fixed by waiting, because `core/persistence/verified-writes.cjs`'s own save policy
 * (deliberate, owner-level: never force-save an unproven mutation) only saves AFTER verify
 * already passed. `verifyPrimitive()` therefore proves ONLY the LIVE-provable half (the
 * pre-dispatch target's content now exists exactly once, among this op's kind) -- `verified:true`
 * on that alone still earns the forcesave (the framework's own unchanged rule), and the semantic
 * "now at front" claim is confirmed AFTER that save, by `storedFrontVerify` (exported below,
 * called post-save from write-tools.cjs). See `verifyPrimitive`'s own header comment for the full
 * chain of reasoning and the LIVE evidence it is grounded in.
 */

const INTENTS = Object.freeze(['set_z_order']);
const KINDS = Object.freeze(['image', 'shape']);
const TO_VALUES = Object.freeze(['front', 'back']); // GH #447 U3c: 'back' measured + shipped -- see module header

// ---- plan ---------------------------------------------------------------------------------------

/** `{ paragraph, ordinal? }` | `{ index }` -- the SAME two shapes image.cjs's own planSelector
 * validates (its own module is not exported for plan-time reuse, module-header comment), narrowed
 * here to exactly what set_z_order needs: no `part`, no `groupChildIndex` (a group-child image's
 * relativeHeight was never read -- GH #375's own read-side limit, this family inherits it as a
 * selector restriction rather than a later FAIL_CLOSED). */
function planImageSelector(step, index) {
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel)) return { detail: `step ${index}: ${step.intent} requires a selector` };
  // structured image addressing: the structured image id is a third, exclusive way to name the image (image.cjs planImageIdSelector -- the SAME validation, one definition)
  if (sel.imageId !== undefined) return (sel.index !== undefined || sel.paragraph !== undefined) ? { detail: `step ${index}: ${step.intent} kind:'image' selector must name exactly one of imageId, index or paragraph` } : image.planImageIdSelector(sel, step, index);
  const extra = Object.keys(sel).filter(k => k !== 'paragraph' && k !== 'ordinal' && k !== 'index');
  if (extra.length) return { detail: `step ${index}: ${step.intent} kind:'image' selector must be exactly { paragraph, ordinal? } or { index } -- not groupChildIndex/part (never measured for z-order)` };
  if ((sel.index !== undefined) === (sel.paragraph !== undefined)) return { detail: `step ${index}: ${step.intent} kind:'image' selector must name exactly one of index or paragraph` };
  if (sel.index !== undefined) {
    if (sel.ordinal !== undefined) return { detail: `step ${index}: ${step.intent} selector.ordinal is only valid with paragraph, not index` };
    if (!Number.isInteger(sel.index) || sel.index < 0) return { detail: `step ${index}: ${step.intent} selector.index must be a non-negative integer` };
    return { selector: Object.freeze({ index: sel.index }) };
  }
  if (typeof sel.paragraph !== 'string' || !norm(sel.paragraph)) return { detail: `step ${index}: ${step.intent} selector.paragraph must be a non-empty string` };
  const ordinal = sel.ordinal === undefined ? 1 : sel.ordinal;
  if (!Number.isInteger(ordinal) || ordinal < 1) return { detail: `step ${index}: ${step.intent} selector.ordinal must be a positive integer` };
  return { selector: Object.freeze({ paragraph: sel.paragraph, ordinal }) };
}

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not a z-order intent` };
  const extraTop = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'kind', 'to'].includes(k));
  if (extraTop.length) return { ok: false, detail: `field-unsupported: step ${index} (set_z_order).${extraTop[0]}` };
  if (!KINDS.includes(step.kind)) return { ok: false, detail: `step ${index}: set_z_order requires kind: 'image' or 'shape'` };
  if (!TO_VALUES.includes(step.to)) return { ok: false, detail: `step ${index}: set_z_order only supports to: 'front' or 'back' in this release (not forward/backward -- see this family's own module header)` };
  const sel = step.kind === 'image' ? planImageSelector(step, index) : planShapeSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  const base = { id: step.id || `s${index}`, intent: 'set_z_order', selector: sel.selector, kind: step.kind, to: step.to, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  return { ok: true, operation: base };
}

// ---- the observation ------------------------------------------------------------------------------

const fieldReadable = v => !(typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0);

/** The ONE row op.selector names, from a FRESH observation -- delegated to the OWNING family's own
 * exported targetRow (image.cjs / shape-edit.cjs), never re-derived: the SAME addressing/ambiguity
 * rules either family already enforces for its own intents apply here unchanged. */
function targetRowFor(primary, op) {
  if (op.kind === 'image') {
    const t = image.targetRow(primary, op);
    // GH #466 U1-G9c: the part-less selector matching images in SEVERAL parts keeps image.cjs's own reason (not prefixed), with the parts list and the way out (selector.index -- set_z_order takes no `part`)
    if (!t.ok && t.reason === 'image-selector-ambiguous-across-parts') return { ok: false, reason: t.reason, ambiguousAcrossParts: true, matchCount: t.matchCount, parts: t.parts, hint: image.ambiguityHint(op.intent) };
    return t.ok ? { ok: true, row: t.row } : { ok: false, reason: `image-${t.reason}`, matchCount: t.matchCount };
  }
  const t = shapeEdit.targetRow(primary, op);
  return t.ok ? { ok: true, row: t.row, anchorText: t.anchorText } : { ok: false, reason: `shape-${t.reason}`, step: t.step, count: t.count };
}

/** The target's own relativeHeight AND every floating object's relativeHeight (cross-family,
 * GH #448's own decision: images and shapes share one stacking space), from
 * `ctx.enrichment.zOrder` (adapter.cjs's own enrichObservation, built the SAME stored-package
 * reconciliation read-tools.cjs's read_images/read_shapes already use -- `attachZOrder`, family-
 * filtered, kor4's own fix). Returns `{ ok:false, reason }` named, never a guessed number, when the
 * enrichment is missing, unreconciled, or this row's own index is not in the reconciled set. */
function zOrderOf(enrichment, kind, index) {
  const zo = enrichment && enrichment.zOrder;
  if (!zo) return { ok: false, reason: 'z-order-enrichment-missing' };
  const byIndex = kind === 'image' ? zo.imageByIndex : zo.shapeByIndex;
  if (!zo.reconciled || !byIndex) return { ok: false, reason: `z-order-unreconciled:${zo.reason || 'no-reason-given'}` };
  const mine = byIndex[index];
  if (typeof mine !== 'number') return { ok: false, reason: 'z-order-relative-height-unreadable' };
  const all = [...Object.values(zo.imageByIndex || {}), ...Object.values(zo.shapeByIndex || {})];
  if (all.length === 0) return { ok: false, reason: 'z-order-no-floating-objects' };
  return { ok: true, mine, max: Math.max(...all), min: Math.min(...all) };
}

function classifyCore(primary, op, ctx = {}) {
  const t = targetRowFor(primary, op);
  if (!t.ok && t.ambiguousAcrossParts) return { state: 'FAIL_CLOSED', evidence: { reason: t.reason, matchCount: t.matchCount, parts: t.parts, hint: t.hint } };
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `z-order-${t.reason}`, ...(t.matchCount !== undefined ? { matchCount: t.matchCount } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  const row = t.row;
  if (op.kind === 'image') {
    if (!fieldReadable(row.placement)) return { state: 'FAIL_CLOSED', evidence: { reason: 'z-order-placement-unreadable', index: row.index } };
    if (row.placement !== 'floating') return { state: 'FAIL_CLOSED', evidence: { reason: 'z-order-requires-floating-source', index: row.index, placement: row.placement } };
  } else {
    if (!fieldReadable(row.drawingType)) return { state: 'FAIL_CLOSED', evidence: { reason: 'z-order-drawingtype-unreadable', anchor: t.anchorText } };
    if (row.drawingType !== 'anchor') return { state: 'FAIL_CLOSED', evidence: { reason: 'z-order-requires-floating-source', anchor: t.anchorText, drawingType: row.drawingType } };
  }
  const z = zOrderOf(ctx.enrichment, op.kind, row.index);
  if (!z.ok) return { state: 'FAIL_CLOSED', evidence: { reason: z.reason, index: row.index } };
  // GH #447 U3c: SATISFIED exactly when the target is ALREADY at the requested end --
  // 'front' -> already the highest; 'back' -> already the lowest.
  const already = op.to === 'back' ? z.mine === z.min : z.mine === z.max;
  if (already) return { state: 'SATISFIED', evidence: { index: row.index, relativeHeight: z.mine } };
  return { state: 'APPLY', evidence: { index: row.index, relativeHeight: z.mine, targetRelativeHeight: op.to === 'back' ? z.min : z.max } };
}

function classify(primary, op, ctx = {}) {
  const result = classifyCore(primary, op, ctx);
  if (result.state !== 'APPLY') return result;
  // GH #479 U10.v3 discipline: a target that is itself a pending change (or lives in a paragraph
  // that is) is refused BEFORE dispatch -- the SAME gate every object-edit intent in this product
  // already runs. For kind:'image' the host block is the image's own (image.cjs's imageHostBlocks,
  // reused directly); for kind:'shape' there is no equally-provable own-index host (shape-edit.cjs's
  // own classify uses the anchor's block index + ordinal as its best-effort host, duplicated here).
  const t = targetRowFor(primary, op);
  let hosts = [];
  if (op.kind === 'image') {
    hosts = image.imageHostBlocks(primary, t.ok ? t.row : null).hosts;
  } else if (t.ok) {
    const blocks = (primary && primary.blocks) || [];
    const anchorIdx = blocks.findIndex(b => b.kind === 'paragraph' && norm(b.text) === norm(t.anchorText));
    hosts = anchorIdx >= 0 && Number.isInteger(op.selector.ordinal) ? [anchorIdx + op.selector.ordinal] : [];
  }
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

/** GH #447 U3d: every OTHER floating shape's own STABLE (anchorText, ordinal) address, derived
 * PURELY from `shapeRows()` (no live access) by reusing `resolveDrawingChain` -- the SAME,
 * already-trusted chain-walk `targetRowFor`'s own shape branch uses to resolve a CALLER's
 * selector, just run here for every anchor text that starts a chain in this document, walking
 * `ordinal` 1, 2, 3, ... until the chain breaks. Never a NEW addressing scheme: the only new part
 * is enumerating every chain instead of resolving one named by the caller.
 *
 * Each anchor is walked independently against the FULL `rows` (an ordinal>1 step needs every
 * earlier step's row still present to reach it, so a claimed-row cannot simply be removed from
 * the array between walks) -- which means TWO DIFFERENT anchors could, in a malformed or
 * ambiguously-chained document, both resolve to the SAME underlying row (an empty-text row with
 * `previous === ''` satisfies "the slot right after ANY chain's own last empty host paragraph",
 * so it is not inherently unique to one chain the way the module header's own ambiguity check
 * only catches WITHIN a single anchor's walk). `seenRows` catches this ACROSS anchors: a row
 * claimed by more than one descriptor returns `null` (never a guessed pick, never a silently
 * doubled "other") -- `othersFor` below turns this into the SAME named, fail-closed outcome its
 * own reconciliation-count check already produces.
 */
function allShapeDescriptors(rows) {
  const anchors = new Set();
  for (const r of rows || []) { if (fieldReadable(r.previous) && r.previous !== null && r.previous !== '') anchors.add(r.previous); }
  const out = [];
  const seenRows = new Set();
  for (const anchorText of anchors) {
    for (let ordinal = 1; ; ordinal += 1) {
      const chain = resolveDrawingChain(rows, anchorText, ordinal);
      if (!chain.ok) break;
      if (seenRows.has(chain.row)) return null;
      seenRows.add(chain.row);
      out.push({ anchorText, ordinal, row: chain.row });
    }
  }
  return out;
}

/** GH #447 U3d: every OTHER floating object (both kinds, GH #448's own cross-family decision),
 * as a STATIC addressing descriptor computed from the STORED rows alone -- `op`'s own target
 * excluded. `null` on a reconciliation gap (this enumeration's own count does not match the
 * ALREADY-RECONCILED z-order enrichment's count, `ctx.enrichment.zOrder` -- `classify()` already
 * required `zOrderOf()` to succeed before `resolve()` ever reaches this point, so a mismatch here
 * means THIS function's own row-based reconstruction missed or double-counted something, not a
 * document-state problem) -- the caller fails named rather than dispatch an incomplete "back".
 *
 * Each descriptor is later re-resolved LIVE, independently, in its OWN separate dispatch (GH
 * #447 U3d's own reason for existing: LIVE-measured, the editor's dirty-state only advances
 * correctly when each "other" is its own physical command) -- exactly the SAME
 * re-walk `commandBody` below already performs for the op's OWN target, just parameterized by
 * one of these descriptors instead. Image addressing reuses the row's own STORED `.index`
 * (the SAME value `commandBody`'s PRIMARY image lookup already trusts, `imgs[m.imageIndex]`) plus
 * its paragraph text as a cross-check only -- no ordinal re-walk fallback for an "other" (a
 * scope narrower than the op's own target gets, deliberately: that fallback exists because U2c
 * measured index drift on a target between resolve-time and ITS OWN later dispatch; a mismatch
 * on an "other" here fails named instead of guessing a replacement).
 */
function othersFor(primary, op, targetRow, targetAnchorText, enrichment) {
  const out = [];
  const imgRows = (image.imageRows(primary) || []).filter(r => fieldReadable(r.placement) && r.placement === 'floating' && r.part === 'body');
  for (const row of imgRows) {
    if (op.kind === 'image' && row.index === targetRow.index) continue;
    out.push({ kind: 'image', imageIndex: row.index, expectedParagraph: fieldReadable(row.paragraph) ? row.paragraph : null });
  }
  const shapeRowsAll = (shapeRows(primary) || []).filter(r => fieldReadable(r.drawingType) && r.drawingType === 'anchor');
  const shapeDescriptors = allShapeDescriptors(shapeRowsAll);
  if (shapeDescriptors === null) return null; // cross-anchor ambiguity -- allShapeDescriptors' own comment
  for (const d of shapeDescriptors) {
    if (op.kind === 'shape' && d.anchorText === targetAnchorText && d.ordinal === op.selector.ordinal) continue;
    out.push({ kind: 'shape', anchorText: d.anchorText, ordinal: d.ordinal });
  }
  const zo = enrichment && enrichment.zOrder;
  const wantImages = Object.keys((zo && zo.imageByIndex) || {}).length - (op.kind === 'image' ? 1 : 0);
  const wantShapes = Object.keys((zo && zo.shapeByIndex) || {}).length - (op.kind === 'shape' ? 1 : 0);
  const gotImages = out.filter(o => o.kind === 'image').length;
  const gotShapes = out.filter(o => o.kind === 'shape').length;
  if (gotImages !== wantImages || gotShapes !== wantShapes) return null;
  return out;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const up = r => String(r).toUpperCase().replace(/[:-]/g, '_');
  const c = classify(primary, op, ctx);
  if (c.state === 'FAIL_CLOSED') return { ok: false, target: null, selector, ambiguity: up(c.evidence.reason) };
  const t = targetRowFor(primary, op);
  if (op.kind === 'image') {
    // U2c: `ordinal` travels to dispatch time too (null when the selector named a bare `index`,
    // i.e. there is no paragraph to re-walk by) -- commandBody's own live re-walk fallback below
    // needs it.
    const ordinal = op.selector.paragraph !== undefined ? op.selector.ordinal : null;
    const target = { kind: 'z-order-image', imageIndex: t.row.index, expectedParagraph: fieldReadable(t.row.paragraph) ? t.row.paragraph : null, ordinal };
    if (op.to === 'back') {
      target.others = othersFor(primary, op, t.row, null, ctx.enrichment);
      if (target.others === null) return { ok: false, target: null, selector, ambiguity: 'Z_ORDER_BACK_OTHERS_ENUMERATION_INCOMPLETE' };
    }
    return { ok: true, target, selector, ambiguity: null };
  }
  const target = { kind: 'z-order-shape', anchorText: t.anchorText, ordinal: op.selector.ordinal };
  if (op.to === 'back') {
    target.others = othersFor(primary, op, t.row, t.anchorText, ctx.enrichment);
    if (target.others === null) return { ok: false, target: null, selector, ambiguity: 'Z_ORDER_BACK_OTHERS_ENUMERATION_INCOMPLETE' };
  }
  return { ok: true, target, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (target && target.kind === 'z-order-image') return Number.isInteger(target.imageIndex) ? { ok: true } : { ok: false, dispatched: false, detail: 'z-order-image-target-unresolved' };
  return target && target.kind === 'z-order-shape' && typeof target.anchorText === 'string' ? { ok: true } : { ok: false, dispatched: false, detail: 'z-order-shape-target-unresolved' };
}

// ---- lower ----------------------------------------------------------------------------------------

// U2f (LIVE-confirmed root cause of the imageFront dispatch refusal, the LIVE review's own diagnostic round):
// `target.kind` ('z-order-image' / 'z-order-shape', resolve()'s own discriminator, read directly
// by preDispatchCheck above) and `op.kind` ('image' / 'shape', the operation's own field
// commandBody switches on below) share the SAME property name `kind`. The object literal below
// used to put `kind: op.kind` BEFORE `...target`, so the spread's own `target.kind` SILENTLY WON
// -- `meta.kind` ended up 'z-order-image'/'z-order-shape', never 'image'/'shape'. commandBody's
// own `meta.kind === 'image'` check was therefore ALWAYS false, so EVERY image dispatch fell
// through to the SHAPE branch (chainFinderSource('shape'), which can never find an image -- wrong
// ClassType) and failed with 'drawing-not-found-live': the EXACT reason the LIVE review reported,
// confirmed by direct reproduction (not merely matched by inspection). Shape dispatch happened to
// still reach the right branch anyway, since 'z-order-shape' !== 'image' lands on the same ELSE as
// 'shape' would have -- which is why only the image side visibly broke, and why U2c's own image
// re-walk fallback (inside the image branch) never got a chance to run at all: that branch was
// dead code for every image dispatch. Spreading `...target` FIRST, `kind: op.kind` LAST, fixes
// this for both kinds without touching target's own discriminator (preDispatchCheck still reads
// it straight off `target`, never off `meta`).
// GH #447 U3d: `to:'back'` now lowers into an ARRAY of SEPARATE commands -- one per "other"
// floating object (`target.others`, resolve()'s own per-descriptor list), each independently
// re-resolved and refreshed in its OWN physical dispatch (LIVE-measured:
// a single callCommand looping over every "other" left the editor's own dirty-state unset, even
// though this family's own in-session result AND the core's L1/L3 both read APPLIED). Every
// descriptor reuses `commandBody` UNCHANGED -- it is already parameterized purely by its `meta`
// argument's own addressing fields, so an "other"'s descriptor plays the SAME role the op's own
// target plays for the front path; no new command-body logic exists for this branch. The FRONT
// path (`op.to !== 'back'`) is a single object, unaffected, still exactly one `{kind:'callCommand'}`.
function lower(op, target) {
  const meta = Object.freeze({ family: 'z-order', action: op.to === 'back' ? 'zOrderBack' : 'zOrderFront', publicReceipt: true, ...target, kind: op.kind });
  if (op.to !== 'back') return { kind: 'callCommand', body: commandBody(meta), meta };
  return target.others.map(other => {
    const otherMeta = Object.freeze({ family: 'z-order', action: 'zOrderBack', publicReceipt: true, ...other, kind: other.kind });
    return { kind: 'callCommand', body: commandBody(otherMeta), meta: otherMeta };
  });
}

/**
 * One callCommand, public API only. `kind: 'image'`: re-locates by the SAME document-order index
 * resolve() just read (image.cjs's own `GetAllImages()[m.imageIndex]` convention) and re-checks the
 * parent paragraph text; `Copy()` the image, `AddDrawing()` the copy into the SAME host paragraph
 * (`im.GetParentParagraph()`), `Delete()` the original -- the LIVE-measured kor1/kor5 R1 technique.
 * `kind: 'shape'`: re-walks the anchor chain live (drawing-resolve.cjs's `chainFinderSource('shape')`
 * -- the SAME re-resolution shape-edit.cjs's own commandBody already uses), then the SAME Copy()+
 * AddDrawing()+Delete() sequence on the shape found there (kor5 R2's own technique). Returns a
 * RECEIPT: `{ ok: true }` only when every guard passed AND Copy()/AddDrawing()/Delete() all
 * succeeded; anything else is a failed write the core re-reads (image.cjs's `editCommandBody`
 * convention, since this is a destructive/replace-style write, never the setter-style `commandBody`
 * that returns nothing).
 *
 * U2c (GH #447 U2b LIVE review, kind:'image' only): the exact-index lookup (`imgs[m.imageIndex]`,
 * unchanged, tried FIRST) is NOT given a live re-walk fallback the way `kind:'shape'` already had
 * via `chainFinderSource` -- a stale index (something between resolve-time and dispatch-time moved
 * it; the LIVE review's own hypothesis names a read re-saving a floating-object document,
 * but this fallback is correct regardless of the shift's cause) left the image path with NO second
 * attempt at all. This re-walks `GetAllImages()` LIVE by `m.expectedParagraph` + `m.ordinal` (the
 * SAME `{ paragraph, ordinal }` semantics `image.cjs`'s own `targetRow` already resolves by, just
 * done live instead of against a stored observation) -- the image-side counterpart of the
 * resilience the shape side already had. Only engages when `m.ordinal` travelled (resolve() above);
 * a selector that named a bare `index` has no paragraph to re-walk by and keeps the OLD, strict
 * behaviour unchanged.
 */
function commandBody(meta) {
  if (meta.kind === 'image') {
    return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const imgs = doc.GetAllImages() || [];
  const paraTextOf = img => { let pText = null; try { const p = img.GetParentParagraph(); if (p) { const t = String(p.GetText({ Numbering: false })); let n = t.length; while (n > 0 && (t.charCodeAt(n - 1) === 10 || t.charCodeAt(n - 1) === 13)) n -= 1; pText = t.slice(0, n); } } catch (e) {} return pText; };
  let im = imgs[m.imageIndex] || null;
  if (im && m.expectedParagraph !== null && paraTextOf(im) !== m.expectedParagraph) im = null;
  if (!im && m.expectedParagraph !== null && Number.isInteger(m.ordinal) && m.ordinal >= 1) {
    const matches = imgs.filter(x => paraTextOf(x) === m.expectedParagraph);
    im = matches[m.ordinal - 1] || null;
  }
  if (!im) return { ok: false, reason: 'z-order-image-not-found-live' };
  if (typeof im.Copy !== 'function') return { ok: false, reason: 'z-order-image-no-copy' };
  let box = null;
  try { box = im.GetParentParagraph(); } catch (e) {}
  if (!box || typeof box.AddDrawing !== 'function') return { ok: false, reason: 'z-order-image-no-host-box' };
  let copy = null;
  try { copy = im.Copy(); } catch (e) { return { ok: false, reason: 'z-order-image-copy-threw' }; }
  if (!copy) return { ok: false, reason: 'z-order-image-copy-returned-falsy' };
  try { box.AddDrawing(copy); } catch (e) { return { ok: false, reason: 'z-order-image-adddrawing-threw' }; }
  if (typeof im.Delete !== 'function') return { ok: false, reason: 'z-order-image-no-delete' };
  let deleted = null;
  try { deleted = im.Delete(); } catch (e) { return { ok: false, reason: 'z-order-image-delete-threw' }; }
  if (deleted !== true) return { ok: false, reason: 'z-order-image-delete-returned-false' };
  return { ok: true };
} catch (e) { return { ok: false, reason: 'z-order-image-threw' }; }
`;
  }
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  ${chainFinderSource('shape')}
  const box = doc.GetElement(__targetParaIndex);
  const objs = typeof box.GetAllDrawingObjects === 'function' ? (box.GetAllDrawingObjects() || []) : [];
  const shape = objs.find(d => { try { return d.GetClassType() === 'shape'; } catch (e) { return false; } });
  if (!shape) return { ok: false, reason: 'z-order-shape-gone-live' };
  if (typeof shape.Copy !== 'function') return { ok: false, reason: 'z-order-shape-no-copy' };
  let copy = null;
  try { copy = shape.Copy(); } catch (e) { return { ok: false, reason: 'z-order-shape-copy-threw' }; }
  if (!copy) return { ok: false, reason: 'z-order-shape-copy-returned-falsy' };
  if (typeof box.AddDrawing !== 'function') return { ok: false, reason: 'z-order-shape-no-host-box' };
  try { box.AddDrawing(copy); } catch (e) { return { ok: false, reason: 'z-order-shape-adddrawing-threw' }; }
  if (typeof shape.Delete !== 'function') return { ok: false, reason: 'z-order-shape-no-delete' };
  let deleted = null;
  try { deleted = shape.Delete(); } catch (e) { return { ok: false, reason: 'z-order-shape-delete-threw' }; }
  if (deleted !== true) return { ok: false, reason: 'z-order-shape-delete-returned-false' };
  return { ok: true };
} catch (e) { return { ok: false, reason: 'z-order-shape-threw' }; }
`;
}


// ---- verify -------------------------------------------------------------------------------------

// U2h (the dev-lead's own design -- the DEFINITIVE fix for the U2f LIVE symptom
// U2g's own identity-check did NOT touch): `verifyPrimitive` no longer reads relativeHeight AT
// ALL. LIVE-measured (U447L1 DIAG2, the review's own raw evidence): the saved package's
// relativeHeight stayed at its PRE-dispatch value for 12520 ms after dispatch returned, in the
// SAME session, every poll tick. The reason is structural, not a bug in this file: GH #448 already
// proved relativeHeight is reachable ONLY through the SAVED package (module header, unchanged) --
// but `src/core/persistence/verified-writes.cjs`'s `decidePersistence` (an owner-level, deliberate
// safety policy, its own comment: "the framework never forceSaves solely for a mutation whose
// correctness is unproven") only force-saves AFTER `verifyPrimitive` (L1) already reports
// `verified:true`. A same-session, relativeHeight-dependent L1 therefore could NEVER pass on the
// first call: it needs the save, and the save needs it to have already passed. `set_image_position`
// (U447L1 DIAG3, the review's own comparison round) does not have this problem because its OWN
// verify reads live (hAlign/vAlign via ToJSON), never the saved package.
//
// The fix: L1 proves ONLY what is LIVE-provable, in-session -- that the PRE-dispatch target's own
// content (`identityKeyFor`, everything a front move is SUPPOSED to leave untouched) now exists
// EXACTLY ONCE among this op's kind. This is the structural half of "the replace completed"
// (L3's `verifyPreservation`, unaffected, independently confirms every OTHER object untouched);
// it says NOTHING about relativeHeight. Earning `verified:true` here (unchanged, the framework's
// own existing rule) triggers the forcesave the SAME way every other verified write does -- and
// ONLY AFTER that save does `storedFrontVerify` (exported below, called post-save from
// write-tools.cjs, the SAME `runXxxStoredVerify` pattern GH #445/#453 already use) read
// relativeHeight from the NOW-SAVED package and confirm the semantic "at front" claim a live
// session could never prove on its own.
//
// This SUPERSEDES U2c's `shapeRowAtMaxInChain` (a relativeHeight-keyed fallback) and U2g's
// primary-path identity check (which still gated success on relativeHeight too): a single
// content-identity scan across EVERY row of this op's kind, requiring EXACTLY ONE match, replaces
// both -- the chain/ordinal re-walk risk each of U2c/U2d/U2g fixed a symptom of is now moot here,
// since verify never re-resolves the operation's own selector/chain against `after` at all, only
// the content it already knows from `before`.
function identityKeyFor(kind) {
  return kind === 'image' ? imageContentKey : shapeContentKeyZ;
}

/** This op's kind's own addressable rows (image.cjs's `imageRows`/shape-insert.cjs's `shapeRows`),
 * narrowed to the SAME family-scope adapter.cjs's `enrichObservation` already uses for
 * `attachZOrder` (body+floating images; anchor-type shapes) -- the SAME population `storedFrontVerify`
 * below counts against, so `liveFamilyCount`/`positionInFamily` here and the stored anchor list
 * there are comparable. */
function rowsOfKind(primary, kind) {
  if (kind === 'image') {
    const rows = image.imageRows(primary);
    return Array.isArray(rows) ? rows.filter(r => r && r.part === 'body' && r.placement === 'floating') : null;
  }
  const rows = shapeRows(primary);
  return Array.isArray(rows) ? rows.filter(r => r && r.drawingType === 'anchor') : null;
}

/** The ONE row, among every row of `kind`, whose content (`identityKeyFor`) equals `wantKey` --
 * never re-resolved by selector/chain, only by content. Ambiguous (more than one) or none is a
 * NAMED miss, never a guess among several -- the SAME discipline `shapeRowAtMaxInChain` (U2c, now
 * superseded) already followed, just without the relativeHeight dependency. `positionInFamily`
 * (the row's own ARRAY position within `rowsOfKind`'s document-order subset) and
 * `liveFamilyCount` (that subset's own size) are carried forward for `storedFrontVerify` below --
 * the SAME positional-join contract `attachZOrder` already uses for a live+stored reconciliation,
 * here captured at the one moment a LIVE read of them is still possible. */
function liveIdentityMatch(primary, kind, wantKey) {
  const rows = rowsOfKind(primary, kind);
  if (!rows) return { ok: false, reason: 'z-order-live-rows-unreadable' };
  const key = identityKeyFor(kind);
  const hits = [];
  rows.forEach((row, positionInFamily) => { if (key(row) === wantKey) hits.push({ row, positionInFamily }); });
  if (hits.length === 0) return { ok: false, reason: 'z-order-live-identity-not-found' };
  if (hits.length > 1) return { ok: false, reason: 'z-order-live-identity-ambiguous' };
  return { ok: true, row: hits[0].row, positionInFamily: hits[0].positionInFamily, liveFamilyCount: rows.length };
}

function verifyPrimitive(op, before, after) {
  const beforeTarget = targetRowFor(before && before.primary, op);
  if (!beforeTarget.ok) return { ok: false, evidence: { reason: 'z-order-verify-identity-unconfirmed', identityReason: `before-${beforeTarget.reason}` } };
  const key = identityKeyFor(op.kind);
  const live = liveIdentityMatch(after && after.primary, op.kind, key(beforeTarget.row));
  if (!live.ok) return { ok: false, evidence: { reason: live.reason } };
  return { ok: true, evidence: { index: live.row.index, positionInFamily: live.positionInFamily, liveFamilyCount: live.liveFamilyCount } };
}

/** GH #447 U2h: the POST-SAVE stored verify of every APPLIED set_z_order step -- called from
 * write-tools.cjs, the SAME `runXxxStoredVerify` pattern GH #445 (`runDrawingGroupStoredVerify`) /
 * GH #453 (`runChartFormatStoredVerify`) already use. By the time this runs there is no live
 * session left (a broker-only, post-save package read) -- `evidence` is the APPLIED operation's
 * OWN L1 evidence (`verifyPrimitive` above: `positionInFamily` + `liveFamilyCount`, captured at
 * the one moment a live read of them was still possible), zipped POSITIONALLY against
 * `storedAnchorZOrder` (image-shape-zorder-xml.cjs's own reader) filtered to this op's family --
 * the SAME positional-join contract `attachZOrder` uses for a live+stored reconciliation, applied
 * here stored-only. A changed family count (something else altered the floating population
 * between L1 and the save) is a NAMED miss, never a guessed position. Returns
 * `{ status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', relativeHeight, targetRelativeHeight,
 * failureReason }`. */
function storedFrontVerify(op, evidence, afterDocumentXml) {
  const position = evidence && Number.isInteger(evidence.positionInFamily) ? evidence.positionInFamily : null;
  const liveFamilyCount = evidence && Number.isInteger(evidence.liveFamilyCount) ? evidence.liveFamilyCount : null;
  if (position === null || liveFamilyCount === null) return { status: 'NOT_MEASURED', relativeHeight: null, targetRelativeHeight: null, failureReason: 'z-order-stored-verify-missing-l1-identity' };
  if (typeof afterDocumentXml !== 'string') return { status: 'NOT_MEASURED', relativeHeight: null, targetRelativeHeight: null, failureReason: 'saved-package-document-xml-unreadable' };
  const all = storedAnchorZOrder(afterDocumentXml);
  const mine = all.filter(a => a.family === op.kind);
  if (mine.length !== liveFamilyCount) return { status: 'NOT_MEASURED', relativeHeight: null, targetRelativeHeight: null, failureReason: `stored-family-count-changed: saved=${mine.length} live=${liveFamilyCount}` };
  const row = mine[position];
  if (!row || typeof row.relativeHeight !== 'number') return { status: 'NOT_MEASURED', relativeHeight: null, targetRelativeHeight: null, failureReason: 'z-order-stored-target-relativeheight-unreadable' };
  const everyHeight = all.map(a => a.relativeHeight).filter(h => typeof h === 'number');
  if (everyHeight.length === 0) return { status: 'NOT_MEASURED', relativeHeight: null, targetRelativeHeight: null, failureReason: 'z-order-stored-no-floating-objects' };
  // GH #447 U3c: 'front' targets the max, 'back' the min -- the SAME population either way.
  const wanted = op.to === 'back' ? Math.min(...everyHeight) : Math.max(...everyHeight);
  return row.relativeHeight === wanted
    ? { status: 'VERIFIED', relativeHeight: row.relativeHeight, targetRelativeHeight: wanted, failureReason: null }
    : { status: 'MISMATCH', relativeHeight: row.relativeHeight, targetRelativeHeight: wanted, failureReason: null };
}

/** Every OTHER floating object (both kinds -- GH #448's own shared stacking space) is content-
 * UNCHANGED, position-independent (paragraph/previous excluded: Copy()+AddDrawing()+Delete() keeps
 * the target in the SAME host paragraph per the measured technique, so no sibling's own position
 * field should move at all here -- unlike shape-edit.cjs's own delete_shape, which can remove a
 * host paragraph and legitimately shift a neighbour's `previous`). Charts count unchanged (this
 * family never touches one). Body block count/text unchanged (the target's own host paragraph is
 * excluded only insofar as its drawing's own id/relativeHeight changed -- the paragraph's TEXT, if
 * any, is untouched by Copy()+AddDrawing()+Delete() on the SAME box). */
const imageContentKey = r => JSON.stringify([r.widthEmu, r.heightEmu, r.drawingType, r.wrapType, r.behindDoc, r.hRel, r.hAlign, r.hOffset, r.vRel, r.vAlign, r.vOffset, r.part]);
const shapeContentKeyZ = r => JSON.stringify([r.text, r.widthEmu, r.heightEmu, r.drawingType, r.wrapType, r.behindDoc, r.hRel, r.hAlign, r.hOffset, r.vRel, r.vAlign, r.vOffset, r.preset, r.fill, r.stroke]);
const { multisetPreserved } = require('../../../shared/multiset.cjs');

function verifyPreservationCore(op, before, after) {
  const beforeImages = image.imageRows(before && before.primary) || [];
  const afterImages = image.imageRows(after && after.primary) || [];
  const beforeShapes = shapeRows(before && before.primary) || [];
  const afterShapes = shapeRows(after && after.primary) || [];
  const beforeCharts = chartRows(before && before.primary) || [];
  const afterCharts = chartRows(after && after.primary) || [];
  const chartsOk = beforeCharts.length === afterCharts.length;
  const tBefore = targetRowFor(before && before.primary, op);
  const skipImage = op.kind === 'image' ? r => tBefore.ok && r.index === tBefore.row.index : () => false;
  const skipShape = op.kind === 'shape' ? r => tBefore.ok && r.index === tBefore.row.index : () => false;
  // GH #447 U3c ('back' only): EVERY other floating object of BOTH kinds is refreshed
  // (Copy()+Delete()), not just the operation's own kind -- the content-key multiset check
  // (which already excludes `id`, so a refresh never fails it) therefore applies to BOTH kinds
  // for 'back', not only op.kind as 'front' needed (front never touches the other kind at all).
  const checkImagesAsMultiset = op.kind === 'image' || op.to === 'back';
  const checkShapesAsMultiset = op.kind === 'shape' || op.to === 'back';
  const imagesOk = checkImagesAsMultiset
    ? (afterImages.length === beforeImages.length && multisetPreserved(beforeImages, afterImages, imageContentKey, skipImage))
    : afterImages.length === beforeImages.length;
  const shapesOk = checkShapesAsMultiset
    ? (afterShapes.length === beforeShapes.length && multisetPreserved(beforeShapes, afterShapes, shapeContentKeyZ, skipShape))
    : afterShapes.length === beforeShapes.length;
  const sameBody = JSON.stringify(((before && before.blocks) || []).map(b => b && b.text)) === JSON.stringify(((after && after.blocks) || []).map(b => b && b.text));
  return { ok: imagesOk && shapesOk && chartsOk && sameBody, evidence: { imagesOk, shapesOk, chartsOk, sameBody } };
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptObjectEdit(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

// U2i (the dev-lead's own design -- SUPERSEDES U2d's own version, which re-resolved
// the target by selector/chain against `finalObservation`, exactly the unreliable mechanism this
// family's whole verify history has been fixing). `wholeTaskChecks` (L2) receives only
// `finalObservation` -- no `before` at all, by the CORE contract (adapter.cjs's own
// `verifyWholeTask` re-PLANS `op` fresh from `task`, never from execution state; CONFIRMED by
// reading it, not assumed) -- so it structurally CANNOT re-derive "target exists once" (needs the
// pre-dispatch content to search for) or "others untouched" (needs a real before/after diff) the
// way `verifyPrimitive`/`verifyPreservation` do. It does not need to: by the time an operation
// reaches APPLIED, L1 (`verifyPrimitive`, content-identity) and L3 (`verifyPreservation`, this
// family's own `preservationMode: 'PRIMITIVE_INTEGRAL'` -- REQUIRED, with REAL `before` access,
// `executor.cjs`'s own gate: `uncertainty.cjs`'s `classifyDispatchAttempt` refuses APPLIED status
// outright when L3 did not also PASS) have ALREADY, independently, and far MORE reliably proven
// exactly those two claims; `storedFrontVerify` (write-tools.cjs, post-save) proves the third
// ("at front"). Re-deriving any of the three here, without the data those layers have, would mean
// EITHER duplicating unreliable chain-based logic (U2c/d/g/h's whole lesson) OR silently trusting
// less than L1/L3 already proved.
//
// The floor this keeps is therefore deliberately WEAK and `before`-free: among EVERY row of this
// op's kind in `finalObservation` (the family's rows, not narrowed to any one target), the rows
// are READABLE at all, and no two of them share an IDENTICAL content key (`identityKeyFor`) -- a
// genuine duplicate would mean `Copy()` ran but the ORIGINAL was never `Delete()`d, a second,
// cheap look at a failure mode L1's own "exactly once" scan and L3's own multiset check would
// also catch (this is not the only net for it, just a NAMED one at this layer too). Anything else
// is a named, EXPLICITLY DELEGATED pass -- the receipt reads as "L1 + L3 + zOrderStored already
// proved this", never an unexplained, re-derived green.
function wholeTaskChecks(op, finalObservation) {
  const name = `${op.id}: ${op.kind} z-order whole-task sanity (identity proven by L1, preservation by L3, ${op.to} by the post-save zOrderStored check -- this layer only re-checks for a leftover duplicate)`;
  // GH #447 U3c: 'back' refreshes BOTH kinds, so a leftover un-deleted Copy could show up in
  // EITHER kind's own row list -- check both; 'front' only ever touches op.kind, unchanged
  // (and keeps its ORIGINAL, unsuffixed reason strings -- only 'back', checking more than one
  // kind, needs the kind named in the reason to say WHICH one failed).
  const kinds = op.to === 'back' ? ['image', 'shape'] : [op.kind];
  const suffix = kinds.length > 1 ? k => `:${k}` : () => '';
  for (const k of kinds) {
    const rows = rowsOfKind(finalObservation && finalObservation.primary, k);
    if (!rows) return [{ name, ok: false, reason: `z-order-wholetask-rows-unreadable${suffix(k)}` }];
    const key = identityKeyFor(k);
    const seen = new Set();
    for (const row of rows) {
      const kk = key(row);
      if (seen.has(kk)) return [{ name, ok: false, reason: `z-order-wholetask-duplicate-content${suffix(k)}` }];
      seen.add(kk);
    }
  }
  return [{ name, ok: true, reason: 'delegated: identity-L1 + preservation-L3 + zOrderStored' }];
}

// refs: none -- a drawing's z-order is not a body text unit a later step can name
function producedText() {
  return null;
}

module.exports = {
  plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  targetRowFor, zOrderOf, planImageSelector, othersFor, allShapeDescriptors, INTENTS, KINDS, TO_VALUES,
  // GH #447 U2h: the post-save stored verify write-tools.cjs calls, and its own live-side helpers,
  // exported for direct testing the SAME way the rest of this module's internals already are.
  storedFrontVerify, liveIdentityMatch, rowsOfKind, identityKeyFor,
};
