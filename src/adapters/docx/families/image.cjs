'use strict';

const { norm, textUnits, tablesContent } = require('../inventory.cjs');
const { pendingRevisionTargetGate } = require('./doc-level-revision-exemption.cjs');
const { parseImageId, near, ANCHOR_RE } = require('../image-id-xml.cjs'); // structured image addressing: the structured image id
const { isExemptObjectEdit, withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');

/**
 * DOCX `image` family (GH #268c, post-M7 NEW_CAPABILITY): set_image_size, set_image_wrap.
 *
 * Source: docs/GH268-DOCX-IMAGES-READ-INVENTORY-WRITE-RESEARCH.md section 3 (static sdkjs reading) +
 * test/live/docx-images-probe.live.cjs (the measured LIVE run, R3 SetSize / R4 SetWrappingStyle). No
 * joskapista44 source oracle exists for images (the source never covered this surface) -- this is a
 * NEW_CAPABILITY family, same placement rule as set_page_setup/format_table above it.
 *
 * ADDRESSING (owner decision, GH #268c's own decision doc section "Addressing"): the
 * read_images row's `docPr.id` / `name` are EDITOR-SESSION-LOCAL (g268v1 LIVE) and were dropped from
 * the row entirely (GH #268b's own drop-id-name commit) -- so neither this family nor its caller may
 * address an image by id/name. Two selector shapes instead, exactly one required:
 *   { paragraph, ordinal? }  the `ordinal`-th (1-based, default 1) image whose PARENT PARAGRAPH text
 *                            (exact, `norm()`-compared) equals `paragraph`, counted in document order
 *                            across every paragraph with that text (ordinal disambiguates images that
 *                            share one paragraph; it is not a claim that the paragraph itself is unique)
 *   { index }                the document-level index read_images itself returns (`GetAllImages()`
 *                            order) -- valid for ONE read only, same as read_images' own scope note
 * Both shapes are re-resolved against a FRESH read_images observation at classify/resolve time (the
 * adapter's own per-operation observation, never a cached one) -- "verified with a fresh read_images
 * before write" falls out of the framework's existing fresh-observation contract, the same way
 * header-footer.cjs's `section: {index, of}` re-checks the section count on every call.
 *
 * GH #375 (LIVE r1): a group-shape (or locked-canvas) child image is never in
 * `read_images`' main `images` list (docx-images-read.cjs's own header explains why) -- it is listed
 * separately, in `groupShapeImages`, which has NO `index` at all. Neither selector shape above can
 * therefore ever resolve to one: `{index}` only ever searches `images`, and `{paragraph, ordinal}`
 * only ever counts matches inside `images` too -- a group child is structurally unreachable by any of
 * the four intents below, not by an added refusal but by never being an eligible target in the first
 * place. `targetRow()`'s paragraph branch DOES consult `groupShapeImages` -- only to NAME the FAIL_CLOSED
 * reason precisely ('image-inside-group-shape-not-addressable') when a paragraph's only image(s) live
 * there, instead of the generic 'image-paragraph-ordinal-not-found'.
 *
 * SCOPE (what this v1 ships, what it refuses):
 *   set_image_size   SetSize(widthEmu, heightEmu) -- LIVE-measured (R3, docx-images-probe.live.cjs):
 *                     applied to an INLINE image (imgs[0]), reopened, both widthEmu/heightEmu
 *                     reflect the new value, the getters agree with the ToJSON extent. The static
 *                     source shows ONE codepath (getParaDrawing().setExtent + the xfrm ext) with no
 *                     placement branch, so this release does not restrict by placement -- but only
 *                     the inline case is LIVE-proven; the decision doc section 2 states this plainly.
 *                     No aspect-ratio lock, no crop (research doc section 7 point 2).
 *   set_image_wrap    SetWrappingStyle(wrap) -- `wrap: 'square'` FROM an inline source (R4 measured
 *                     exactly that one transition: inline -> anchor via 'square'), PLUS (GH #426 U1
 *                     LIVE, prod /7) all five of tight/through/topAndBottom/behind/inFront, called
 *                     DIRECTLY on the engine on an already-anchored, non-default-positioned image:
 *                     position and the four wrap distances survive every one. Re-wrapping an
 *                     ALREADY-anchored image to any of these six values is therefore now accepted
 *                     too (the engine-level guard loosened from inline-only to inline-or-anchor) --
 *                     reverting anchor -> inline is still refused (no supported wrap value means
 *                     that; it was never asked for). 'tight'/'through' flip the anchor's own
 *                     behindDoc 0->1 as a measured, unrequested side effect -- named in the
 *                     commandBody's own returned `sideEffects`, never silently; there is no public
 *                     SetBehindDoc to restore it. No position-setting (research doc section 7
 *                     point 3).
 *
 * GH #440 U2 (docs/evidence/gh426-image-wrap-distances-20261113, docs/evidence/gh406-gh407-image-
 * anchor-alttext-20261110, and this unit's own U1 technique probe, prod DS LIVE PASS): set_image_
 * position -- SetHorAlign('margin'/'page'/'column', left|center|right|inside|outside) OR
 * SetHorPosition('margin'/'page'/'column', offsetEmu), and the SAME pair vertically
 * (SetVerAlign('margin'/'page'/'paragraph', top|center|bottom|inside|outside) OR SetVerPosition),
 * on the SAME two selector shapes every other image intent uses. REQUIRES an already-floating
 * (anchor) source -- every LIVE measurement of these four setters on an image first called
 * SetWrappingStyle; an inline target refuses NAMED ('image-position-requires-floating-source'),
 * the caller anchors it first with set_image_wrap('square'). 'character' (horizontal) / 'line'
 * (vertical) are NOT offered: never LIVE-measured on an image. Retry: already at the requested
 * position (align by string equality, offset by +-1 EMU, the GH #426 U2 ToJSON rounding
 * tolerance) is SATISFIED, never re-applied. No group-child support (GROUP_CHILD_SUPPORTED_
 * INTENTS does not list it) -- the generic 'group-child-intent-unsupported' refusal applies.
 *
 * GH #296: delete_image and replace_image, on the SAME two selector shapes plus an optional
 * `selector.part` assertion ('body' | 'header:<s>:<default|title|even>' | 'footer:...', the
 * read_images row's own GH #306b `part` label -- `index` counts header/footer images too, so a caller
 * that wants to be sure which part it hits names it; a mismatch is FAIL_CLOSED, never re-targeted).
 * LIVE-measured (test/live/docx-gh296-image-replace-delete-probe.live.cjs, run p296-r1, 6/6 PASS, and
 * the body rounds of docx-images-probe.live.cjs R5/R6):
 *   delete_image    ApiDrawing.Delete() -- header default + even (inline) and a body floating image:
 *                   the drawing leaves the stored part, the part's own text stays, every other image
 *                   and the body are unchanged.
 *   replace_image   doc.ReplaceDrawing(old, Api.CreateImage(source, w, h), true) -- footer default
 *                   (PNG -> JPEG, old size), header title (new size), body inline and body floating
 *                   (the anchor/square placement kept): the stored media bytes sha256-match the new
 *                   input, the position, placement and every other image unchanged. `source` is a
 *                   data:image/png|jpeg base64 URI (insert_image's own contract); widthEmu/heightEmu
 *                   are both given or both omitted (omitted = the image keeps its current size).
 * Both re-check the image inside the sandbox (paragraph text, extent, drawingType -- the fingerprint the
 * fresh resolve just read) and return a RECEIPT ({ ok: true } only when every guard passed AND the
 * engine call returned true; the driver's `publicReceipt` rule). VERIFY LIMIT, named: the in-session
 * read carries no image bytes, so L1 for replace_image proves position, placement and size plus the
 * receipt -- the bytes themselves are proven by the LIVE harness from the stored file. A retry is never
 * SATISFIED: a landed delete_image retried is FAIL_CLOSED (the image is gone, the selector misses), a
 * landed replace_image retried replaces again with the same bytes (same end state).
 */

const INTENTS = Object.freeze(['set_image_size', 'set_image_wrap', 'set_image_position', 'set_image_wrap_distances', 'delete_image', 'replace_image']);
const { planWrapDistances } = require('./wrap-distances-fields.cjs'); // GH #466 U1-G5
const { setDistancesArgs } = require('../wrap-distance-xml.cjs'); // GH #466 U1-G5
const EDIT_INTENTS = Object.freeze(['delete_image', 'replace_image']);
// GH #440 U2: set_image_position. relativeTo sets are the MEASURED ones only -- 'character'
// (horizontal) and 'line' (vertical) are NEVER offered: not LIVE-measured on an image, and this
// family's own discipline (SUPPORTED_WRAP's own header comment) is never to ship a value
// speculatively. Align values: 'left'/'center'/'right' + 'top'/'center'/'bottom' are the exact
// set the U1 technique probe (prod DS, PASS) + GH #306 part 4 measured on an image.
// GH #440 U2 kor4 (decision A, zero, LIVE finding on prod): 'inside'/'outside'
// are NOT offered on EITHER axis -- the engine does not refuse the setter call (it returns true,
// `verifyPrimitive`'s own fail-closed guard never fires), it SILENTLY stores a DIFFERENT value
// instead (measured 12/12, every relativeTo frame on both axes: horizontal inside/outside -> the
// stored wp:align is 'left'; vertical inside/outside -> 'center'). The original design intent
// (this comment's own prior wording: "if the engine refuses either, the write never lands") was
// therefore wrong about the failure MODE, not just untested -- a refusal would have been safe;
// a silent substitution is not, and offering the value anywhere in the schema would mean a
// caller's request for 'outside' lands as 'left' with no refusal, no verify failure, nothing to
// catch it. Removed from the schema entirely, both axes, until a DS version is measured to store
// them correctly.
const POSITION_H_RELATIVE = Object.freeze(['page', 'margin', 'column']);
const POSITION_V_RELATIVE = Object.freeze(['page', 'margin', 'paragraph']);
const POSITION_H_ALIGN = Object.freeze(['left', 'center', 'right']);
const POSITION_V_ALIGN = Object.freeze(['top', 'center', 'bottom']);
// GH #426 U1 LIVE (prod /7, zero): SetWrappingStyle measured correct for all five of these,
// directly on the engine, on an already-anchored (non-inline) source -- position and the four
// wrap distances survive every transition. 'tight'/'through' flip the anchor's own behindDoc
// 0->1 as an unrequested side effect (publicly un-settable back -- no SetBehindDoc exists); the
// commandBody below names this in its own returned `sideEffects`, never silently.
const SUPPORTED_WRAP = Object.freeze(['square', 'tight', 'through', 'topAndBottom', 'behind', 'inFront']);
// the SAME source contract as image-insert.cjs (that module requires this one, so the literal is repeated, not imported)
const SOURCE_RE = /^data:image\/(png|jpeg);base64,[A-Za-z0-9+/]+=*$/;
const PART_RE = /^(body|(header|footer):\d+:(default|title|even))$/;
// GH #466 U1-G9: set_image_size / set_image_position take an OPTIONAL part-scoped selector { part: body | header | footer, section (0-based, header / footer), kind: default | title | even (default 'default') } -- the
// resolution then searches ONLY that part (the same host text in the body and in a header is told apart by `part`); without `part` the selector, the resolution and the dispatch are byte-for-byte the previous ones.
const PART_SCOPED_INTENTS = Object.freeze(['set_image_size', 'set_image_position']);
const PART_NAMES = Object.freeze(['body', 'header', 'footer']);
const PART_KINDS = Object.freeze(['default', 'title', 'even']);
function planPartScope(sel, step, index) {
  if (!PART_NAMES.includes(sel.part)) return { detail: `step ${index}: ${step.intent} selector.part must be one of ${PART_NAMES.join(', ')}` };
  if (sel.part === 'body') {
    if (sel.section !== undefined || sel.kind !== undefined) return { detail: `step ${index}: ${step.intent} selector.part 'body' takes no section / kind` };
    return { scope: Object.freeze({ part: 'body', section: null, kind: null }), label: 'body' };
  }
  if (!Number.isInteger(sel.section) || sel.section < 0) return { detail: `step ${index}: ${step.intent} selector.part '${sel.part}' requires selector.section, a non-negative integer (0-based)` };
  const kind = sel.kind === undefined ? 'default' : sel.kind;
  if (!PART_KINDS.includes(kind)) return { detail: `step ${index}: ${step.intent} selector.kind must be one of ${PART_KINDS.join(', ')}` };
  return { scope: Object.freeze({ part: sel.part, section: sel.section, kind }), label: `${sel.part}:${sel.section}:${kind}` };
}

/**
 * GH #485 U3 Unit C (owner-authorized): a group-shape child image, resolved by
 * { paragraph, groupChildIndex } -- NEVER with `index` (a group child is never in `images[]` at
 * all, the header comment above already explains why) and, in THIS delivery, never with
 * `ordinal` either: `groupShapeImages` carries no per-GROUP identity today (each row is per
 * CHILD, and two groups sharing one paragraph would both start their own children at
 * groupChildIndex 0 with no field to tell the groups apart) -- adding `ordinal` without a way to
 * verify it against a fresh read would be an unobservable selector field, which the fresh-
 * observation contract this family already follows (header comment, "Both shapes are
 * re-resolved against a FRESH read_images observation") does not allow. `targetGroupChildRow()`
 * below refuses NAMED (`group-child-target-ambiguous`) if more than one group sharing the
 * paragraph text ever produces the same groupChildIndex, rather than silently picking one.
 * set_image_size and replace_image both accept this shape (the follow-up measurement that
 * decided replace_image is documented at the Bridge handler itself, ds-bridge.cjs); delete_image
 * and set_image_wrap still refuse it, each with its own named reason.
 */
// GH #485 U3 Unit C: a groupChildIndex selector on an intent this release does not support for a
// group child refuses NAMED, per intent -- never one generic message, so a caller can tell
// delete/wrap apart.
const GROUP_CHILD_UNSUPPORTED_REASON = Object.freeze({
  delete_image: 'group-child-delete-unsupported',
  set_image_wrap: 'group-child-wrap-unsupported',
});
const GROUP_CHILD_SUPPORTED_INTENTS = Object.freeze(['set_image_size', 'replace_image']);
function planGroupChildSelector(sel, step, index) {
  if (!GROUP_CHILD_SUPPORTED_INTENTS.includes(step.intent)) {
    const reason = GROUP_CHILD_UNSUPPORTED_REASON[step.intent] || 'group-child-intent-unsupported';
    return { detail: `step ${index}: ${reason} -- ${step.intent} selector.groupChildIndex is only valid with ${GROUP_CHILD_SUPPORTED_INTENTS.join(' / ')} in this release` };
  }
  if (sel.ordinal !== undefined) return { detail: `step ${index}: ${step.intent} selector.groupChildIndex does not support ordinal in this release (groupShapeImages carries no per-group identity to verify it against)` };
  if (sel.part !== undefined) return { detail: `step ${index}: ${step.intent} selector.groupChildIndex does not support selector.part` };
  if (typeof sel.paragraph !== 'string' || !norm(sel.paragraph)) return { detail: `step ${index}: ${step.intent} selector.groupChildIndex requires a non-empty selector.paragraph` };
  if (!Number.isInteger(sel.groupChildIndex) || sel.groupChildIndex < 0) return { detail: `step ${index}: ${step.intent} selector.groupChildIndex must be a non-negative integer` };
  return { selector: Object.freeze({ paragraph: sel.paragraph, groupChildIndex: sel.groupChildIndex }) };
}

/** The selector shape every image intent shares -> { selector } or { detail }. */
/**
 * Structured image addressing: `{ imageId [, idAnchor] }` -- the STRUCTURED image identifier read_images returns (the STORED wp:docPr@id + the part label, `body#4` / `header:0:default#1`; image-id-xml.cjs). It is a THIRD, exclusive way to name an image beside
 * { index } and { paragraph, ordinal? } (those are unchanged, byte for byte). `idAnchor` is the optional state fingerprint read_images returned beside the ids; `imageRef` is INTERNAL -- the write handler resolves the id against the
 * saved package it starts from and sets it ({ part, nth, count, cx, cy, ... }); the family then finds the live row by (part label, n-th row of the part) and CONFIRMS it by extent -- an id nobody resolved is a named refusal at classify, never a guess.
 * No part / section / kind / ordinal / groupChildIndex beside it (the id already names the part).
 */
function planImageIdSelector(sel, step, index) {
  const extra = Object.keys(sel).filter(k => !['imageId', 'idAnchor', 'imageRef'].includes(k));
  if (extra.length) return { detail: `step ${index}: ${step.intent} selector.imageId cannot be combined with selector.${extra[0]} (the id names the part and the image)` };
  if (!parseImageId(sel.imageId)) return { detail: `step ${index}: ${step.intent} selector.imageId must be an id read_images returned ('body#<n>' or '<header|footer>:<section>:<default|title|even>#<n>')` };
  if (sel.idAnchor !== undefined && !(typeof sel.idAnchor === 'string' && ANCHOR_RE.test(sel.idAnchor))) return { detail: `step ${index}: ${step.intent} selector.idAnchor must be the 16-hex anchor read_images returned` };
  return { selector: Object.freeze({ imageId: sel.imageId, ...(sel.idAnchor !== undefined ? { idAnchor: sel.idAnchor } : {}), ...(sel.imageRef !== undefined ? { imageRef: Object.freeze({ ...sel.imageRef }) } : {}) }) };
}

function planSelector(step, index) {
  const sel = step.selector;
  if (!sel || typeof sel !== 'object') return { detail: `step ${index}: ${step.intent} requires a selector` };
  if (sel.imageId !== undefined) return (sel.index !== undefined || sel.paragraph !== undefined || sel.groupChildIndex !== undefined)
    ? { detail: `step ${index}: ${step.intent} selector must name exactly one of imageId, index or paragraph` } : planImageIdSelector(sel, step, index);
  if (sel.groupChildIndex !== undefined) {
    if (sel.index !== undefined) return { detail: `step ${index}: ${step.intent} selector cannot name both index and groupChildIndex` };
    return planGroupChildSelector(sel, step, index);
  }
  if ((sel.index !== undefined) === (sel.paragraph !== undefined)) return { detail: `step ${index}: ${step.intent} selector must name exactly one of index or paragraph` };
  const located = sel.index !== undefined ? planIndexSelector(sel, step, index) : planParagraphSelector(sel, step, index);
  if (!located.detail && sel.part === undefined && (sel.section !== undefined || sel.kind !== undefined)) return { detail: `step ${index}: ${step.intent} selector.section / selector.kind need selector.part` };
  if (located.detail || sel.part === undefined) return located;
  // GH #466 U1-G9: the part-scoped selector of set_image_size / set_image_position (the other non-edit intents refuse `part` below)
  if (PART_SCOPED_INTENTS.includes(step.intent)) {
    const sc = planPartScope(sel, step, index);
    if (sc.detail) return { detail: sc.detail };
    return { selector: Object.freeze({ ...located.selector, part: sc.label, partScope: sc.scope }) };
  }
  // GH #296: the part assertion (header comment)
  if (!EDIT_INTENTS.includes(step.intent)) return { detail: `step ${index}: ${step.intent} selector.part is only valid with ${EDIT_INTENTS.join(' / ')}` };
  if (typeof sel.part !== 'string' || !PART_RE.test(sel.part)) return { detail: `step ${index}: ${step.intent} selector.part must be 'body' or '<header|footer>:<section>:<default|title|even>' (the read_images row's own part label)` };
  return { selector: Object.freeze({ ...located.selector, part: sel.part }) };
}

function planIndexSelector(sel, step, index) {
  if (sel.ordinal !== undefined) return { detail: `step ${index}: ${step.intent} selector.ordinal is only valid with paragraph, not index` };
  if (!Number.isInteger(sel.index) || sel.index < 0) return { detail: `step ${index}: ${step.intent} selector.index must be a non-negative integer` };
  return { selector: Object.freeze({ index: sel.index }) };
}

function planParagraphSelector(sel, step, index) {
  if (typeof sel.paragraph !== 'string' || !norm(sel.paragraph)) return { detail: `step ${index}: ${step.intent} selector.paragraph must be a non-empty string` };
  const ordinal = sel.ordinal === undefined ? 1 : sel.ordinal;
  if (!Number.isInteger(ordinal) || ordinal < 1) return { detail: `step ${index}: ${step.intent} selector.ordinal must be a positive integer` };
  return { selector: Object.freeze({ paragraph: sel.paragraph, ordinal }) };
}

/** GH #296: replace_image's own fields on top of the shared base. */
function planReplace(step, index, base) {
  if (typeof step.source !== 'string' || !SOURCE_RE.test(step.source)) return { ok: false, detail: `step ${index}: replace_image source must be a data:image/png;base64,... or data:image/jpeg;base64,... URI -- an external URL is never accepted` };
  const hasW = step.widthEmu !== undefined;
  if (hasW !== (step.heightEmu !== undefined)) return { ok: false, detail: `step ${index}: replace_image takes widthEmu and heightEmu together, or neither (neither = keep the current size)` };
  const positive = v => Number.isInteger(v) && v >= 1;
  if (hasW && !(positive(step.widthEmu) && positive(step.heightEmu))) return { ok: false, detail: `step ${index}: replace_image widthEmu / heightEmu must be positive integers` };
  // GH #485 U3 Unit C follow-up: a group child's own replace was only ever measured as a pure
  // media swap (the Bridge handler never touches spPr.xfrm) -- a request also naming widthEmu/
  // heightEmu refuses NAMED here, before the group-child Bridge path is ever reached, rather than
  // silently ignoring the size fields.
  if (base.selector.groupChildIndex !== undefined && hasW) return { ok: false, detail: `step ${index}: replace_image selector.groupChildIndex does not support widthEmu/heightEmu in this release (a group child's own replace is a pure media swap -- use set_image_size separately if a resize is also needed)` };
  return { ok: true, operation: { ...base, source: step.source, ...(hasW ? { widthEmu: step.widthEmu, heightEmu: step.heightEmu } : {}) } };
}

/** GH #440 U2: one axis of set_image_position -- exactly one of { relativeTo, offsetEmu } or
 * { relativeTo, align }, never both/neither (the same XOR discipline every selector in this file
 * already follows). `label` names the axis in the refusal text ('horizontal' | 'vertical'). */
function planAxis(obj, relSet, alignSet, label, step, index) {
  if (!obj || typeof obj !== 'object' || Array.isArray(obj)) return { detail: `step ${index}: ${step.intent}.${label} requires an object` };
  if (!relSet.includes(obj.relativeTo)) return { detail: `step ${index}: ${step.intent}.${label}.relativeTo must be one of ${relSet.join(', ')} (the measured reference frames)` };
  const hasOffset = obj.offsetEmu !== undefined;
  const hasAlign = obj.align !== undefined;
  if (hasOffset === hasAlign) return { detail: `step ${index}: ${step.intent}.${label} must name exactly one of offsetEmu or align` };
  if (hasOffset) {
    if (!Number.isInteger(obj.offsetEmu)) return { detail: `step ${index}: ${step.intent}.${label}.offsetEmu must be an integer` };
    return { value: { rel: obj.relativeTo, align: null, offsetEmu: obj.offsetEmu } };
  }
  if (!alignSet.includes(obj.align)) return { detail: `step ${index}: ${step.intent}.${label}.align must be one of ${alignSet.join(', ')}` };
  return { value: { rel: obj.relativeTo, align: obj.align, offsetEmu: null } };
}

function planPosition(step, index) {
  const h = planAxis(step.horizontal, POSITION_H_RELATIVE, POSITION_H_ALIGN, 'horizontal', step, index);
  if (h.detail) return { detail: h.detail };
  const v = planAxis(step.vertical, POSITION_V_RELATIVE, POSITION_V_ALIGN, 'vertical', step, index);
  if (v.detail) return { detail: v.detail };
  return { value: Object.freeze({ hRel: h.value.rel, hAlign: h.value.align, hOffsetEmu: h.value.offsetEmu, vRel: v.value.rel, vAlign: v.value.align, vOffsetEmu: v.value.offsetEmu }) };
}

function plan(step, index) {
  if (!INTENTS.includes(step.intent)) return { ok: false, detail: `step ${index}: ${step.intent} is not an image intent` };
  const sel = planSelector(step, index);
  if (sel.detail) return { ok: false, detail: sel.detail };
  const base = { id: step.id || `s${index}`, intent: step.intent, selector: sel.selector, preservationMode: 'PRIMITIVE_INTEGRAL', ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}) };
  if (step.intent === 'delete_image') return { ok: true, operation: base };
  if (step.intent === 'replace_image') return planReplace(step, index, base);
  if (step.intent === 'set_image_size') {
    if (!Number.isInteger(step.widthEmu) || step.widthEmu < 1) return { ok: false, detail: `step ${index}: set_image_size requires a positive integer widthEmu` };
    if (!Number.isInteger(step.heightEmu) || step.heightEmu < 1) return { ok: false, detail: `step ${index}: set_image_size requires a positive integer heightEmu` };
    return { ok: true, operation: { ...base, widthEmu: step.widthEmu, heightEmu: step.heightEmu } };
  }
  if (step.intent === 'set_image_wrap_distances') {
    // GH #466 U1-G5: the four wrap distances of an already-floating image (ApiDrawing.SetDistances, argument order MEASURED (left, top, right, bottom)); no other field
    const extra = Object.keys(step).filter(k => !['intent', 'id', 'dependsOn', 'selector', 'distances'].includes(k));
    if (extra.length) return { ok: false, detail: `field-unsupported: step ${index} (set_image_wrap_distances).${extra[0]}` };
    const d = planWrapDistances(step, index);
    if (d.detail) return { ok: false, detail: d.detail };
    return { ok: true, operation: { ...base, distances: d.distances } };
  }
  if (step.intent === 'set_image_position') {
    const pos = planPosition(step, index);
    if (pos.detail) return { ok: false, detail: pos.detail };
    return { ok: true, operation: { ...base, ...pos.value } };
  }
  if (!SUPPORTED_WRAP.includes(step.wrap)) return { ok: false, detail: `step ${index}: set_image_wrap only supports wrap: ${SUPPORTED_WRAP.join(', ')} in this release (the other SetWrappingStyle values are NEM-MÉRT)` };
  return { ok: true, operation: { ...base, wrap: step.wrap } };
}

// ---- the observation ----------------------------------------------------------------------------

const fieldReadable = v => !(typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0);

/** The images read, or null (unread / genuinely absent list). */
function imageRows(primary) {
  const d = primary && primary.document;
  const imgs = d ? d.images : undefined;
  return Array.isArray(imgs) ? imgs : null;
}

/** GH #375: the group-shape (or locked-canvas) child images read, or [] (unread / genuinely absent
 * list). Purely diagnostic -- it has no `index` and is never a target itself, only used below to
 * sharpen a paragraph-selector's FAIL_CLOSED reason when that paragraph's only image(s) are ones
 * no image write intent can ever resolve (they are not, and will never be, in `imageRows()` above). */
function groupShapeImageRows(primary) {
  const d = primary && primary.document;
  const g = d ? d.groupShapeImages : undefined;
  return Array.isArray(g) ? g : [];
}

/** The ONE row op.selector names, from a FRESH observation -- never cached across calls. */
/** the way out of a part-less ambiguity: `selector.part` only where the intent HAS one (set_image_size / set_image_position), `selector.index` everywhere else (the other image intents and set_z_order kind:image) */
function ambiguityHint(intent) {
  return PART_SCOPED_INTENTS.includes(intent) ? 'name selector.part (body | header | footer + section + kind) to say which image' : 'name selector.index (the image index read_images reports) to say which image';
}

/** Structured image addressing: the live row an `imageRef` ({ part, nth, count, cx, cy }, set by the write handler from the saved package) names: the n-th row of that part label in `index` order, CONFIRMED by the part's row count and the extent (+-2 EMU, the rounding of the live read) */
function rowOfImageRef(rows, ref, after = false) {
  const inPart = rows.filter(r => r.part === ref.part).sort((a, b) => a.index - b.index);
  // the AFTER state is the write's own result: the extent (set_image_size / replace_image) and the part's row count (a delete) legitimately moved, so only the position in the part names the row there; the confirmation is the BEFORE state's
  if (after) return inPart[ref.nth] ? { ok: true, row: inPart[ref.nth], rows } : { ok: false, reason: 'image-id-stale-position', rows };
  if (inPart.length !== ref.count) return { ok: false, reason: 'image-id-stale-part-count', expected: ref.count, got: inPart.length, rows };
  const row = inPart[ref.nth];
  if (!row) return { ok: false, reason: 'image-id-stale-position', rows };
  if (!near(row.widthEmu, ref.cx) || !near(row.heightEmu, ref.cy)) return { ok: false, reason: 'image-id-stale-extent', rows };
  return { ok: true, row, rows };
}

function targetRow(primary, op, phase = 'before') {
  const rows = imageRows(primary);
  if (!rows) {
    const d = primary && primary.document;
    return { ok: false, reason: typeof (d && d.images) === 'string' ? d.images : 'images-unreadable' };
  }
  if (op.selector.imageId !== undefined) return op.selector.imageRef ? rowOfImageRef(rows, op.selector.imageRef, phase === 'after') : { ok: false, reason: 'image-id-not-resolved', rows };
  let found;
  if (op.selector.index !== undefined) {
    const row = rows.find(r => r.index === op.selector.index);
    found = row ? { ok: true, row, rows } : { ok: false, reason: 'image-index-not-found', rows };
  } else {
    const want = norm(op.selector.paragraph);
    const scoped = !!op.selector.partScope; // GH #466 U1-G9: search ONLY the named part (a body paragraph of the same text is never a candidate)
    const matches = rows.filter(r => fieldReadable(r.paragraph) && norm(r.paragraph) === want && (!scoped || r.part === op.selector.part));
    // GH #466 U1-G9 (prod LIVE finding): WITHOUT `part`, a host text that matches images in MORE THAN ONE part (the body AND a header / footer) used to resolve to whichever the engine lists first -- a call that
    // reads as a body call silently changed a header image. For the part-aware intents that ambiguity is now a NAMED refusal (the parts are listed, `part` is the way out); ONE part only = unchanged.
    // GH #466 U1-G9b: the SAME refusal for EVERY image intent that resolves through this function (set_image_wrap / set_image_wrap_distances / delete_image / replace_image too -- the destructive pair
    // could silently delete / replace another part's image). Only the refusal: `part` addressing stays with set_image_size / set_image_position. A delete / replace that NAMES a `part` (the GH #296
    // part ASSERTION) is not part-less: the assertion is checked against the picked row, so it stays as it was.
    // GH #466 U1-G9c: set_z_order kind:image resolves its image through THIS function too (z-order.cjs targetRowFor) -- the SAME refusal, the z-order family names it on its own evidence path.
    if (!scoped && op.selector.part === undefined && (INTENTS.includes(op.intent) || (op.intent === 'set_z_order' && op.kind === 'image'))) {
      const parts = [...new Set(matches.map(r => r.part))];
      if (parts.length > 1) return { ok: false, reason: 'image-selector-ambiguous-across-parts', parts, matchCount: matches.length, rows };
    }
    const row = matches[op.selector.ordinal - 1];
    if (row) {
      found = { ok: true, row, rows };
    } else if (matches.length === 0 && groupShapeImageRows(primary).some(r => fieldReadable(r.paragraph) && norm(r.paragraph) === want)) {
      // GH #375: this paragraph has no addressable image (zero matches here) but DOES have one inside
      // a group shape -- name that specifically, not the generic "not found", so the caller is told WHY.
      found = { ok: false, reason: 'image-inside-group-shape-not-addressable', matchCount: 0, rows };
    } else if (scoped && matches.length === 0) {
      // the named part holds no image with this host text -- NEVER a fallback to another part; a section the document does not have is named separately
      const secs = primary && primary.document && primary.document.sections;
      const sc = op.selector.partScope;
      found = Array.isArray(secs) && sc.part !== 'body' && sc.section >= secs.length
        ? { ok: false, reason: 'image-part-section-not-found', sectionCount: secs.length, matchCount: 0, rows }
        : { ok: false, reason: 'image-not-in-part', part: op.selector.part, matchCount: 0, rows };
    } else {
      found = { ok: false, reason: 'image-paragraph-ordinal-not-found', matchCount: matches.length, rows };
    }
  }
  // GH #296: selector.part is an assertion on the row the selector found, never a re-targeting
  if (found.ok && op.selector.part !== undefined && found.row.part !== op.selector.part) return { ok: false, reason: 'image-part-mismatch', rows };
  return found;
}

/** GH #485 U3 Unit C: the ONE groupShapeImages row op.selector.{paragraph,groupChildIndex} names, from a FRESH observation --
 * never cached across calls, the SAME discipline targetRow() above follows. Ambiguous (more than one group sharing the
 * paragraph text producing the SAME groupChildIndex) is a NAMED refusal, never a guessed pick. */
function targetGroupChildRow(primary, op) {
  const rows = groupShapeImageRows(primary);
  const d = primary && primary.document;
  if (!Array.isArray(d && d.groupShapeImages)) return { ok: false, reason: typeof (d && d.groupShapeImages) === 'string' ? d.groupShapeImages : 'group-shape-images-unreadable' };
  const want = norm(op.selector.paragraph);
  const matches = rows.filter(r => fieldReadable(r.paragraph) && norm(r.paragraph) === want && r.groupChildIndex === op.selector.groupChildIndex);
  if (matches.length === 0) return { ok: false, reason: 'group-child-target-not-found' };
  if (matches.length > 1) return { ok: false, reason: 'group-child-target-ambiguous', matchCount: matches.length };
  return { ok: true, row: matches[0] };
}

/** GH #485 U3 Unit C: true for an op whose selector carries groupChildIndex -- the one point every classify/resolve/lower/verify
 * function below branches on, BEFORE touching targetRow()/imageRows() at all (a group child is never in that list). */
const isGroupChildOp = op => !!(op && op.selector && op.selector.groupChildIndex !== undefined);

/** GH #485 U3 Unit C: classify for a groupChildIndex target -- cx/cy on the groupShapeImages row are already EMU (Unit B,
 * docx-images-read.cjs's own mmToEmu), the SAME unit set_image_size's normal (non-group) branch already compares against.
 * GH #485 U3 Unit C follow-up: replace_image has no byte-content field on this row to compare (the SAME documented
 * limitation the non-group replace_image already has, classifyEdit's own header) -- a readable child is always APPLY,
 * never SATISFIED, the SAME idempotency semantics classifyEdit already uses for delete/replace. */
// GH #485 U3 Unit C / G0 (review finding): checked FIRST, before any target-
// matching work, the SAME order hyperlink-remove.cjs's own classify() already uses for its
// runtime gate -- a missing /10 capability is a NAMED, pre-dispatch refusal (FAIL_CLOSED, never
// reaching dispatchQueue, so no mutation-generation bump happens either), not the
// DISPATCHED_OUTCOME_UNKNOWN a LIVE run found before this fix (the Bridge-write-gate script
// itself refuses correctly, but only AFTER the generation already bumped). Reads
// primary.internalGate.groupChildImageResizeBridge/groupChildImageReplaceBridge (inventory.cjs's
// own widened whitelist copy, widened alongside this fix -- see its own comment).
const GROUP_CHILD_GATE_KEY = Object.freeze({ set_image_size: 'groupChildImageResizeBridge', replace_image: 'groupChildImageReplaceBridge' });
const GROUP_CHILD_GATE_REASON = Object.freeze({ set_image_size: 'group-child-image-resize-bridge-write-runtime-not-proven', replace_image: 'group-child-image-replace-bridge-write-runtime-not-proven' });
function classifyGroupChild(primary, op) {
  const gateKey = GROUP_CHILD_GATE_KEY[op.intent];
  if (gateKey && (!primary || !primary.internalGate || primary.internalGate[gateKey] !== true)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: GROUP_CHILD_GATE_REASON[op.intent] } };
  }
  const t = targetGroupChildRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: t.reason, ...(t.matchCount !== undefined ? { matchCount: t.matchCount } : {}) } };
  const row = t.row;
  // GH #485 G1 (LIVE finding, a code-read): inventory.cjs's groupShapeImageRowOf()
  // renames the driver's raw `cx`/`cy` to `widthEmu`/`heightEmu` -- the SAME convention
  // imageRowOf() already uses for the top-level (non-group) `images[]` rows (its own header
  // comment names it explicitly: "the SAME field names/renaming as imageRowOf"). This family's
  // group-child functions read `row.cx`/`row.cy` directly -- the driver's RAW name, never
  // reaching the normalized primary a real task actually observes (every offline test here
  // hand-builds `primary` with `cx`/`cy` directly, bypassing inventory.cjs's real normalization,
  // the SAME reason the GH #481 companion bug stayed hidden). Fixed to the normalized names.
  // GH #485 G1 round 4 (reviewer-named gap): fieldReadable() only rejects the UNOBSERVABLE: string
  // sentinel -- it treats null/undefined as readable, which would let an unreadable size through
  // to APPLY/SATISFIED comparisons that can never actually match. Number.isInteger() rejects all
  // three (the sentinel string, null, and undefined), so it replaces fieldReadable() here.
  if (!Number.isInteger(row.widthEmu) || !Number.isInteger(row.heightEmu)) return { state: 'FAIL_CLOSED', evidence: { reason: 'group-child-image-size-unreadable', groupChildIndex: row.groupChildIndex } };
  if (op.intent === 'replace_image') return { state: 'APPLY', evidence: { groupChildIndex: row.groupChildIndex } };
  if (row.widthEmu === op.widthEmu && row.heightEmu === op.heightEmu) return { state: 'SATISFIED', evidence: { groupChildIndex: row.groupChildIndex, widthEmu: row.widthEmu, heightEmu: row.heightEmu } };
  return { state: 'APPLY', evidence: { groupChildIndex: row.groupChildIndex } };
}

// ---- classify / resolve -------------------------------------------------------------------------

/** GH #426 U2 LIVE (prod /7, zero): the write-side `op.wrap` request value does not always equal
 * the read_images row's own `wrap` string -- measured PER VALUE, never assumed across the board:
 *   square/tight/through  ->  row.wrap reads back the LITERAL request string (measured: an
 *                              anchored-source tight/through write APPLIED with row.wrap equal
 *                              to the request)
 *   topAndBottom          ->  row.wrap reads back 'top_and_bottom' (snake_case -- ToJSON's own
 *                              serialization; the SAME quirk GH #309's shape evidence already
 *                              showed, here confirmed for images too)
 *   behind / inFront      ->  row.wrap reads back 'none' EITHER way (no wrap element is stored
 *                              for either -- <wp:wrapNone/>); the anchor's own behindDoc
 *                              true/false is the ONLY distinguishing field, so it is part of
 *                              THIS check, not a separate one
 * read_images' own `wrap` field is UNCHANGED by this (the public read contract still reports
 * whatever ToJSON names) -- only this write-side match knows the translation. */
function wrapMatches(row, wrap) {
  if (wrap === 'behind' || wrap === 'inFront') {
    if (!fieldReadable(row.wrap) || typeof row.behindDoc !== 'boolean') return false;
    return row.wrap === 'none' && row.behindDoc === (wrap === 'behind');
  }
  if (!fieldReadable(row.wrap)) return false;
  return row.wrap === (wrap === 'topAndBottom' ? 'top_and_bottom' : wrap);
}

/** GH #296: the fingerprint the sandbox re-checks must be readable; a retry is never SATISFIED (header comment). */
function classifyEdit(row) {
  const readable = [row.paragraph, row.widthEmu, row.heightEmu, row.placement, row.part].every(fieldReadable) && (row.placement === 'inline' || row.placement === 'floating');
  return readable ? { state: 'APPLY', evidence: { index: row.index, part: row.part } } : { state: 'FAIL_CLOSED', evidence: { reason: 'image-fingerprint-unreadable', index: row.index } };
}

/** GH #440 U2: does the row's CURRENT read-back position already equal what op requests? align
 * compares by string equality on hAlign/vAlign; offset compares hOffset/vOffset within +-1 EMU
 * (the SAME ToJSON rounding-artefact tolerance GH #426 U2 already measured and named). */
function positionMatches(row, op) {
  if (row.hRel !== op.hRel || row.vRel !== op.vRel) return false;
  const hOk = op.hAlign !== null ? row.hAlign === op.hAlign : (fieldReadable(row.hOffset) && Math.abs(row.hOffset - op.hOffsetEmu) <= 1);
  const vOk = op.vAlign !== null ? row.vAlign === op.vAlign : (fieldReadable(row.vOffset) && Math.abs(row.vOffset - op.vOffsetEmu) <= 1);
  return hOk && vOk;
}

/** GH #440 U2 kor4 (decision C, zero): set_image_position's own verify reads
 * hAlign/vAlign from the STORED package, not the live ToJSON getter -- the kor3 LIVE finding
 * (prod, zero): the engine's own ToJSON align can disagree with the stored value on a
 * legitimate align ('top' stored, 'outside' reported). `enrichment.imagePlacementAlign` is this
 * adapter's enrichObservation hook (REQUIRED policy, requested only when a task carries a
 * set_image_position step -- adapter.cjs's own `imagePositionWanted`), keyed by the row's own
 * `index` (never array position: a row can be unread/skipped, `index` is the stable key every
 * other image intent already addresses by). Unreconciled (no enrichment, a package-read failure,
 * or this row's index not in the reconciled set) returns `row` UNCHANGED -- the live ToJSON
 * value stays the fallback, never a thrown error over a missing enrichment. */
function reconciledAlignOf(row, enrichment) {
  const pa = enrichment && enrichment.imagePlacementAlign;
  const m = pa && pa.reconciled && pa.byIndex ? pa.byIndex[row.index] : null;
  if (!m) return row;
  return { ...row, hAlign: m.hAlign, vAlign: m.vAlign };
}

const POSITION_FIELDS = Object.freeze(['hRel', 'hAlign', 'hOffset', 'vRel', 'vAlign', 'vOffset']);

function classifyCore(primary, op, ctx = {}) {
  const t = targetRow(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: t.reason, ...(t.matchCount !== undefined ? { matchCount: t.matchCount } : {}), ...(t.parts ? { parts: t.parts, hint: ambiguityHint(op.intent) } : {}) } };
  const row = t.row;
  if (EDIT_INTENTS.includes(op.intent)) return classifyEdit(row);
  if (op.intent === 'set_image_size') {
    if (!fieldReadable(row.widthEmu) || !fieldReadable(row.heightEmu)) return { state: 'FAIL_CLOSED', evidence: { reason: 'image-size-unreadable', index: row.index } };
    if (row.widthEmu === op.widthEmu && row.heightEmu === op.heightEmu) return { state: 'SATISFIED', evidence: { index: row.index, widthEmu: row.widthEmu, heightEmu: row.heightEmu } };
    return { state: 'APPLY', evidence: { index: row.index } };
  }
  // GH #440 U2: set_image_position requires an ALREADY-floating source -- every LIVE measurement
  // of SetHorPosition/SetHorAlign/SetVerPosition/SetVerAlign on an image (U1 probe, GH #306/#426)
  // called SetWrappingStyle first; calling the position setters on a still-inline image was never
  // measured, so it is refused NAMED here rather than tried: the caller anchors it first with
  // set_image_wrap('square'), stated in this intent's own schema description.
  // GH #466 U1-G5: SetDistances on an INLINE image stores nothing (an inline drawing has no wrap distances) -- refused NAMED, the setter never called. Never SATISFIED: the live row reads the distances
  // with a one-EMU rounding, so only the SAVED package can say they already hold (the stored verify is the proof); the idempotent write is simply repeated.
  if (op.intent === 'set_image_wrap_distances') {
    if (!fieldReadable(row.placement)) return { state: 'FAIL_CLOSED', evidence: { reason: 'image-wrap-distances-placement-unreadable', index: row.index } };
    if (row.placement !== 'floating') return { state: 'FAIL_CLOSED', evidence: { reason: 'image-wrap-distances-requires-floating-source', index: row.index, placement: row.placement } };
    if (!fieldReadable(row.widthEmu) || !fieldReadable(row.heightEmu)) return { state: 'FAIL_CLOSED', evidence: { reason: 'image-wrap-distances-size-unreadable', index: row.index } };
    return { state: 'APPLY', evidence: { index: row.index } };
  }
  if (op.intent === 'set_image_position') {
    if (!fieldReadable(row.placement)) return { state: 'FAIL_CLOSED', evidence: { reason: 'image-position-placement-unreadable', index: row.index } };
    if (row.placement !== 'floating') return { state: 'FAIL_CLOSED', evidence: { reason: 'image-position-requires-floating-source', index: row.index, placement: row.placement } };
    if (!POSITION_FIELDS.every(k => fieldReadable(row[k]))) return { state: 'FAIL_CLOSED', evidence: { reason: 'image-position-unreadable', index: row.index } };
    const er = reconciledAlignOf(row, ctx.enrichment);
    if (positionMatches(er, op)) return { state: 'SATISFIED', evidence: { index: er.index, hRel: er.hRel, hAlign: er.hAlign, hOffset: er.hOffset, vRel: er.vRel, vAlign: er.vAlign, vOffset: er.vOffset } };
    return { state: 'APPLY', evidence: { index: row.index } };
  }
  if (!fieldReadable(row.placement) || !fieldReadable(row.wrap)) return { state: 'FAIL_CLOSED', evidence: { reason: 'image-wrap-unreadable', index: row.index } };
  if (row.placement === 'floating' && wrapMatches(row, op.wrap)) return { state: 'SATISFIED', evidence: { index: row.index, placement: row.placement, wrap: row.wrap } };
  // GH #426 U1 LIVE: an already-anchored ('floating') source is now a measured, supported start
  // for ALL SIX wrap values too (direct-engine SetWrappingStyle survived position + distances on
  // every one) -- 'inline' stays the other supported start. Nothing else is (no supported wrap
  // value reverts anchor -> inline; that was never asked for, and still FAIL_CLOSED here).
  if (row.placement !== 'inline' && row.placement !== 'floating') return { state: 'FAIL_CLOSED', evidence: { reason: 'image-wrap-unmeasured-source-placement', index: row.index, placement: row.placement } };
  return { state: 'APPLY', evidence: { index: row.index } };
}

/**
 * The host block(s) of an image row. A body image whose own `paragraphIndex` (the top-level `doc.GetElement(i)` slot) is an integer is
 * pinned to THAT one block -- but only when the pin is provable: the positional id list and the block list carry the same count, the slot
 * is a paragraph, the block there is paragraph-shaped, and its text equals the image's host-paragraph text. Anything else (a cell/SDT
 * image with no top-level slot, a header/footer part, an index space that does not line up) falls back to every block whose text equals
 * the host paragraph text -- the wider, fail-closed set (an empty-text host then matches every empty block, which is why the own index
 * is preferred whenever it can be proven).
 */
function imageHostBlocks(primary, row) {
  const blocks = (primary && primary.blocks) || [];
  if (!row || !fieldReadable(row.paragraph)) return { hosts: [], how: 'no-paragraph-text' };
  const want = norm(row.paragraph);
  const pi = row.paragraphIndex;
  const ids = primary && primary.document && primary.document.topLevelIds;
  if ((row.part === 'body' || row.part === null || row.part === undefined) && Number.isInteger(pi) && Array.isArray(ids) && ids.length === blocks.length) {
    const slot = ids[pi];
    const block = blocks[pi];
    if (slot && slot.classType === 'paragraph' && block && ['paragraph', 'heading', 'list_item'].includes(block.kind) && norm(block.text) === want) return { hosts: [pi], how: 'own-index' };
  }
  return { hosts: blocks.map((b, i) => (norm(b.text) === want ? i : -1)).filter(i => i >= 0), how: 'text-match' };
}

/**
 * GH #479 U10.v3: a delete / replace of an image that is itself a pending change (or lives in a paragraph that is) is refused
 * BEFORE dispatch, named -- see pendingRevisionTargetGate. The host is the image's own body block when that is provable
 * (imageHostBlocks), else every body block whose text is the image's host paragraph text.
 */
function classify(primary, op, ctx = {}) {
  // GH #485 U3 Unit C: a group-child target has NO host block in `primary.blocks` the normal pendingRevisionTargetGate walk
  // could even name (groupShapeImages carries no top-level blockIndex) -- the adapter-level `document-has-pending-revisions`
  // exemption (set_image_size is already in PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, intent-scoped, not selector-scoped)
  // covers it the SAME way it covers a normal image; this is a NAMED, accepted gap for THIS target shape specifically, not
  // independently re-verified here.
  if (isGroupChildOp(op)) return classifyGroupChild(primary, op);
  // GH #440 U2 kor4 (decision C): `ctx.enrichment` -- only set_image_position's own classifyCore
  // branch reads it (reconciledAlignOf), the SAME additive 3rd-parameter pattern
  // track-changes-accept.cjs already uses (adapter.cjs's own classifyOperation comment).
  const result = classifyCore(primary, op, ctx);
  if (result.state !== 'APPLY') return result;
  const t = targetRow(primary, op);
  const { hosts } = imageHostBlocks(primary, t.ok ? t.row : null);
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const up = r => String(r).toUpperCase().replace(/[:-]/g, '_');
  const c = classify(primary, op);
  if (c.state === 'FAIL_CLOSED') return { ok: false, target: null, selector, ambiguity: up(c.evidence.reason) };
  if (isGroupChildOp(op)) {
    return { ok: true, target: { kind: 'group-child-image', paragraph: op.selector.paragraph, groupChildIndex: op.selector.groupChildIndex }, selector, ambiguity: null };
  }
  const t = targetRow(primary, op);
  if (EDIT_INTENTS.includes(op.intent)) {
    const r = t.row;
    return { ok: true, target: { kind: 'image', imageIndex: r.index, expectedParagraph: r.paragraph, expectedWidthEmu: r.widthEmu, expectedHeightEmu: r.heightEmu, expectedDrawingType: r.placement === 'inline' ? 'inline' : 'anchor' }, selector, ambiguity: null };
  }
  return { ok: true, target: { kind: 'image', imageIndex: t.row.index, expectedParagraph: op.selector.paragraph !== undefined ? (fieldReadable(t.row.paragraph) ? t.row.paragraph : null) : null }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  if (target && target.kind === 'group-child-image') {
    return typeof target.paragraph === 'string' && Number.isInteger(target.groupChildIndex) ? { ok: true } : { ok: false, dispatched: false, detail: 'group-child-image-target-unresolved' };
  }
  return target && target.kind === 'image' && Number.isInteger(target.imageIndex) ? { ok: true } : { ok: false, dispatched: false, detail: 'image-target-unresolved' };
}

// ---- lower ----------------------------------------------------------------------------------------

/**
 * One callCommand, public API only. It re-locates the image by the SAME document-order index the
 * fresh resolve() just read, re-checks the parent paragraph text when the selector named one (the
 * fresh-read-before-write guarantee re-stated inside the sandbox, not only outside it), and -- for
 * set_image_wrap -- re-checks the source is still inline (the only LIVE-measured transition) before
 * calling SetWrappingStyle. Any guard miss returns unchanged.
 */
function lower(op, target) {
  // GH #485 U3 Unit C: a groupChildIndex target dispatches through the word /10 Bridge WRITE
  // (docx.groupChild.image.resize.write/v1), never the public-API commandBody below -- there is
  // no public setter on a group's children at all (header comment). `bridgeGroupChildImageResize`
  // is the driver's own dispatch-routing key (docx-driver.cjs reads it to prepend
  // gh485U3ResizeBridgeWritePrelude()), the SAME split track-changes-accept.cjs's own
  // bridgeRevisionSingleWrite already uses -- it is NEVER sent to the Bridge call itself.
  if (target.kind === 'group-child-image') {
    // GH #485 U3 Unit C follow-up: replace_image on a group child dispatches through the SAME
    // word /10 Bridge, a DIFFERENT capability (docx.groupChild.image.replace.write/v1) --
    // `bridgeGroupChildImageReplace` is its own dispatch-routing key, the SAME shape as resize's.
    if (op.intent === 'replace_image') {
      const meta = Object.freeze({ family: 'image', action: 'imageReplaceGroupChild', bridgeGroupChildImageReplace: true,
        text: target.paragraph, groupChildIndex: target.groupChildIndex, source: op.source });
      return { kind: 'callCommand', body: groupChildReplaceCommandBody(meta), meta };
    }
    const meta = Object.freeze({ family: 'image', action: 'imageSetSizeGroupChild', bridgeGroupChildImageResize: true,
      text: target.paragraph, groupChildIndex: target.groupChildIndex, widthEmu: op.widthEmu, heightEmu: op.heightEmu });
    return { kind: 'callCommand', body: groupChildResizeCommandBody(meta), meta };
  }
  if (EDIT_INTENTS.includes(op.intent)) {
    const meta = Object.freeze({
      family: 'image', action: op.intent === 'delete_image' ? 'imageDelete' : 'imageReplace', publicReceipt: true,
      imageIndex: target.imageIndex, expectedParagraph: target.expectedParagraph,
      expectedWidthEmu: target.expectedWidthEmu, expectedHeightEmu: target.expectedHeightEmu, expectedDrawingType: target.expectedDrawingType,
      ...(op.intent === 'replace_image' ? { source: op.source, widthEmu: op.widthEmu === undefined ? target.expectedWidthEmu : op.widthEmu, heightEmu: op.heightEmu === undefined ? target.expectedHeightEmu : op.heightEmu } : {}),
    });
    return { kind: 'callCommand', body: editCommandBody(meta), meta };
  }
  const action = op.intent === 'set_image_size' ? 'imageSetSize' : op.intent === 'set_image_position' ? 'imageSetPosition' : op.intent === 'set_image_wrap_distances' ? 'imageSetWrapDistances' : 'imageSetWrap';
  const meta = Object.freeze({
    family: 'image', action,
    imageIndex: target.imageIndex, expectedParagraph: target.expectedParagraph,
    ...(op.intent === 'set_image_size' ? { widthEmu: op.widthEmu, heightEmu: op.heightEmu }
      : op.intent === 'set_image_position' ? { hRel: op.hRel, hAlign: op.hAlign, hOffsetEmu: op.hOffsetEmu, vRel: op.vRel, vAlign: op.vAlign, vOffsetEmu: op.vOffsetEmu }
      : op.intent === 'set_image_wrap_distances' ? { distArgs: setDistancesArgs(op.distances) }
      : { wrap: op.wrap }),
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** GH #485 U3 Unit C: `meta` carries TWO different things -- `family`/`action`/`bridgeGroupChildImageResize` are the
 * DRIVER's own dispatch-routing keys (docx-driver.cjs reads meta.bridgeGroupChildImageResize to decide to prepend
 * gh485U3ResizeBridgeWritePrelude() at all), and text/groupChildIndex/widthEmu/heightEmu are the ACTUAL Bridge args --
 * the SAME split track-changes-accept.cjs's own bridgeFieldsOf() already makes for bridgeRevisionSingleWrite, never
 * re-derived differently here. The Bridge handler's own ALLOWED list (build-rev10.py's WRITE_IMPL) would refuse
 * `unsupported-property` on any routing key it was ever sent by mistake.
 */
const GROUP_CHILD_RESIZE_BRIDGE_FIELDS = Object.freeze(['text', 'groupChildIndex', 'widthEmu', 'heightEmu']);
function groupChildResizeCommandBody(meta) {
  const fields = {};
  for (const k of GROUP_CHILD_RESIZE_BRIDGE_FIELDS) if (meta[k] !== undefined) fields[k] = meta[k];
  return `
try {
  const m = ${JSON.stringify(fields)};
  return __eoGh485U3ResizeWrite(m);
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

/** GH #485 U3 Unit C follow-up: the SAME split as groupChildResizeCommandBody above, for the
 * replace capability's own Bridge args (text/groupChildIndex/source -- never widthEmu/heightEmu,
 * refused at plan() time for a group child, planReplace's own header). */
const GROUP_CHILD_REPLACE_BRIDGE_FIELDS = Object.freeze(['text', 'groupChildIndex', 'source']);
function groupChildReplaceCommandBody(meta) {
  const fields = {};
  for (const k of GROUP_CHILD_REPLACE_BRIDGE_FIELDS) if (meta[k] !== undefined) fields[k] = meta[k];
  return `
try {
  const m = ${JSON.stringify(fields)};
  return __eoGh485U3ReplaceWrite(m);
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const imgs = doc.GetAllImages() || [];
  const im = imgs[m.imageIndex];
  if (!im) return;
  if (m.expectedParagraph !== null) {
    let pText = null;
    try {
      const p = im.GetParentParagraph();
      if (p) { const t = String(p.GetText({ Numbering: false })); let n = t.length; while (n > 0 && (t.charCodeAt(n - 1) === 10 || t.charCodeAt(n - 1) === 13)) n -= 1; pText = t.slice(0, n); }
    } catch (e) {}
    if (pText !== m.expectedParagraph) return;
  }
  if (m.action === 'imageSetSize') {
    im.SetSize(m.widthEmu, m.heightEmu);
  } else if (m.action === 'imageSetPosition') {
    // GH #440 U2: re-checked INSIDE the sandbox too, not only at classify() -- the SAME
    // fresh-read-before-write guarantee this family's header comment already states for every
    // other intent. The engine's own setters each return false on refusal (measured: this file's
    // U1 probe's own 'has' checks + every Set*/SetWrappingStyle call in this family) -- a false
    // return here means the write never happened, caught by verifyPrimitive's own fresh read, not
    // by this command body guessing success.
    let before = null;
    try { before = JSON.parse(im.ToJSON(false, false)).drawingType; } catch (e) {}
    if (before !== 'anchor') return;
    if (typeof im.SetHorAlign !== 'function' || typeof im.SetHorPosition !== 'function' || typeof im.SetVerAlign !== 'function' || typeof im.SetVerPosition !== 'function') return;
    if ((m.hAlign !== null ? im.SetHorAlign(m.hRel, m.hAlign) : im.SetHorPosition(m.hRel, m.hOffsetEmu)) === false) return;
    if ((m.vAlign !== null ? im.SetVerAlign(m.vRel, m.vAlign) : im.SetVerPosition(m.vRel, m.vOffsetEmu)) === false) return;
  } else if (m.action === 'imageSetWrapDistances') {
    // GH #466 U1-G5 (prod LIVE): ApiDrawing.SetDistances(left, top, right, bottom) on an already-placed FLOATING image stores all four distances. Re-checked inside the sandbox: still anchored, the setter exists,
    // and it does not refuse. The value is proven from the SAVED package (the live row rounds), not here.
    let before = null;
    try { before = JSON.parse(im.ToJSON(false, false)).drawingType; } catch (e) {}
    if (before !== 'anchor') return;
    if (typeof im.SetDistances !== 'function') return;
    if (im.SetDistances(m.distArgs[0], m.distArgs[1], m.distArgs[2], m.distArgs[3]) === false) return;
  } else {
    let before = null;
    try { before = JSON.parse(im.ToJSON(false, false)).drawingType; } catch (e) {}
    // GH #426 U1 LIVE: SetWrappingStyle measured correct (position + distances survive) called on
    // an already-anchored source too, for all six supported wrap values -- 'inline' stays the
    // other supported start. Nothing else: no supported wrap value reverts anchor -> inline.
    if (before !== 'inline' && before !== 'anchor') return;
    im.SetWrappingStyle(m.wrap);
  }
} catch (_) {}
`;
}

/**
 * GH #296: delete / replace. The same index re-location as above, then the WHOLE fingerprint the fresh
 * resolve read (paragraph text, extent, drawingType) re-checked in the sandbox -- an empty-text header
 * image has no paragraph text to tell it apart. The body RETURNS a receipt: { ok: true } only when every
 * guard passed and the engine call returned true (the driver's publicReceipt rule); anything else is a
 * failed write the core re-reads.
 */
function editCommandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const imgs = doc.GetAllImages() || [];
  const im = imgs[m.imageIndex];
  if (!im) return { ok: false, reason: 'image-index-gone' };
  let pText = null;
  try {
    const p = im.GetParentParagraph();
    if (p) { const t = String(p.GetText({ Numbering: false })); let n = t.length; while (n > 0 && (t.charCodeAt(n - 1) === 10 || t.charCodeAt(n - 1) === 13)) n -= 1; pText = t.slice(0, n); }
  } catch (e) {}
  if (pText !== m.expectedParagraph) return { ok: false, reason: 'paragraph-mismatch' };
  let j = null;
  try { j = JSON.parse(im.ToJSON(false, false)); } catch (e) {}
  const ex = j && j.extent ? j.extent : null;
  if (!j || j.drawingType !== m.expectedDrawingType || !ex || ex.cx !== m.expectedWidthEmu || ex.cy !== m.expectedHeightEmu) return { ok: false, reason: 'fingerprint-mismatch' };
  if (m.action === 'imageDelete') {
    return im.Delete() === true ? { ok: true } : { ok: false, reason: 'delete-returned-false' };
  }
  if (typeof Api.CreateImage !== 'function') return { ok: false, reason: 'no-create-image' };
  const img = Api.CreateImage(m.source, m.widthEmu, m.heightEmu);
  if (!img) return { ok: false, reason: 'create-image-null' };
  return doc.ReplaceDrawing(im, img, true) === true ? { ok: true } : { ok: false, reason: 'replace-returned-false' };
} catch (e) { return { ok: false, reason: 'threw' }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** Every image field the written intent does not itself control, as a comparable key. */
function imageKey(r) {
  return JSON.stringify([r.alt, r.title, r.placement, r.wrap, r.widthEmu, r.heightEmu, r.paragraph]);
}

function otherImages(rows, targetIndex) {
  const out = {};
  for (const r of rows || []) if (r.index !== targetIndex) out[r.index] = imageKey(r);
  return out;
}

/** The main body as the reads see it, EXCLUDING images (those have their own, per-image comparison above). */
function bodyKey(primary) {
  const d = (primary && primary.document) || {};
  return JSON.stringify({ units: textUnits(primary).map(u => [u.kind, norm(u.text)]), tables: tablesContent(d.tables), footnotes: d.footnotes || null, endnotes: d.endnotes || null, bookmarks: d.bookmarks || null, inMainBody: d.inMainBody === undefined ? null : d.inMainBody });
}

/** GH #296: every image field the read sees, INCLUDING its part and paragraph index -- the multiset key for delete / replace. */
function placedImageKey(r) {
  return JSON.stringify([r.part, r.paragraphIndex, r.alt, r.title, r.placement, r.wrap, r.widthEmu, r.heightEmu, r.paragraph]);
}

/** before minus the target (one occurrence) vs after minus the replacement (when one is expected) -- equal multisets? */
function imagesAccountedFor(beforeRows, afterRows, removedKey, addedMatch) {
  const pool = beforeRows.map(placedImageKey);
  const i = pool.indexOf(removedKey);
  if (i < 0) return { ok: false, reason: 'before-target-key-absent' };
  pool.splice(i, 1);
  const rest = afterRows.map(placedImageKey);
  if (addedMatch) {
    const k = afterRows.findIndex(addedMatch);
    if (k < 0) return { ok: false, reason: 'replacement-not-found' };
    rest.splice(k, 1);
  }
  const a = [...pool].sort();
  const b = [...rest].sort();
  return { ok: a.length === b.length && a.every((x, n) => x === b[n]), reason: null, unexplained: b.filter(x => !a.includes(x)), missing: a.filter(x => !b.includes(x)) };
}

/** replace_image: the image at the target's own part + paragraph index, same placement/wrap/paragraph, at the expected size (±1 EMU, the measured DS rounding). */
function replacementMatcher(op, targetRowBefore) {
  const w = op.widthEmu === undefined ? targetRowBefore.widthEmu : op.widthEmu;
  const h = op.heightEmu === undefined ? targetRowBefore.heightEmu : op.heightEmu;
  return r => r.part === targetRowBefore.part && r.paragraphIndex === targetRowBefore.paragraphIndex && r.placement === targetRowBefore.placement
    && r.wrap === targetRowBefore.wrap && r.paragraph === targetRowBefore.paragraph && fieldReadable(r.widthEmu) && fieldReadable(r.heightEmu)
    && Math.abs(r.widthEmu - w) <= 1 && Math.abs(r.heightEmu - h) <= 1;
}

function verifyEdit(op, before, after) {
  const b = targetRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const bRows = imageRows(before.primary) || [];
  const aRows = imageRows(after && after.primary);
  if (!aRows) return { ok: false, evidence: { reason: 'after-images-unreadable' } };
  const isDelete = op.intent === 'delete_image';
  const countOk = aRows.length === bRows.length - (isDelete ? 1 : 0);
  const acc = imagesAccountedFor(bRows, aRows, placedImageKey(b.row), isDelete ? null : replacementMatcher(op, b.row));
  return { ok: countOk && acc.ok, evidence: { index: b.row.index, part: b.row.part, imageCountBefore: bRows.length, imageCountAfter: aRows.length, ...(acc.reason ? { reason: acc.reason } : { unexplained: acc.unexplained, missing: acc.missing }) } };
}

/** GH #485 U3 Unit C: every OTHER groupShapeImages row, as a comparable key -- alt/title/widthEmu/
 * heightEmu/placement/wrap (the NORMALIZED names inventory.cjs's groupShapeImageRowOf() produces,
 * the SAME renaming imageRowOf() already uses for the top-level images[] rows -- GH #485 G1 LIVE
 * finding: this read the driver's RAW names (descr/cx/cy/drawingType/wrapType) before, which on
 * the real, normalized primary are always undefined, making every OTHER child compare vacuously
 * equal on these fields regardless of an actual change),
 * identified by (paragraph, groupChildIndex) since neither alone is a stable key across a group with several children. */
function otherGroupChildKey(r) {
  return JSON.stringify([norm(r.paragraph), r.groupChildIndex, r.alt, r.title, r.widthEmu, r.heightEmu, r.placement, r.wrap]);
}
function otherGroupChildren(rows, targetParagraph, targetGroupChildIndex) {
  const out = {};
  for (const r of rows || []) {
    if (!fieldReadable(r.paragraph)) continue;
    const key = `${norm(r.paragraph)}\u0000${r.groupChildIndex}`;
    if (norm(r.paragraph) === norm(targetParagraph) && r.groupChildIndex === targetGroupChildIndex) continue;
    out[key] = otherGroupChildKey(r);
  }
  return out;
}

/** GH #485 U3 Unit C: the targeted child's own size matches the request, at L1; every OTHER group child (and the count) at L3.
 * GH #485 U3 Unit C follow-up: replace_image has no byte-content field on this row to compare against (the SAME
 * documented limitation the non-group replace_image's own verifyEdit already has) -- L1 proves the targeted child is
 * still found, at its OWN pristine size (a group-child replace never resizes, planReplace's own refusal above). */
/** The (paragraph, groupChildIndex) composite row id -- the SAME key otherGroupChildren() below
 * already uses to identify a row across a group with several children; reused here only in
 * diagnostic `detail` strings, never as a comparison key. */
const rowIdOf = row => `${norm(row.paragraph)}\u0000${row.groupChildIndex}`;

/** GH #485 G1 (LIVE finding, a disposable rev10c-candidate test instance, BRANCH_A/B): the
 * Bridge write itself persists correctly (measured via a raw spTree read AND the stored-package
 * read after a forced save, bypassing this function entirely) -- yet the product's OWN L1
 * (this function) can fail with no diagnosis at all: the two early `before-`/`after-` returns
 * named a reason but no `detail`, and the cx/cy-mismatch branch named NEITHER. write-tools.cjs's
 * own failureOf() only promotes `reason`/`detail` (whitelisted scalars) on the
 * DISPATCHED_OUTCOME_UNKNOWN branch, so a failing L1 here told the receipt nothing about WHICH
 * axis disagreed. Named now, same convention as note-numbering-write.cjs's GH #481 U2c fix:
 * `detail` carries the requested value, the fresh read's OWN observed value, the child index and
 * the row id -- so a silently-wrong fresh read (readLive()'s own groupShapeImages extraction) is
 * distinguishable from a genuinely wrong write.
 * GH #485 G1 round 3 (CONFIRMED root cause, a code-read): the `rawRowKeys` diagnostic
 * from round 2 showed the real cause was never reachable offline -- inventory.cjs's own
 * groupShapeImageRowOf() renames the driver's raw `cx`/`cy` to `widthEmu`/`heightEmu` (the SAME
 * convention imageRowOf() already uses for the top-level, non-group `images[]` rows), so this
 * function was reading the driver's RAW name, never the normalized one a real task actually
 * observes -- the SAME class of bug the companion GH #481 card's own inventory.cjs fix just
 * closed (a normalization-layer field drop/rename, invisible to every offline test here because
 * they all hand-build `primary` directly, bypassing inventory.cjs entirely). Fixed to read
 * `row.widthEmu`/`row.heightEmu`. */
function verifyPrimitiveGroupChild(op, before, after) {
  const b = targetGroupChildRow(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}`, detail: `groupChildIndex=${op.selector.groupChildIndex};paragraph=${norm(op.selector.paragraph)};matchCount=${b.matchCount === undefined ? 'n/a' : b.matchCount}` } };
  const a = targetGroupChildRow(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}`, detail: `groupChildIndex=${op.selector.groupChildIndex};paragraph=${norm(op.selector.paragraph)};matchCount=${a.matchCount === undefined ? 'n/a' : a.matchCount};beforeWidthEmu=${b.row.widthEmu};beforeHeightEmu=${b.row.heightEmu}` } };
  const rowId = rowIdOf(a.row);
  if (op.intent === 'replace_image') {
    const ok = a.row.widthEmu === b.row.widthEmu && a.row.heightEmu === b.row.heightEmu;
    const evidence = { groupChildIndex: a.row.groupChildIndex, widthEmu: a.row.widthEmu, heightEmu: a.row.heightEmu };
    if (ok) return { ok, evidence };
    return { ok, evidence: { ...evidence, reason: 'group-child-image-replace-size-changed', detail: `expectedUnchangedWidthEmu=${b.row.widthEmu};expectedUnchangedHeightEmu=${b.row.heightEmu};observedWidthEmu=${a.row.widthEmu};observedHeightEmu=${a.row.heightEmu};groupChildIndex=${a.row.groupChildIndex};rowId=${rowId};rawRowKeys=${JSON.stringify(Object.keys(a.row || {}))}` } };
  }
  const ok = a.row.widthEmu === op.widthEmu && a.row.heightEmu === op.heightEmu;
  const evidence = { groupChildIndex: a.row.groupChildIndex, widthEmu: a.row.widthEmu, heightEmu: a.row.heightEmu };
  if (ok) return { ok, evidence };
  const rawRowKeys = JSON.stringify(Object.keys(a.row || {}));
  const rawRowJson = JSON.stringify(a.row).slice(0, 300);
  return { ok, evidence: { ...evidence, reason: 'group-child-image-resize-mismatch', detail: `requestedWidthEmu=${op.widthEmu};requestedHeightEmu=${op.heightEmu};observedWidthEmu=${a.row.widthEmu};observedHeightEmu=${a.row.heightEmu};groupChildIndex=${a.row.groupChildIndex};rowId=${rowId};rawRowKeys=${rawRowKeys};rawRowJson=${rawRowJson}` } };
}
function verifyPreservationGroupChild(op, before, after) {
  const b = targetGroupChildRow(before && before.primary, op);
  const a = targetGroupChildRow(after && after.primary, op);
  if (!b.ok || !a.ok) {
    const reason = !b.ok ? `before-${b.reason}` : `after-${a.reason}`;
    return { ok: false, evidence: { reason, detail: `groupChildIndex=${op.selector.groupChildIndex};paragraph=${norm(op.selector.paragraph)}` } };
  }
  const bRows = groupShapeImageRows(before.primary);
  const aRows = groupShapeImageRows(after.primary);
  const pb = otherGroupChildren(bRows, op.selector.paragraph, op.selector.groupChildIndex);
  const pa = otherGroupChildren(aRows, op.selector.paragraph, op.selector.groupChildIndex);
  const keys = new Set([...Object.keys(pb), ...Object.keys(pa)]);
  const changedChildren = [...keys].filter(k => pb[k] !== pa[k]);
  const sameCount = bRows.length === aRows.length;
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = changedChildren.length === 0 && sameCount && sameBody;
  const evidence = { changedChildren, groupChildCountBefore: bRows.length, groupChildCountAfter: aRows.length, bodyUnchanged: sameBody };
  if (ok) return { ok, evidence };
  // count checked FIRST: a dropped/added child makes its own key vanish/appear on one side,
  // which otherwise reads as "changed" too -- the count mismatch is the more specific signal.
  const reason = !sameCount ? 'group-child-image-count-changed' : changedChildren.length > 0 ? 'group-child-image-other-child-changed' : 'group-child-image-body-changed';
  return { ok, evidence: { ...evidence, reason, detail: `changedChildren=${JSON.stringify(changedChildren)};countBefore=${bRows.length};countAfter=${aRows.length};bodyUnchanged=${sameBody};targetRowId=${rowIdOf(a.row)}` } };
}

function verifyPrimitive(op, before, after) {
  if (isGroupChildOp(op)) return verifyPrimitiveGroupChild(op, before, after);
  if (EDIT_INTENTS.includes(op.intent)) return verifyEdit(op, before, after);
  const b = targetRow(before && before.primary, op);
  const a = targetRow(after && after.primary, op, 'after');
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const row = a.row;
  if (op.intent === 'set_image_size') {
    const ok = row.widthEmu === op.widthEmu && row.heightEmu === op.heightEmu;
    return { ok, evidence: { index: row.index, widthEmu: row.widthEmu, heightEmu: row.heightEmu } };
  }
  if (op.intent === 'set_image_wrap_distances') {
    // GH #466 U1-G5: the live image row rounds the distances (a seeded 150000 reads 149999) and the shape row has none, so the VALUE is NOT judged here -- the SAVED package is the proof (docx-write-tools.cjs,
    // persistence.wrapDistancesStored). L1 proves what is provable in-session: the target is still a floating image of the SAME size (the write touched nothing else of it). The size is carried in the
    // evidence: the stored verify finds the target anchor by its extent.
    const sizeKept = b.row.widthEmu === row.widthEmu && b.row.heightEmu === row.heightEmu;
    return { ok: row.placement === 'floating' && sizeKept, evidence: { index: row.index, placement: row.placement, widthEmu: row.widthEmu, heightEmu: row.heightEmu, sizeKept } };
  }
  if (op.intent === 'set_image_position') {
    // GH #440 U2 kor9: the live vAlign:'outside' alias (kor3) is now normalized at the row read
    // itself (docx-images-read.cjs) -- `row.vAlign` can no longer carry 'outside' for an image, a
    // stored 'top' matches `op.vAlign === 'top'` directly here, without a separate alias branch.
    // The former discriminator (removed) rested on a premise a measured table never confirmed: a
    // genuine, pre-existing stored 'outside' read back as 'outside' live too in the one case
    // checked for it (GH #440 U2 kor7 round (g)) -- so it could never have told the two cases
    // apart by that signal in the first place.
    //
    // GH #440 U2 kor10: the AFTER side matches on `row` directly, never a reconciled-from-
    // enrichment value anymore. The kor9 LIVE run found `after.enrichment` carries a PACKAGE READ
    // taken BEFORE this op's own write landed -- for a genuinely-seeded 'outside' + requested
    // 'top', it substituted the stale stored 'outside' back over the already-correctly-mapped
    // live 'top', turning a receipt that should read ok:true into ok:false even though the
    // stored result landed exactly as requested. `reconciledAlignOf` itself is unchanged and
    // still used on the BEFORE side (classifyCore, plan time) -- that read runs before this op's
    // write, so it is not stale for the decision it makes. Kept here ONLY for evidence: the value
    // it WOULD have substituted, named, never used for the match.
    const matched = row.placement === 'floating' && positionMatches(row, op);
    const afterReconciled = reconciledAlignOf(row, after && after.enrichment);
    const evidence = { index: row.index, hRel: row.hRel, hAlign: row.hAlign, hOffset: row.hOffset, vRel: row.vRel, vAlign: row.vAlign, vOffset: row.vOffset,
      afterEnrichmentVAlign: afterReconciled.vAlign, widthEmu: row.widthEmu, heightEmu: row.heightEmu }; // GH #466 U1-G9: + the extent (the part-addressed stored verify finds the target by it)
    return { ok: matched, evidence };
  }
  const ok = row.placement === 'floating' && wrapMatches(row, op.wrap);
  // GH #426 U2: 'tight'/'through' flip the anchor's own behindDoc 0->1 as a measured, UNREQUESTED
  // engine side effect (GH #426 U1 LIVE) -- there is no public SetBehindDoc to restore it. Named
  // here, through the SAME generic `affectedItems` channel GH #293 L7 already wired end-to-end
  // (executor.cjs carries verifyPrimitive's own `evidence` through unchanged; write-tools.cjs's
  // namedItemsOf() reads `ev.evidence.affectedItems` on a DONE step) -- never silently, and
  // without touching the shared driver/executor/receipt-mapping layers themselves. Scoped to
  // tight/through ONLY: for behind/inFront the behindDoc change IS the requested outcome
  // (wrapMatches() above already proves it), not a surprise worth naming again.
  const isTightOrThrough = op.wrap === 'tight' || op.wrap === 'through';
  const behindDocFlipped = isTightOrThrough && typeof b.row.behindDoc === 'boolean' && typeof row.behindDoc === 'boolean' && b.row.behindDoc !== row.behindDoc;
  const affectedItems = behindDocFlipped ? [`behindDoc:${b.row.behindDoc}->${row.behindDoc}`] : undefined;
  return { ok, evidence: { index: row.index, placement: row.placement, wrap: row.wrap, ...(affectedItems ? { affectedItems } : {}) } };
}

/** PRIMITIVE_INTEGRAL: every OTHER image, and the rest of the body, unchanged; the image count unchanged. */
function verifyPreservationCore(op, before, after) {
  if (isGroupChildOp(op)) return verifyPreservationGroupChild(op, before, after);
  if (EDIT_INTENTS.includes(op.intent)) {
    // every other image is already accounted for one by one in L1 (verifyEdit); here the body itself
    const e = verifyEdit(op, before, after);
    const sameBody = bodyKey(before && before.primary) === bodyKey(after && after.primary);
    return { ok: e.ok && sameBody, evidence: { ...e.evidence, bodyUnchanged: sameBody } };
  }
  const b = targetRow(before && before.primary, op);
  const a = targetRow(after && after.primary, op, 'after');
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const bRows = imageRows(before.primary) || [];
  const aRows = imageRows(after.primary) || [];
  const pb = otherImages(bRows, b.row.index);
  const pa = otherImages(aRows, a.row.index);
  const keys = new Set([...Object.keys(pb), ...Object.keys(pa)]);
  const changedImages = [...keys].filter(k => pb[k] !== pa[k]);
  const sameCount = bRows.length === aRows.length;
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = changedImages.length === 0 && sameCount && sameBody;
  return { ok, evidence: { changedImages, imageCountBefore: bRows.length, imageCountAfter: aRows.length, bodyUnchanged: sameBody } };
}

function wholeTaskChecks(op, finalObservation) {
  if (isGroupChildOp(op)) {
    const t = targetGroupChildRow(finalObservation && finalObservation.primary, op);
    if (op.intent === 'replace_image') return [{ name: `${op.id}: group child ${op.selector.groupChildIndex} replaced -- readable after the task (no byte identity in this read, the SAME limitation the non-group replace_image already has)`, ok: t.ok }];
    // GH #485 G1 (same confirmed root cause as verifyPrimitiveGroupChild above): the normalized
    // row names the size fields widthEmu/heightEmu, never cx/cy.
    return [{ name: `${op.id}: group child ${op.selector.groupChildIndex} size = ${op.widthEmu}x${op.heightEmu} EMU`, ok: t.ok && t.row.widthEmu === op.widthEmu && t.row.heightEmu === op.heightEmu }];
  }
  if (EDIT_INTENTS.includes(op.intent)) {
    // the per-operation L1 is the proof (a deleted image leaves no row to name; a replacement has no byte identity in the read)
    const rows = imageRows(finalObservation && finalObservation.primary);
    return [{ name: `${op.id}: ${op.intent} -- images readable after the task`, ok: Array.isArray(rows) }];
  }
  const t = targetRow(finalObservation.primary, op, 'after');
  if (op.intent === 'set_image_size') {
    return [{ name: `${op.id}: image ${t.ok ? t.row.index : '?'} size = ${op.widthEmu}x${op.heightEmu} EMU`, ok: t.ok && t.row.widthEmu === op.widthEmu && t.row.heightEmu === op.heightEmu }];
  }
  if (op.intent === 'set_image_wrap_distances') return [{ name: `${op.id}: image ${t.ok ? t.row.index : '?'} is still a floating image (the distances are proven from the saved package)`, ok: t.ok && t.row.placement === 'floating' }];
  if (op.intent === 'set_image_position') {
    // GH #440 U2 kor10: matches on `t.row` directly, the SAME reasoning as verifyPrimitive above
    // -- `finalObservation.enrichment` is a stale, pre-write package read for this op's own task.
    const want = JSON.stringify({ hRel: op.hRel, hAlign: op.hAlign, hOffsetEmu: op.hOffsetEmu, vRel: op.vRel, vAlign: op.vAlign, vOffsetEmu: op.vOffsetEmu });
    return [{ name: `${op.id}: image ${t.ok ? t.row.index : '?'} position = ${want}`, ok: t.ok && t.row.placement === 'floating' && positionMatches(t.row, op) }];
  }
  return [{ name: `${op.id}: image ${t.ok ? t.row.index : '?'} wrap = floating/${op.wrap}`, ok: t.ok && t.row.placement === 'floating' && wrapMatches(t.row, op.wrap) }];
}

// refs: none -- an image is not a body text unit a later step can name
function producedText() {
  return null;
}

function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptObjectEdit(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

module.exports = { planImageIdSelector, ambiguityHint, imageHostBlocks, plan, classify, resolve, preDispatchCheck, lower, commandBody, editCommandBody, groupChildResizeCommandBody, groupChildReplaceCommandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, targetRow, imageRows, otherImages, bodyKey, placedImageKey, wrapMatches, positionMatches, reconciledAlignOf, POSITION_H_RELATIVE, POSITION_V_RELATIVE, POSITION_H_ALIGN, POSITION_V_ALIGN, SUPPORTED_WRAP, INTENTS, EDIT_INTENTS, targetGroupChildRow, isGroupChildOp, groupShapeImageRows };
