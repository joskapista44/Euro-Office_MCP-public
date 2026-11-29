'use strict';

const { textUnits, norm, tablesContent } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');

/**
 * DOCX `image-alt-text-write` family (GH #488 U2, parent #370/#426). Writes an image's own docPr
 * alt/title, via the word /11 Document Server Bridge candidate (docx.image.docPr.altTitle.write/v1)
 * -- there is no public-API path (GH #426 U1 LIVE CONFIRMED: zero alt/title-shaped setter on
 * ApiDrawing; `docx-images-read.cjs`'s own read side is the ONLY public reach, and it is READ-only).
 * The measured write path (GH #488 U1 v5/v6, LIVE prod DS /7): the raw image's
 * own `parent.docPr` chain (PARENT_NAMES then DOCPR_NAMES, the SAME candidate order the Bridge
 * handler itself uses) exposes `setDescr`/`setTitle` directly -- confirmed persistent across
 * save+reopen, independently of every other image (witness-checked).
 *
 * UNLIKE GH #481's note-numbering (which needed a brand-new companion Bridge READ because there
 * was no existing read path for footnote/endnote numbering at all), image alt/title is ALREADY
 * read by the existing, PUBLIC `read_images` capability (`ApiDrawing.ToJSON(false,false).docPr.
 * descr`/`.title`) -- `inventory.cjs`'s own `imageRowOf()` already projects this into
 * `primary.document.images[].alt`/`.title`, keyed by the SAME 0-based `doc.GetAllImages()` index
 * this capability's own addressing uses (and `read_images` already uses -- `index` is the single
 * key, per that capability's own header comment). No new Bridge READ, no new inventory wiring:
 * classify/resolve/verify below read that EXISTING field directly.
 */

const FIELDS = Object.freeze(['alt', 'title']);
// NEW_INTENTS capability (capabilities.cjs) -- not one of the 28 migrated intents, so the
// unknown-field check is re-implemented here, the same as note-numbering-write.cjs/page-setup.cjs.
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'image', ...FIELDS]);

const isUnavailable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;

function imagesOf(primary) {
  const images = primary && primary.document && primary.document.images;
  return Array.isArray(images) ? images : null;
}

/** The ONE image row addressed by its own `index` field (the array position is NOT assumed to
 * equal the index -- a filtered/UNOBSERVABLE row could desync them, the same caution
 * `groupShapeImageRowOf`'s own header comment names for a different reason). */
function imageRowOf(primary, imageIndex) {
  const images = imagesOf(primary);
  if (!images) return null;
  return images.find(row => row.index === imageIndex) || null;
}

function plan(step, index) {
  if (step.intent !== 'set_image_alt_text') return { ok: false, detail: `step ${index}: ${step.intent} is not a set-image-alt-text intent` };
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (set_image_alt_text).${key}` };
  }
  if (!(typeof step.image === 'number' && Number.isInteger(step.image) && step.image >= 0)) {
    return { ok: false, detail: `step ${index}: set_image_alt_text requires a non-negative integer image (the same doc.GetAllImages() index read_images already uses)` };
  }
  const present = FIELDS.filter(f => step[f] !== undefined);
  if (present.length === 0) return { ok: false, detail: `step ${index}: set_image_alt_text requires at least one of ${FIELDS.join(', ')}` };
  const fields = {};
  for (const f of present) {
    if (typeof step[f] !== 'string') return { ok: false, detail: `step ${index}: set_image_alt_text.${f} must be a string` };
    fields[f] = step[f];
  }
  const selector = Object.freeze({ image: step.image });
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector, image: step.image,
      fields: Object.freeze(fields),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation -----------------------------------------------------------------------------

/** Every requested field, read via its OWN observed key -- never the write args. */
function fieldsMatch(row, requested) {
  if (!row) return false;
  return Object.keys(requested).every(k => row[k] === requested[k]);
}

/**
 * The single state read, reused by classify/resolve/verifyPrimitive: the ONE target image's
 * alt/title. `imageRowOf()`'s own `j`-shared-placeholder shape (inventory.cjs: when the row's
 * OWN ToJSON failed, every projected field -- alt/title/placement/wrap/... -- reads the SAME
 * 'UNOBSERVABLE:<reason>' string) is checked per REQUESTED field only, never guessed as a match.
 */
function imageState(primary, op) {
  const images = imagesOf(primary);
  if (!images) return { ok: false, reason: 'images-unreadable' };
  const row = images.find(r => r.index === op.image);
  if (!row) return { ok: false, reason: 'image-index-out-of-range', imageCount: images.length };
  const unavailableField = Object.keys(op.fields).find(f => isUnavailable(row[f]));
  if (unavailableField) return { ok: true, images, done: false, unavailableReason: row[unavailableField].slice('UNOBSERVABLE:'.length), target: row };
  return { ok: true, images, done: fieldsMatch(row, op.fields), unavailableReason: null, target: row };
}

// ---- classify / resolve --------------------------------------------------------------------------

/** GH #488 U2 (the SAME review-corrected order note-numbering-write.cjs's own classify() uses,
 * itself following image.cjs's classifyGroupChild()): the WRITE runtime gate is checked FIRST,
 * before any target-matching work -- a missing word /11 capability is a NAMED, pre-dispatch
 * refusal (FAIL_CLOSED, never reaching dispatchQueue). Reads
 * primary.internalGate.imageAltTitleWriteBridge (docx-driver.cjs's own internalGateOf()). */
const WRITE_GATE_REASON = 'gh488-image-alttitle-write-runtime-not-proven';
function writeGateOk(primary) {
  return !!primary && !!primary.internalGate && primary.internalGate.imageAltTitleWriteBridge === true;
}

function classify(primary, op) {
  if (!writeGateOk(primary)) return { state: 'FAIL_CLOSED', evidence: { reason: WRITE_GATE_REASON } };
  const s = imageState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, imageCount: s.imageCount } };
  if (s.unavailableReason) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:image-alttitle-unobservable:${s.unavailableReason}` } };
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { image: op.image, fields: op.fields, proof: 'fresh-live-read-matches-every-requested-field' } };
  }
  return { state: 'APPLY', evidence: { image: op.image, fields: op.fields } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'set_image_alt_text') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (!writeGateOk(primary)) return { ok: false, target: null, selector, ambiguity: 'GH488_IMAGE_ALTTITLE_WRITE_RUNTIME_NOT_PROVEN' };
  const s = imageState(primary, op);
  const up = r => r.toUpperCase().replace(/-/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  if (s.unavailableReason) return { ok: false, target: null, selector, ambiguity: `IMAGE_ALTTITLE_UNOBSERVABLE:${up(s.unavailableReason)}` };
  return { ok: true, target: { kind: 'image_alt_text', image: op.image, fields: op.fields }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'image_alt_text' && target.image === op.image;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'image-alt-text-target-unresolved' };
}

// ---- lower ----------------------------------------------------------------------------------------

/**
 * One callCommand, dispatched through the word /11 Bridge WRITE (docx.image.docPr.altTitle.write/v1)
 * -- there is no public-API path (header comment). `bridgeImageAltTitleWrite` is the driver's own
 * dispatch-routing key (docx-driver.cjs reads it to prepend gh488U2ImageAltTitleWritePrelude()),
 * the SAME split note-numbering-write.cjs's own `bridgeNotesNumberingWrite` already uses -- never
 * sent to the Bridge call itself.
 */
function lower(op, target) {
  const meta = Object.freeze({ family: 'imageAltTextWrite', action: 'imageAltTitleSet', bridgeImageAltTitleWrite: true, image: target.image, fields: target.fields });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** `meta` carries TWO different things -- `family`/`action`/`bridgeImageAltTitleWrite` are the
 * DRIVER's own dispatch-routing keys (never sent to the Bridge call itself, the SAME split
 * note-numbering-write.cjs's own commandBody() makes) -- `image`/`fields` are this family's OWN
 * internal shape. The Bridge handler itself (GH488 U1b, already built/submitted) takes a FLAT
 * `{image, alt?, title?}` -- simpler than note-numbering's nested `{scope,kind,sectionIndex,
 * fields}` because this capability has no scope/kind axis to carry alongside the written fields.
 * The flattening happens HERE, once, so the Bridge handler's own already-shipped shape never has
 * to change to match a family-module convention invented after it. */
function commandBody(meta) {
  const args = { image: meta.image };
  if (meta.fields.alt !== undefined) args.alt = meta.fields.alt;
  if (meta.fields.title !== undefined) args.title = meta.fields.title;
  return `
try {
  const m = ${JSON.stringify(args)};
  return __eoGh488ImageAltTitleWrite(m);
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: the target image now matches, via the SAME public read_images-backing field; it did not
 * already match before (the SAME idempotent-retry shape note-numbering-write.cjs/page-setup.cjs use). */
function verifyPrimitive(op, before, after) {
  const b = imageState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = imageState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const ok = !b.done && a.done;
  const evidence = { image: op.image, fields: op.fields, afterUnavailable: a.unavailableReason, observedAfter: a.target };
  if (ok) return { ok, evidence };
  // GH #481 U2c's own convention, reused: `reason` is the single most specific cause, `detail` a
  // compact diagnosis carrying requested vs. observed values in the fresh post-dispatch read.
  const reason = a.unavailableReason ? 'image-alttitle-read-unavailable'
    : b.done ? 'image-alttitle-already-matched-before-write'
    : 'image-alttitle-target-mismatch';
  const detail = `before.done=${b.done};before.unavailable=${b.unavailableReason || 'none'};after.done=${a.done};after.unavailable=${a.unavailableReason || 'none'};requested=${JSON.stringify(op.fields)};observedAfter=${JSON.stringify(a.target)}`;
  return { ok, evidence: { ...evidence, reason, detail } };
}

/** The main body as the reads see it -- same shape as note-numbering-write.cjs's own bodyKey,
 * duplicated per this file's one-small-self-contained-copy-per-family convention. Images are
 * EXCLUDED on purpose: this capability's own write targets an image field, so a whole-images
 * snapshot would read a correct write as corruption -- `otherImagesSnapshot()` below is the
 * images-specific preservation check instead. */
function bodyKey(primary) {
  const d = (primary && primary.document) || {};
  return JSON.stringify({ units: textUnits(primary).map(u => [u.kind, norm(u.text)]), tables: tablesContent(d.tables), inMainBody: d.inMainBody === undefined ? null : d.inMainBody });
}

/** Every OTHER image's own alt/title -- the targeted image is excluded by `idx`, so its own
 * (expected) change never spuriously reads as "an image changed". */
function otherImagesSnapshot(images, idx) {
  return JSON.stringify(images.filter((_, i) => i !== idx).map(r => ({ alt: r.alt, title: r.title })));
}

/**
 * L3, PRIMITIVE_INTEGRAL: every OTHER image's alt/title, this image's OWN untargeted field (alt
 * stays put on a title-only write, and vice versa -- when BOTH are targeted there is no untargeted
 * field left to check, by definition), plus the body content, unchanged.
 */
function verifyPreservationCore(op, before, after) {
  const bImages = imagesOf(before && before.primary);
  const aImages = imagesOf(after && after.primary);
  if (!bImages || !aImages) return { ok: false, evidence: { reason: !bImages ? 'before-images-unreadable' : 'after-images-unreadable' } };
  const bIdx = bImages.findIndex(r => r.index === op.image);
  const aIdx = aImages.findIndex(r => r.index === op.image);
  const sameOtherImages = otherImagesSnapshot(bImages, bIdx) === otherImagesSnapshot(aImages, aIdx);
  const untargetedFields = FIELDS.filter(f => op.fields[f] === undefined);
  const sameOwnOtherFields = bIdx >= 0 && aIdx >= 0 && untargetedFields.every(f => bImages[bIdx][f] === aImages[aIdx][f]);
  const sameOthers = sameOtherImages && sameOwnOtherFields;
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = sameOthers && sameBody;
  const evidence = { otherImagesUnchanged: sameOtherImages, ownOtherFieldsUnchanged: sameOwnOtherFields, bodyUnchanged: sameBody };
  if (ok) return { ok, evidence };
  const reason = !sameOthers ? 'image-alttitle-other-image-or-field-changed' : 'image-alttitle-body-changed';
  const detail = `otherImagesUnchanged=${sameOtherImages};ownOtherFieldsUnchanged=${sameOwnOtherFields};bodyUnchanged=${sameBody}`;
  return { ok, evidence: { ...evidence, reason, detail } };
}

function verifyPreservation(op, before, after) {
  return verifyPreservationCore(op, before, after);
}

/** L2: the final observation's target image matches. */
function wholeTaskChecks(op, finalObservation) {
  const s = imageState(finalObservation.primary, op);
  return [{ name: `${op.id}: image ${op.image} alt/title matches ${Object.keys(op.fields).join('+')}`, ok: s.ok && s.done, detail: s.ok ? (s.unavailableReason ? `unobservable: ${s.unavailableReason}` : null) : s.reason }];
}

// refs: none -- an alt/title value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = {
  FIELDS,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  imageState, imagesOf, imageRowOf, fieldsMatch, isUnavailable, bodyKey, writeGateOk, WRITE_GATE_REASON,
};
