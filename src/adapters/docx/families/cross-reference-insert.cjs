'use strict';

const { EXACT_PARAGRAPH_LOOKUP } = require('./paragraph-lookup.cjs');
const { norm, resolveTextUnit, textUnits } = require('../inventory.cjs');

/**
 * DOCX `cross-reference-insert` family (GH #423 U1): `insert_cross_reference`
 * { selector: { text }, position?, target: { bookmark } | { heading: { text, level? } }, type, link? }. A genuinely NEW capability (no source intent, no migration oracle) --
 * registered in capabilities.cjs's NEW_INTENTS.
 *
 * ENGINE MECHANISM (GH #423 U1 technique probe, LIVE on prod, e12511f2: test/live/docx-gh423-insert-cross-reference-technique-probe.live.cjs, 60 calls x 3 refresh modes):
 *   - the public ApiParagraph.AddBookmarkCrossRef(type, name, link) / AddHeadingCrossRef(type, <the heading ApiParagraph>, link) append the field at the END of the host PARAGRAPH
 *     (the same call on an ApiRange is "not a function"); AddHeadingCrossRef takes ONLY the paragraph object (an index or the heading text answers false);
 *   - type `text` -> `REF <name>` (the cached result is the target's text, right without any refresh), `aboveBelow` -> `REF <name> \p` (`above` / `below`), `pageNum` -> `PAGEREF <name>`
 *     whose cached result is `0` UNTIL doc.UpdateAllFields() ran (then `1`, and after a reopen too) -- the refresh is MANDATORY for the page number, and is therefore called for that
 *     type only; it refreshes EVERY field of the document (a table of contents, another PAGEREF), a stated side effect, not a hidden one;
 *   - `link` only adds the `\h` switch; a heading target makes the engine create its own `_Ref...` bookmark;
 *   - a bookmark that does not exist: the call answers `false` and nothing changes (the pre-dispatch refusal below mirrors it from the observation).
 *
 * SCOPE, V1, NAMED (every boundary is a stated limitation, not a silent gap):
 *   - the field goes to the END of the host paragraph (`position: 'end'`, the only value; the paragraph method has no other position);
 *   - the host is named by `selector: { text }` (the paragraph/heading/list item whose exact text it is -- the SAME resolver every selector={text} family uses);
 *   - the target is a bookmark (any name the observation lists) or a heading (its text, unique among the body paragraphs -- the engine needs the paragraph object);
 *   - the types are `text` | `pageNumber` | `aboveBelow`. The NUMBERED types (paragraph / heading number) answer a cached `0` on a target that is not numbered (the probe's targets were
 *     not): NOT released here, a later round with a numbered target;
 *   - a FOOTNOTE / ENDNOTE target: the page number works (PAGEREF), but the NOTEREF (the note's number) cached `Error! Bookmark not defined.` in every mode of the probe -- the note-number
 *     reference is BROKEN on the public path, so no note target is released at all (a named refusal at the schema), never a capability that writes an error into the document;
 *   - reading a cross-reference back through read_text (#423's second half) and editing an existing field (#422) are other units.
 */

const INTENTS = Object.freeze(['insert_cross_reference']);
const BOOKMARK_NAME = /^[A-Za-z_][A-Za-z0-9_]{0,39}$/;
// the product type -> the public sRefType string (AddBookmarkCrossRef / AddHeadingCrossRef)
const API_TYPE = Object.freeze({ text: 'text', pageNumber: 'pageNum', aboveBelow: 'aboveBelow' });
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', 'position', 'target', 'type', 'link']);

function plan(step, index) {
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (${step.intent}).${key}` };
  }
  const sel = step.selector;
  if (!sel || typeof sel !== 'object' || Array.isArray(sel) || Object.keys(sel).join(',') !== 'text' || typeof sel.text !== 'string' || !sel.text.trim()) {
    return { ok: false, detail: `step ${index}: insert_cross_reference requires a selector: { text } (the host paragraph/heading/list item's exact text)` };
  }
  if (step.position !== undefined && step.position !== 'end') return { ok: false, detail: `step ${index}: insert_cross_reference position must be 'end' (the field goes to the end of the host paragraph)` };
  if (!Object.prototype.hasOwnProperty.call(API_TYPE, step.type)) return { ok: false, detail: `step ${index}: insert_cross_reference type must be one of ${Object.keys(API_TYPE).join(' | ')}` };
  if (step.link !== undefined && typeof step.link !== 'boolean') return { ok: false, detail: `step ${index}: insert_cross_reference link must be a boolean` };
  const t = step.target;
  if (!t || typeof t !== 'object' || Array.isArray(t) || Object.keys(t).length !== 1) return { ok: false, detail: `step ${index}: insert_cross_reference requires target: exactly one of { bookmark } | { heading: { text, level? } }` };
  let target;
  if (t.bookmark !== undefined) {
    if (typeof t.bookmark !== 'string' || !BOOKMARK_NAME.test(t.bookmark)) return { ok: false, detail: `step ${index}: insert_cross_reference target.bookmark must match ${BOOKMARK_NAME}` };
    target = { bookmark: t.bookmark };
  } else if (t.heading !== undefined) {
    const h = t.heading;
    if (!h || typeof h !== 'object' || Array.isArray(h) || Object.keys(h).some(k => !['text', 'level'].includes(k)) || typeof h.text !== 'string' || !h.text.trim()) return { ok: false, detail: `step ${index}: insert_cross_reference target.heading must be { text (non-empty), level? }` };
    if (h.level !== undefined && !(Number.isInteger(h.level) && h.level >= 1 && h.level <= 9)) return { ok: false, detail: `step ${index}: insert_cross_reference target.heading.level must be an integer 1..9` };
    target = { heading: { text: h.text, ...(h.level !== undefined ? { level: h.level } : {}) } };
  } else {
    return { ok: false, detail: `step ${index}: insert_cross_reference target must be { bookmark } or { heading } (a footnote / endnote target is not released: its NOTEREF answers an error text on the public path)` };
  }
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: 'insert_cross_reference', selector: { text: sel.text }, position: 'end', refTarget: target, type: step.type, link: step.link !== false,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- classify ---------------------------------------------------------------------------------------

const HOST_KINDS = Object.freeze(['paragraph', 'heading', 'list_item', 'list-item']);

/** the observed target: { ok:true, kind, ... } | { ok:false, reason, ... } -- every refusal is decided from the observation, BEFORE any dispatch */
function targetState(primary, op) {
  const doc = (primary && primary.document) || null;
  if (op.refTarget.bookmark !== undefined) {
    if (!doc || !Array.isArray(doc.bookmarks)) return { ok: false, reason: 'insert_cross_reference-bookmarks-unreadable' };
    const hits = doc.bookmarks.filter(b => b.name === op.refTarget.bookmark);
    if (hits.length === 0) return { ok: false, reason: 'insert_cross_reference-target-not-found', target: 'bookmark' };
    if (hits.length > 1) return { ok: false, reason: 'insert_cross_reference-target-ambiguous', target: 'bookmark', count: hits.length };
    return { ok: true, kind: 'bookmark', name: hits[0].name, text: typeof hits[0].text === 'string' ? hits[0].text : null };
  }
  const want = norm(op.refTarget.heading.text);
  const blocks = (primary && primary.blocks) || [];
  const heads = blocks.filter(b => b.kind === 'heading' && norm(b.text) === want && (op.refTarget.heading.level === undefined || b.level === op.refTarget.heading.level));
  if (heads.length === 0) return { ok: false, reason: 'insert_cross_reference-target-not-found', target: 'heading' };
  if (heads.length > 1) return { ok: false, reason: 'insert_cross_reference-target-ambiguous', target: 'heading', count: heads.length };
  // the engine call takes the heading PARAGRAPH, found by its exact text: a body paragraph with the SAME text would make that lookup ambiguous
  const same = textUnits(primary).filter(u => norm(u.text) === want).length;
  if (same !== 1) return { ok: false, reason: 'insert_cross_reference-heading-text-not-unique', count: same };
  return { ok: true, kind: 'heading', text: heads[0].text };
}

/** what the cached result of the new field must read, when it is known: text -> the target's text, pageNumber -> a page number (>= 1), aboveBelow -> above | below */
function expectedResult(op, t) {
  if (op.type === 'text') return { kind: 'text', text: t.text };
  if (op.type === 'pageNumber') return { kind: 'page' };
  return { kind: 'aboveBelow' };
}

function classify(primary, op) {
  const h = resolveTextUnit(primary, op.selector.text);
  if (!h.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `insert_cross_reference-host-${h.reason === 'text-unit-ambiguous' ? 'ambiguous' : 'not-found'}`, count: h.count } };
  if (!HOST_KINDS.includes(h.unit.kind)) return { state: 'FAIL_CLOSED', evidence: { reason: 'insert_cross_reference-host-kind-unsupported', kind: h.unit.kind } };
  const t = targetState(primary, op);
  if (!t.ok) return { state: 'FAIL_CLOSED', evidence: { reason: t.reason, ...(t.target ? { target: t.target } : {}), ...(t.count !== undefined ? { count: t.count } : {}) } };
  return { state: 'APPLY', evidence: { host: h.unit.text, target: t.kind, type: op.type, expected: expectedResult(op, t) } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || !INTENTS.includes(op.intent)) return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const h = resolveTextUnit(primary, op.selector.text);
  if (!h.ok) return { ok: false, target: null, selector, ambiguity: h.reason === 'text-unit-ambiguous' ? 'AMBIGUOUS' : 'NOT_FOUND', candidates: h.count };
  return { ok: true, target: { kind: 'cross-reference-host', hostText: op.selector.text }, selector, ambiguity: null };
}

function preDispatchCheck() { return { ok: true }; }

// ---- lower -------------------------------------------------------------------------------------------

function lower(op) {
  const meta = Object.freeze({ family: 'cross-reference-insert', action: 'insert', publicReceipt: true, type: op.type, target: op.refTarget.bookmark !== undefined ? 'bookmark' : 'heading' });
  return { kind: 'callCommand', body: commandBody(op), meta };
}

/**
 * ONE script: the host paragraph and (a heading target) the heading paragraph are found FRESH by their exact text (a missing or ambiguous one refuses before any write); a bookmark
 * target must be in doc.GetAllBookmarksNames(); the public paragraph method is called and must answer `true` (a `false` -- a target the engine does not know -- changes nothing and is
 * reported, never passed); the page-number type is then refreshed ONLY on the new field (the field's own cached text is selected, doc.UpdateAllFields(true) = by selection, then the selection is cleared -- the cached result is `0` until a refresh ran, and a whole-document UpdateAllFields(false) rewrote OTHER fields: GH #423 U1 LIVE). Plain primitives only in the return value.
 */
function commandBody(op) {
  const m = { hostText: op.selector.text, type: API_TYPE[op.type], link: op.link !== false, refresh: op.type === 'pageNumber', ...(op.refTarget.bookmark !== undefined ? { bookmark: op.refTarget.bookmark } : { headingText: op.refTarget.heading.text }) };
  return `
try {
  const doc = Api.GetDocument();
  if (!doc) return { ok: false, reason: 'document-unavailable', stage: 'PREFLIGHT' };
${EXACT_PARAGRAPH_LOOKUP}
  const m = ${JSON.stringify(m)};
  const host = exactParagraphOf(m.hostText);
  if (!host) return { ok: false, reason: 'cross-reference-host-not-found', stage: 'PREFLIGHT' };
  const labelLen = String(host.GetText({ Numbering: false }) || '').length;
  let returned;
  if (m.bookmark !== undefined) {
    const names = doc.GetAllBookmarksNames() || [];
    if (!names.includes(m.bookmark)) return { ok: false, reason: 'cross-reference-bookmark-not-found', stage: 'PREFLIGHT' };
    returned = typeof host.AddBookmarkCrossRef === 'function' ? host.AddBookmarkCrossRef(m.type, m.bookmark, m.link) : 'no-such-method';
  } else {
    const heading = exactParagraphOf(m.headingText);
    if (!heading) return { ok: false, reason: 'cross-reference-heading-not-found', stage: 'PREFLIGHT' };
    returned = typeof host.AddHeadingCrossRef === 'function' ? host.AddHeadingCrossRef(m.type, heading, m.link) : 'no-such-method';
  }
  if (returned !== true) return { ok: false, reason: 'cross-reference-call-not-true', stage: 'CALL', returned: String(returned) };
  let refreshed = false;
  let selectionCleared = null;
  if (m.refresh) {
    try {
      const full = String(host.GetText({ Numbering: false }) || '');
      const fieldRange = full.length > labelLen ? host.GetRange(labelLen, full.length) : null;
      if (!fieldRange || fieldRange.Select() === false) return { ok: false, reason: 'cross-reference-refresh-range-unavailable', stage: 'REFRESH' };
      doc.UpdateAllFields(true);
      refreshed = true;
    } catch (e) { return { ok: false, reason: 'cross-reference-refresh-threw', stage: 'REFRESH', error: String((e && e.message) || e).slice(0, 200) }; }
    try { doc.RemoveSelection(); selectionCleared = true; } catch (e) { selectionCleared = false; }
  }
  return { ok: true, stage: 'DONE', refreshed, selectionCleared };
} catch (err) { return { ok: false, reason: 'cross-reference-threw', stage: 'UNEXPECTED', error: String((err && err.message) || err).slice(0, 300) }; }
`;
}

// ---- verify ------------------------------------------------------------------------------------------

/** the text the new field added to the host: the host's own text is unchanged, the cached result follows it */
function addedText(beforeText, afterText) {
  const b = norm(beforeText); const a = norm(afterText);
  return a.startsWith(b) ? a.slice(b.length).trim() : null;
}

function resultMatches(expected, added) {
  if (added === null) return false;
  if (expected.kind === 'text') return expected.text === null ? added.length > 0 : norm(added) === norm(expected.text);
  if (expected.kind === 'page') return /^[1-9]\d*$/.test(added);
  return added === 'above' || added === 'below';
}

function verifyPrimitive(op, before, after) {
  const bu = textUnits(before && before.primary); const au = textUnits(after && after.primary);
  const hostB = resolveTextUnit(before && before.primary, op.selector.text);
  if (!hostB.ok) return { ok: false, evidence: { reason: `insert_cross_reference-host-${hostB.reason}`, side: 'before' } };
  const t = targetState(before && before.primary, op);
  if (!t.ok) return { ok: false, evidence: { reason: t.reason, side: 'before' } };
  if (bu.length !== au.length) return { ok: false, evidence: { reason: 'insert_cross_reference-paragraph-count-changed', before: bu.length, after: au.length } };
  const hostIndex = bu.findIndex(u => norm(u.text) === norm(op.selector.text));   // unique: resolveTextUnit above proved exactly one
  const added = addedText(bu[hostIndex].text, au[hostIndex].text);
  const expected = expectedResult(op, t);
  const mismatches = [];
  if (!resultMatches(expected, added)) mismatches.push({ unitIndex: hostIndex, reason: 'host-result-differs', expected, added });
  // every OTHER paragraph is unchanged, for EVERY type: the page-number refresh is scoped to the new field (selection), so a field of its own elsewhere must not move either
  bu.forEach((b, i) => {
    if (i === hostIndex) return;
    if (norm(au[i].text) !== norm(b.text)) mismatches.push({ unitIndex: i, reason: 'untouched-paragraph-changed', before: b.text, after: au[i].text });
  });
  return mismatches.length === 0
    ? { ok: true, evidence: { hostIndex, added, type: op.type } }
    : { ok: false, evidence: { reason: 'insert_cross_reference-mismatch', mismatches } };
}

function verifyPreservation(op, before, after) { return verifyPrimitive(op, before, after); }

/** L2: the host paragraph of the final document is still there and reads at least what the step asked it to carry. */
function wholeTaskChecks(op, finalObservation) {
  const units = textUnits(finalObservation && finalObservation.primary);
  const host = units.find(u => norm(u.text).startsWith(norm(op.selector.text)));
  return [{ name: `${op.id}: the host paragraph is still present with its own text`, ok: !!host }];
}

function producedText() { return null; }

module.exports = { plan, classify, resolve, preDispatchCheck, lower, commandBody, verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText, INTENTS, API_TYPE, addedText };
