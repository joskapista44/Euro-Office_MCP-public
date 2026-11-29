'use strict';

const { textUnits, norm, tablesContent } = require('../inventory.cjs');
const { withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');
const { UNRESOLVED } = require('./text.cjs');

/**
 * DOCX `page-setup` family (post-M7, W11 -- a NEW capability, not a source-migrated intent;
 * registered via src/adapters/docx/capabilities.cjs's NEW_INTENTS, disjoint from the 28/28
 * migration inventory, per the owner decision, option b). See docs/W11-PAGE-SETUP-DESIGN-20261007.md for
 * the full design.
 *
 * Measured live (test/live/docx-w11-1a-section-reflection-probe.live.cjs,
 * docx-w11-1b-section-write-probe.live.cjs, both accepted; two follow-up probes closing the
 * design doc's open questions):
 *   - GetFinalSection()/GetSections() expose the section object; GetPageWidth/GetPageHeight/
 *     SetPageSize, GetPageMargin-and-SetPageMargins, GetColumnsCount(+derived widths)/
 *     SetEqualColumns/SetNotEqualColumns, GetStartPageNumber/SetStartPageNumber, SetTitlePage are
 *     confirmed public and persistent across two reopens -- 16/16 cross-axis attribution checks
 *     (W11-1b), each axis changes only at its own call, every other axis stays put.
 *   - `columns`: SetEqualColumns(count, space) with count=2, space=720 (distinct values) read back
 *     via GetColumnsCount()===2 -- the first-position-is-count order is CONFIRMED. `space` is ALSO
 *     independently re-readable via GetColumnsSpaces() -- confirmed live, session + two reopens.
 *     An earlier version of this file believed `space` was not independently observable (confusing
 *     it with the DERIVED GetColumnsWidths) and verified count only; this was wrong and is fixed
 *     here -- both count and space are now part of L1/L3. The ARRAY LENGTH this getter returns is
 *     NOT always `count - 1`, though -- see spacesMatch()'s own GH #415 correction below: that
 *     count-1 claim was measured only at count=2, where it happens to equal a single-value array's
 *     length too.
 *   - `startPageNumber`: single argument, no order question.
 *   - `size`: SetPageSize(width, height) -- the 2-arg call (3rd argument OMITTED) is MEASURED
 *     EQUIVALENT to passing true/false there for the one axis tried (portrait, width < height):
 *     three disposable copies, 3rd arg true/false/omitted, all three identical -- size applies,
 *     w:orient stays "portrait", persists across reopen (docs/evidence/
 *     docx-w11-1c-pagesize-orient-20261007.json). NOT MEASURED: the landscape case (width > height)
 *     -- v1 therefore REFUSES a `size` with width > height at plan time (never silently pass an
 *     unmeasured shape through).
 *   - `margins`: SetPageMargins's measured ARGUMENT ORDER is (left, top, right, bottom) -- NOT the
 *     task field order (top, right, bottom, left). Measured with four DISTINCT values
 *     (1001/1102/1203/1304) specifically to discriminate the order (the first W11-1b evidence used
 *     an identical value at all four positions and could not): SetPageMargins(1001, 1102, 1203,
 *     1304) -> left=1001, top=1102, right=1203, bottom=1304, confirmed via the section getters
 *     (session + reopen) AND the saved <w:pgMar> attributes (docs/evidence/
 *     docx-w11-1d-margins-order-20261007.json). lower() below reorders the task's
 *     {top,right,bottom,left} fields into the call's (left,top,right,bottom) positions.
 *
 * Shape follows families/header-footer.cjs (section-global target, no paragraph selector):
 * section: { index, of } required and explicit (header-footer.cjs:86-89's own validation, copied).
 */

// GH #464 U1c-b: `headerDistance` / `footerDistance` -- the distance (twips) from the page edge to the header / footer of THIS section (<w:pgMar w:header / w:footer>). LIVE-measured (GH #464 U1c-a, prod DS): ApiSection.Set/GetHeaderDistance and Set/GetFooterDistance exist, take TWIPS
// (stored 1080 for a 1080 write, ratio 1), change only the addressed section's own field and leave every margin alone -- and the engine VALIDATES NOTHING (0, -10 and 100000 were all stored), so the range is refused HERE, before dispatch.
// GH #424 WRITE: `pageNumbering` -- a section's page-number FORMAT (<w:pgNumType w:fmt>) and/or its restart value CLEARED so numbering continues from the previous section (removes the stored <w:pgNumType w:start>
// attribute). Neither has a public setter path (the public ApiSection surface has none for either field -- GH #424 WRITE LIVE finding), so both go through the word /14 Bridge (docx.section.pageNumbering.write/v1).
// Readback is IN-SESSION ONLY (no public getter either): unlike every other field above, there is NO live "already matches" signal -- the ONLY proof is the saved package's own <w:pgNumType>
// (storedSectionPageNumberingVerify below, symmetric with read_page_setup's own pageNumberStart/pageNumberFormat). classify() therefore always attempts the write (never SATISFIED-without-writing, the SAFE
// default when a field cannot be read live); verifyPrimitive() below excludes it from the live L1 gate for the SAME reason.
const FIELDS = Object.freeze(['size', 'margins', 'columns', 'startPageNumber', 'type', 'headerDistance', 'footerDistance', 'pageNumbering']);
// GH #424 WRITE: the CLOSED, NAMED format list -- build-rev14.py's own FORMAT_CODES table (the OOXML ST_NumberFormat schema's own literal tokens), the SAME six values the Bridge capability accepts.
const PAGE_NUMBER_FORMAT_VALUES = Object.freeze(['decimal', 'lowerLetter', 'lowerRoman', 'none', 'upperLetter', 'upperRoman']);
// GH #455 U2b: the break type of an EXISTING section (OOXML <w:type> inside THAT section's sectPr = how the section BEGINS). LIVE-measured (GH #455 U1b probe, prod DS, the stored word/document.xml is the
// measure): doc.GetSections()[k].SetType(v) on a REOPENED file lands on exactly the k-th section's own type -- middle, first and final (GetFinalSection) alike, the round trip back to nextPage too -- every other
// section and every body text unchanged, and a fresh reopen's GetType equals the stored w:type. An INVALID value is swallowed by the engine (no effect, return false), so it is refused HERE, before dispatch.
const TYPE_VALUES = Object.freeze(['nextPage', 'evenPage', 'oddPage', 'continuous']);
const MARGIN_KEYS = Object.freeze(['top', 'right', 'bottom', 'left']);
// set_page_setup is a NEW_INTENTS capability (capabilities.cjs), not one of the 28 migrated
// intents -- it is deliberately NOT added to field-contract.cjs's STEP_KEYS, because that table's
// own acceptance test (test/acceptance/docx-m5-field-contract.test.cjs: "every registry intent has
// an accepted field set") asserts Object.keys(STEP_KEYS) equals the 28-intent registry 1:1; a 29th
// key there would break that gate, the same class of problem capabilities.cjs's own NEW_INTENTS
// split already solved for intents.cjs. field-contract.cjs's own fail-closed-unknown-field
// protection is therefore re-implemented HERE, locally, so it is not silently absent for this
// family's steps (field-contract.cjs's own comment: an intent outside STEP_KEYS is passed through
// with NO field check at all).
// storedPageNumberingHold: INTERNAL, never in the request schema (the validator refuses it from a caller) -- set ONLY by docx-write-tools.cjs resolveStoredPageNumberingSteps() when the BEFORE
// package already stores every requested pageNumbering sub-field (GH #424 WRITE no-op retry, the SAME class as GH #466 U1-G8's storedRowFlagsHold).
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'section', ...FIELDS, 'storedPageNumberingHold']);

const isPosInt = v => Number.isInteger(v) && v > 0;
const isNonNegInt = v => Number.isInteger(v) && v >= 0;

// GH #466 U1-G1: the arbitrary page size. LIVE-measured (the U1-G1 technique probe, prod DS): SetPageSize(w, h) stores w / h EXACTLY (portrait AND landscape, six rounds), leaves every margin and every other
// section alone, and the engine DERIVES w:orient from the ratio (w < h -> portrait, w > h -> landscape); the 3rd argument changes nothing in the stored values. The range is this release's own choice
// (1440..31680 twips = 1in..22in, the printable-paper span Word's own page-size dialog allows), not a measured limit; a SQUARE page is refused (the orient the engine writes for w == h was never measured).
const SIZE_TWIPS_MIN = 1440;
const SIZE_TWIPS_MAX = 31680;
function validateSize(size, index) {
  const keys = size && typeof size === 'object' ? Object.keys(size).sort().join(',') : '';
  if (keys === 'heightTwips,widthTwips') {
    const ok = v => Number.isInteger(v) && v >= SIZE_TWIPS_MIN && v <= SIZE_TWIPS_MAX;
    if (!ok(size.widthTwips) || !ok(size.heightTwips)) return { ok: false, detail: `step ${index}: set_page_setup size.widthTwips / size.heightTwips must be integers in ${SIZE_TWIPS_MIN}..${SIZE_TWIPS_MAX} (twips)` };
    if (size.widthTwips === size.heightTwips) return { ok: false, detail: `step ${index}: set_page_setup size with widthTwips == heightTwips (a square page) is not measured -- the orientation the engine stores for it is unknown` };
    return { ok: true, twips: true };
  }
  if (size && typeof size === 'object' && keys !== 'height,width' && (size.width !== undefined || size.height !== undefined) && (size.widthTwips !== undefined || size.heightTwips !== undefined)) {
    return { ok: false, detail: `step ${index}: set_page_setup size takes EITHER { width, height } (a preset paper size) OR { widthTwips, heightTwips } (an arbitrary size) -- not a mix` };
  }
  if (keys !== 'height,width') {
    return { ok: false, detail: `step ${index}: set_page_setup size requires exactly { width, height } or exactly { widthTwips, heightTwips }` };
  }
  if (!isPosInt(size.width) || !isPosInt(size.height)) {
    return { ok: false, detail: `step ${index}: set_page_setup size.width/height must be a positive integer (twips)` };
  }
  // landscape (width > height) in the { width, height } form is NOT part of the preset form -- refused (the { widthTwips, heightTwips } form carries the measured landscape case).
  if (size.width > size.height) {
    return { ok: false, detail: `step ${index}: set_page_setup size { width, height } with width > height (landscape) is only available as { widthTwips, heightTwips } -- the preset form is portrait (width <= height) only` };
  }
  return { ok: true };
}

function validateMargins(margins, index) {
  if (!margins || typeof margins !== 'object' || Object.keys(margins).sort().join(',') !== MARGIN_KEYS.slice().sort().join(',')) {
    return { ok: false, detail: `step ${index}: set_page_setup margins requires all four of ${MARGIN_KEYS.join(', ')}` };
  }
  for (const k of MARGIN_KEYS) {
    if (!isNonNegInt(margins[k])) return { ok: false, detail: `step ${index}: set_page_setup margins.${k} must be a non-negative integer (twips)` };
  }
  return { ok: true };
}

// GH #466 U1-G12 (LIVE, prod DS, u466g12-probe-live.json): ApiSection.SetNotEqualColumns(widths, spaces) on an EXISTING section stores `<w:cols w:num=N w:equalWidth="0">` + one <w:col w:w w:space> per column (the LAST column's own
// space is stored 0), the live getters (GetColumnsCount / GetColumnsSpaces / the derived GetColumnsWidths) read it back, and a repeat is idempotent. The engine returns false and changes nothing for a wrong spaces COUNT, an empty list and a
// single column -- but STORES a 0, a negative and a wider-than-the-text width: so the shape, the signs and the TEXT WIDTH (page width - left - right margin; the gutter is not part of the measured fact) are refused HERE, before any write.
// NAMED, MEASURED LIMIT: SetEqualColumns on a section that was UNEQUAL leaves the old <w:col> children in the file (num=2 with 3 children) -- the public API has no way to clear them (the section's Column methods are the five Get/Set ones),
// so the stored verify NAMES it (a warning on the receipt, never a refusal of the existing equal path); the next step is a Bridge capability.
const COLUMNS_MAX = 12;
function validateColumns(columns, index) {
  const keys = columns && typeof columns === 'object' ? Object.keys(columns).sort().join(',') : '';
  if (keys === 'spaces,widths') {
    const { widths, spaces } = columns;
    if (!Array.isArray(widths) || !Array.isArray(spaces)) return { ok: false, detail: `step ${index}: set_page_setup columns.widths and columns.spaces must be arrays of integers (twips)` };
    if (widths.length < 2 || widths.length > COLUMNS_MAX) return { ok: false, detail: `step ${index}: set_page_setup columns.widths needs 2..${COLUMNS_MAX} columns (a single / equal layout is columns { count, space })` };
    if (spaces.length !== widths.length - 1) return { ok: false, detail: `step ${index}: set_page_setup columns.spaces must hold exactly widths.length - 1 gaps (${widths.length - 1}), got ${spaces.length} -- the engine would refuse it silently` };
    for (const [name, list] of [['widths', widths], ['spaces', spaces]]) for (const v of list) if (!isPosInt(v)) return { ok: false, detail: `step ${index}: set_page_setup columns.${name} entries must be positive integers (twips) -- the engine stores 0 / a negative as given` };
    return { ok: true, unequal: true };
  }
  if (!columns || typeof columns !== 'object' || keys !== 'count,space') {
    return { ok: false, detail: `step ${index}: set_page_setup columns requires exactly { count, space } or exactly { widths, spaces }` };
  }
  if (!isPosInt(columns.count)) return { ok: false, detail: `step ${index}: set_page_setup columns.count must be a positive integer` };
  if (!isNonNegInt(columns.space)) return { ok: false, detail: `step ${index}: set_page_setup columns.space must be a non-negative integer (twips)` };
  return { ok: true };
}

/** GH #424 U1d: the documented range of a restart is 1..9999 (a practical cap, not a measured limit -- the tool schema holds the same). 0 is a SEPARATE, named refusal: the engine STORES a 0 (`<w:pgNumType w:start="0">`, a start at 0, NOT "continue the previous section" -- GH #424 U0b probe), so it is never passed through as an un-restart. */
const START_PAGE_NUMBER_MAX = 9999;
function validateStartPageNumber(n, index) {
  if (n === 0) return { ok: false, detail: `step ${index}: set_page_setup startPageNumber 0 is refused: the engine stores 0 as a start of 0, it does NOT continue the previous section's numbering (the range is 1..${START_PAGE_NUMBER_MAX}; an existing restart cannot be cleared through this tool)` };
  if (!isPosInt(n) || n > START_PAGE_NUMBER_MAX) return { ok: false, detail: `step ${index}: set_page_setup startPageNumber must be an integer 1..${START_PAGE_NUMBER_MAX}` };
  return { ok: true };
}

function validateDistance(name, v, index) {
  if (!isNonNegInt(v)) return { ok: false, detail: `step ${index}: set_page_setup ${name} must be a non-negative integer (twips; 0 is valid) -- the engine stores any number it is given, so a negative / fractional value is refused here` };
  return { ok: true };
}

function validateType(type, index) {
  if (!TYPE_VALUES.includes(type)) return { ok: false, detail: `step ${index}: set_page_setup type must be one of ${TYPE_VALUES.join(' | ')} (an invalid value is silently swallowed by the engine, so it is refused here)` };
  return { ok: true };
}

/** GH #424 WRITE: { format?, continueFromPrevious? } -- at least one required, format a CLOSED named list, continueFromPrevious only the literal `true` (the Bridge capability's own contract: it never accepts a derived/guessed value through). */
function validatePageNumbering(pn, index) {
  if (!pn || typeof pn !== 'object' || Array.isArray(pn)) return { ok: false, detail: `step ${index}: set_page_setup pageNumbering must be an object` };
  for (const key of Object.keys(pn)) if (key !== 'format' && key !== 'continueFromPrevious') return { ok: false, detail: `step ${index}: set_page_setup pageNumbering accepts only format / continueFromPrevious, got .${key}` };
  const hasFormat = Object.prototype.hasOwnProperty.call(pn, 'format');
  const hasContinue = Object.prototype.hasOwnProperty.call(pn, 'continueFromPrevious');
  if (!hasFormat && !hasContinue) return { ok: false, detail: `step ${index}: set_page_setup pageNumbering requires at least one of format, continueFromPrevious` };
  if (hasFormat && !PAGE_NUMBER_FORMAT_VALUES.includes(pn.format)) return { ok: false, detail: `step ${index}: set_page_setup pageNumbering.format must be one of ${PAGE_NUMBER_FORMAT_VALUES.join(' | ')}` };
  if (hasContinue && pn.continueFromPrevious !== true) return { ok: false, detail: `step ${index}: set_page_setup pageNumbering.continueFromPrevious must be literally true` };
  return { ok: true, hasFormat, hasContinue };
}

function plan(step, index) {
  if (step.intent !== 'set_page_setup') return { ok: false, detail: `step ${index}: ${step.intent} is not a page-setup intent` };
  // no `selector` in STEP_KEYS at all -- a caller sending one is caught here, as an unknown field
  // (unlike header-footer.cjs, which accepts-then-refuses selector with its own reason, since
  // set_page_setup never had a source intent that took one).
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (set_page_setup).${key}` };
  }
  const s = step.section;
  if (!s || typeof s !== 'object' || Object.keys(s).sort().join(',') !== 'index,of' || !Number.isInteger(s.index) || !Number.isInteger(s.of) || s.of < 1 || s.index < 0 || s.index >= s.of) {
    return { ok: false, detail: `step ${index}: set_page_setup requires section: { index, of } (integers, 0 <= index < of = the section count) -- no implicit section` };
  }
  const present = FIELDS.filter(f => step[f] !== undefined);
  if (present.length === 0) return { ok: false, detail: `step ${index}: set_page_setup requires at least one of ${FIELDS.join(', ')}` };
  const fields = {};
  if (step.size !== undefined) {
    const v = validateSize(step.size, index); if (!v.ok) return v;
    fields.size = v.twips ? { width: step.size.widthTwips, height: step.size.heightTwips, form: 'twips' } : { width: step.size.width, height: step.size.height };
  }
  if (step.margins !== undefined) {
    const v = validateMargins(step.margins, index); if (!v.ok) return v;
    fields.margins = MARGIN_KEYS.reduce((o, k) => ({ ...o, [k]: step.margins[k] }), {});
  }
  if (step.columns !== undefined) {
    const v = validateColumns(step.columns, index); if (!v.ok) return v;
    fields.columns = v.unequal ? { widths: Object.freeze(step.columns.widths.slice()), spaces: Object.freeze(step.columns.spaces.slice()) } : { count: step.columns.count, space: step.columns.space };
  }
  if (step.startPageNumber !== undefined) {
    const v = validateStartPageNumber(step.startPageNumber, index); if (!v.ok) return v;
    fields.startPageNumber = step.startPageNumber;
  }
  if (step.type !== undefined) {
    const v = validateType(step.type, index); if (!v.ok) return v;
    fields.type = step.type;
  }
  for (const name of ['headerDistance', 'footerDistance']) {
    if (step[name] === undefined) continue;
    const v = validateDistance(name, step[name], index); if (!v.ok) return v;
    fields[name] = step[name];
  }
  if (step.pageNumbering !== undefined) {
    const v = validatePageNumbering(step.pageNumbering, index); if (!v.ok) return v;
    // GH #424 WRITE: continueFromPrevious and startPageNumber write the SAME <w:pgNumType w:start> attribute with opposite intent (one clears it, the other sets a literal value) -- refused together, named, before dispatch; never silently let the LAST call in commandBody win.
    if (v.hasContinue && step.pageNumbering.continueFromPrevious === true && step.startPageNumber !== undefined) {
      return { ok: false, detail: `step ${index}: set_page_setup pageNumbering.continueFromPrevious and startPageNumber both write the section's <w:pgNumType w:start> attribute -- one clears it, the other sets a literal value; request only one` };
    }
    fields.pageNumbering = { ...(v.hasFormat ? { format: step.pageNumbering.format } : {}), ...(v.hasContinue ? { continueFromPrevious: true } : {}) };
  }
  if (step.storedPageNumberingHold !== undefined && (step.storedPageNumberingHold !== true || step.pageNumbering === undefined)) return { ok: false, detail: `step ${index}: storedPageNumberingHold is internal and only valid beside pageNumbering` };
  const selector = Object.freeze({ section: Object.freeze({ index: s.index, of: s.of }) });
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector,
      sectionIndex: s.index, sectionCount: s.of, fields: Object.freeze(fields),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(step.storedPageNumberingHold === true ? { storedPageNumberingHolds: true } : {}),
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation ----------------------------------------------------------------------------

const sectionAt = (sections, i) => sections[i] || null;

/**
 * Equal-column spacing: GetColumnsSpaces() returns the gap width(s) between equal columns. W11-4:
 * this IS independently re-readable -- confirmed live, session + two reopens (docs/evidence/
 * docx-w11-1b-section-write-20261007.json R2/R3). The earlier belief that only GetColumnsWidths (a
 * DERIVED value, recomputed from size/margins) existed was wrong -- GetColumnsCount's own sibling
 * array getter was simply never checked.
 *
 * GH #415 CORRECTION (LIVE, zero): the array's LENGTH is not always `count - 1`. That claim was
 * measured only at count=2, where `count - 1` and a single-value array are the SAME number (1) --
 * one data point cannot discriminate between the two hypotheses. At count=3 the live engine
 * returns a SINGLE value (length 1), not two gaps. Until counts 2/3/4+ are all independently
 * measured (this family's own LIVE harness), either shape is accepted -- every element still has
 * to equal the requested space, so a wrong value is still caught; only the LENGTH question is open.
 */
function spacesMatch(sec, wantSpace, wantCount) {
  const arr = sec && sec.columnsSpaces;
  if (!Array.isArray(arr)) return false;
  if (wantCount <= 1) return arr.length === 0;
  const acceptableLengths = wantCount === 2 ? [1] : [1, wantCount - 1];
  return acceptableLengths.includes(arr.length) && arr.every(v => v === wantSpace);
}

/** Which of the requested fields already match, reading each via its OWN getter -- never the write args. */
const arrEq = (a, b) => Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((v, i) => v === b[i]);
function fieldMatches(sec, field, want) {
  if (!sec) return false;
  if (field === 'columns' && want.widths) return sec.columnsCount === want.widths.length && arrEq(sec.columnsSpaces, want.spaces) && arrEq(sec.columnsWidths, want.widths);
  if (field === 'size') return sec.pageWidth === want.width && sec.pageHeight === want.height;
  if (field === 'margins') return MARGIN_KEYS.every(k => sec.margins && sec.margins[k] === want[k]);
  if (field === 'columns') return sec.columnsCount === want.count && spacesMatch(sec, want.space, want.count);
  if (field === 'startPageNumber') return sec.startPageNumber === want;
  if (field === 'type') return sec.type === want;
  if (field === 'headerDistance') return sec.headerDistance === want;
  if (field === 'footerDistance') return sec.footerDistance === want;
  // GH #424 WRITE: pageNumbering has NO live getter at all (no public ApiSection surface for
  // either field) -- `false`, always, so classify() always attempts the write (never silently
  // skips a real write by guessing it already matches); sectionState()'s own exclusion below
  // keeps this out of the live L1 gate for the fields that CAN be read.
  if (field === 'pageNumbering') return false;
  return false;
}

const isUnobservable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;

/** Which requested fields currently read as UNOBSERVABLE (a missing/throwing getter, never a guessed number). */
function unobservableFields(sec, fields, wanted = {}) {
  const out = [];
  for (const f of fields) {
    if (f === 'size' && (isUnobservable(sec.pageWidth) || isUnobservable(sec.pageHeight))) out.push(f);
    if (f === 'margins' && MARGIN_KEYS.some(k => isUnobservable(sec.margins && sec.margins[k]))) out.push(f);
    if (f === 'columns' && (isUnobservable(sec.columnsCount) || isUnobservable(sec.columnsSpaces) || (wanted.columns && wanted.columns.widths && (!Array.isArray(sec.columnsWidths) || isUnobservable(sec.columnsWidths))))) out.push(f);
    if (f === 'startPageNumber' && isUnobservable(sec.startPageNumber)) out.push(f);
    if (f === 'type' && (sec.type === undefined || sec.type === null || isUnobservable(sec.type))) out.push(f);
    if ((f === 'headerDistance' || f === 'footerDistance') && (typeof sec[f] !== 'number' || isUnobservable(sec[f]))) out.push(f);
  }
  return out;
}

function sectionState(primary, op) {
  const d = primary && primary.document;
  const sections = d ? d.sections : null;
  if (!Array.isArray(sections)) return { ok: false, reason: 'sections-unreadable' };
  if (sections.length !== op.sectionCount) return { ok: false, reason: 'FAIL_CLOSED:section-descriptor-mismatch', sectionCount: sections.length };
  const sec = sectionAt(sections, op.sectionIndex);
  const fields = Object.keys(op.fields);
  const matches = fields.map(f => fieldMatches(sec, f, op.fields[f]));
  const done = sec !== null && matches.length > 0 && matches.every(Boolean);
  const unobservable = sec ? unobservableFields(sec, fields, op.fields) : [];
  return { ok: true, sections, sec, done, fields, unobservable };
}

// ---- classify / resolve -------------------------------------------------------------------------

/** GH #464 U1c-b: a distance larger than the page HEIGHT (the section's own, or the one this same step sets) cannot place a header / footer on the page -> the named refusal, before any dispatch; null when fine */
function distanceTooFar(sec, fields) {
  const height = fields.size ? fields.size.height : sec && sec.pageHeight;
  if (typeof height !== 'number') return null;
  for (const name of ['headerDistance', 'footerDistance']) if (fields[name] !== undefined && fields[name] > height) return `FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-${name}-exceeds-page-height:${fields[name]}>${height}`;
  return null;
}

/** GH #466 U1-G12: the unequal columns (all widths + all gaps) must fit the TEXT width of the section -- page width - left - right margin, the values this same step sets taking precedence; the engine stores a wider layout without a word. null when fine */
function columnsTooWide(sec, fields) {
  const c = fields.columns; if (!c || !c.widths) return null;
  const pw = fields.size ? fields.size.width : sec && sec.pageWidth; const m = fields.margins || (sec && sec.margins) || {};
  if (typeof pw !== 'number' || typeof m.left !== 'number' || typeof m.right !== 'number') return `FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-columns-text-width-unobservable`;
  const total = c.widths.reduce((a, v) => a + v, 0) + c.spaces.reduce((a, v) => a + v, 0); const text = pw - m.left - m.right;
  return total > text ? `FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-columns-exceed-text-width:${total}>${text}` : null;
}

function classify(primary, op) {
  const s = sectionState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, sectionCount: s.sectionCount } };
  // GH #424 WRITE no-op retry (a second LIVE testing window): a pageNumbering-ONLY step
  // whose requested fields the BEFORE package already STORES (op.storedPageNumberingHolds, set by
  // the write tool from the saved package, never by a caller) is SATISFIED before any dispatch --
  // the existing SATISFIED path (no write, no save barrier). The SAME class as GH #466 U1-G8's
  // storedRowFlagsHold: a no-op write never advances the document's version, so the persistence
  // barrier that waits for one cannot succeed (LIVE: task-persistence-barrier-failed).
  if (op.storedPageNumberingHolds === true && op.fields.pageNumbering && Object.keys(op.fields).length === 1) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { section: op.sectionIndex, fields: op.fields, proof: 'stored-before-package-holds-every-requested-pageNumbering-field' } };
  }
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { section: op.sectionIndex, fields: op.fields, proof: 'fresh-live-section-matches-every-requested-field' } };
  }
  if (!s.sec) return { state: 'FAIL_CLOSED', evidence: { reason: 'section-unreadable' } };
  if (s.unobservable.length) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:page-setup-field-unobservable:${s.unobservable.join(',')}` } };
  const tooFar = distanceTooFar(s.sec, op.fields); if (tooFar) return { state: 'FAIL_CLOSED', evidence: { reason: tooFar } };
  const tooWide = columnsTooWide(s.sec, op.fields); if (tooWide) return { state: 'FAIL_CLOSED', evidence: { reason: tooWide } };
  return { state: 'APPLY', evidence: { section: op.sectionIndex, fields: op.fields } };
}

const columnsClearStaleProven = primary => !!(primary && primary.internalGate && primary.internalGate.sectionColumnsClearStaleWriteBridge === true);
// GH #424 WRITE: the pageNumbering Bridge WRITE (word /14 only) -- the SAME "introduced-at-this-runtime-only" gate the clearStale/cantSplit capabilities above use; a request on a runtime that has not proven it is refused HERE, named, before dispatch (never falls back to the non-existent public setter).
const pageNumberingProven = primary => !!(primary && primary.internalGate && primary.internalGate.pageNumberingWriteBridge === true);

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'set_page_setup') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = sectionState(primary, op);
  const up = r => r.toUpperCase().replace(/-/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  if (!s.sec) return { ok: false, target: null, selector, ambiguity: 'SECTION_UNREADABLE' };
  if (!s.done && s.unobservable.length) return { ok: false, target: null, selector, ambiguity: `PAGE_SETUP_FIELD_UNOBSERVABLE:${s.unobservable.join(',').toUpperCase()}` };
  // GH #424 WRITE: a pageNumbering request on a runtime that has not proven the word /14 Bridge is refused HERE, named, before dispatch -- the public ApiSection surface has no setter for either field (GH #424 WRITE LIVE finding), so there is no fallback to fall back to.
  if (op.fields.pageNumbering && !pageNumberingProven(primary)) return { ok: false, target: null, selector, ambiguity: 'PAGE_SETUP_PAGENUMBERING_RUNTIME_NOT_PROVEN' };
  // GH #466 U1-G12: an EQUAL columns request on a runtime that proved the /13 clearStale Bridge also clears the old <w:col> children (the measured stale hazard); every other request / runtime stays byte-identical to before this unit.
  const clearStale = !!(op.fields.columns && !op.fields.columns.widths && columnsClearStaleProven(primary));
  return { ok: true, target: { kind: 'section_page_setup', sectionIndex: op.sectionIndex, sectionCount: op.sectionCount, fields: op.fields, ...(clearStale ? { columnsClearStale: true } : {}), ...(op.fields.pageNumbering ? { bridgePageNumberingWrite: true } : {}) }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'section_page_setup' && target.sectionIndex === op.sectionIndex && target.sectionCount === op.sectionCount;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'page-setup-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'pageSetup', action: 'pageSetup', sectionIndex: target.sectionIndex, sectionCount: target.sectionCount, fields: target.fields,
    ...(target.columnsClearStale === true ? { bridgeSectionColumnsClearStaleWrite: true } : {}),
    ...(target.bridgePageNumberingWrite === true ? { bridgePageNumberingWrite: true } : {}) });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand, public API only. Re-checks the section count and index (header-footer.cjs's own
 * re-check shape). `margins` is REORDERED here from the task's {top,right,bottom,left} into the
 * measured call order (left, top, right, bottom); the task-facing field names never
 * change, only the positional call this function builds.
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const secs = doc.GetSections() || [];
  if (secs.length !== m.sectionCount) return;
  const sec = secs[m.sectionIndex];
  if (!sec) return;
  if (m.fields.size) { const g = m.fields.size; sec.SetPageSize(g.width, g.height); }
  if (m.fields.margins) { const g = m.fields.margins; sec.SetPageMargins(g.left, g.top, g.right, g.bottom); }
  if (m.fields.columns) { const g = m.fields.columns; if (g.widths) sec.SetNotEqualColumns(g.widths, g.spaces); else sec.SetEqualColumns(g.count, g.space); }
  // GH #466 U1-G12: ONLY when lower() proved the /13 Bridge -- after SetEqualColumns, the section's own old <w:col> children are cleared (idempotent: nothing is written at zero children); the saved package is the judge (the stale warning stays when this did not take).
  // the call's own result is kept and RETURNED as clearStale (the driver lifts it onto the dispatch result): the TRACE that says whether the Bridge was called and what it answered (applied / alreadyClear / a named refusal / threw)
  let clearStale = null;
  if (m.bridgeSectionColumnsClearStaleWrite === true && m.fields.columns && !m.fields.columns.widths) { try { clearStale = __eoGh466SectionColumnsClearStaleWrite({ section: m.sectionIndex }); } catch (e) { clearStale = { ok: false, stage: 'threw', reason: String(e && e.message || e).slice(0, 120) }; } }
  if (m.fields.startPageNumber !== undefined) sec.SetStartPageNumber(m.fields.startPageNumber);
  // GH #424 WRITE: ONLY when resolve() proved the /14 Bridge -- neither field has a public setter, so both go through __eoGh424PageNumberingWrite. The call's own result is kept and RETURNED as
  // pageNumbering (the driver lifts it onto the dispatch result): the TRACE that says whether the Bridge was called and what it answered (applied / a named refusal / threw).
  let pageNumbering = null;
  if (m.bridgePageNumberingWrite === true && m.fields.pageNumbering) {
    const pnArgs = { section: m.sectionIndex };
    if (m.fields.pageNumbering.format !== undefined) pnArgs.format = m.fields.pageNumbering.format;
    if (m.fields.pageNumbering.continueFromPrevious === true) pnArgs.continueFromPrevious = true;
    try { pageNumbering = __eoGh424PageNumberingWrite(pnArgs); } catch (e) { pageNumbering = { ok: false, stage: 'threw', reason: String(e && e.message || e).slice(0, 120) }; }
  }
  if (m.fields.type !== undefined) sec.SetType(m.fields.type);
  if (m.fields.headerDistance !== undefined) sec.SetHeaderDistance(m.fields.headerDistance);
  if (m.fields.footerDistance !== undefined) sec.SetFooterDistance(m.fields.footerDistance);
  return (clearStale || pageNumbering) ? { ...(clearStale ? { clearStale } : {}), ...(pageNumbering ? { pageNumbering } : {}) } : undefined;
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** The main body as the reads see it -- same shape as header-footer.cjs's bodyKey, reused. */
function bodyKey(primary) {
  const d = (primary && primary.document) || {};
  return JSON.stringify({ units: textUnits(primary).map(u => [u.kind, norm(u.text)]), tables: tablesContent(d.tables), footnotes: d.footnotes || null, endnotes: d.endnotes || null, bookmarks: d.bookmarks || null, images: ((primary && primary.images) || []).length, inMainBody: d.inMainBody === undefined ? null : d.inMainBody });
}

/** Every OTHER section's own page setup, unaffected by this op. */
function otherFieldsOfSection(sec) {
  if (!sec) return null;
  // GH #313: `type` joins the compared fields -- a set_page_setup op must not silently change a
  // section's own break type any more than its size/margins/columns/startPageNumber.
  return JSON.stringify({ pageWidth: sec.pageWidth, pageHeight: sec.pageHeight, margins: sec.margins, columnsCount: sec.columnsCount, startPageNumber: sec.startPageNumber, type: sec.type, headerDistance: sec.headerDistance, footerDistance: sec.footerDistance });
}

function otherSectionsKey(sections, exceptIndex) {
  return JSON.stringify(sections.map((s, i) => (i === exceptIndex ? null : otherFieldsOfSection(s))));
}

/**
 * L1: every requested field now matches, via its own getter; the section count unchanged.
 * GH #424 WRITE: `pageNumbering` has NO live getter (build-rev14.py's own design: readback is
 * IN-SESSION only), so it is EXCLUDED from this live gate -- the SAME way the section's stale
 * <w:col> children (clearStale, a non-FIELDS side effect) never participated in L1 either. A
 * pageNumbering-only request therefore passes L1 trivially (ok: true): the ONLY proof this
 * capability has is storedSectionPageNumberingVerify below, a separate, later stage.
 */
function verifyPrimitive(op, before, after) {
  const liveFields = { ...op.fields }; delete liveFields.pageNumbering;
  const hasLiveFields = Object.keys(liveFields).length > 0;
  const liveOp = hasLiveFields ? { ...op, fields: liveFields } : op;
  const b = sectionState(before && before.primary, liveOp);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = sectionState(after && after.primary, liveOp);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const ok = hasLiveFields ? (!b.done && a.done) : true;
  return { ok, evidence: { section: op.sectionIndex, fields: op.fields, sectionReadAfter: a.sec } };
}

/**
 * L3, PRIMITIVE_INTEGRAL (same owner placement rule as edit_header/edit_footer -- intents.cjs's own
 * comment on a section-global, no-selector intent: the body and every other part/section must not
 * change, as part of success). Preserved: the body; every OTHER field of the SAME section not
 * requested by this step (the W11-1b write-probe's own 16/16 cross-axis matrix, promoted from a
 * measurement technique into a verification requirement, design doc point 3); every OTHER section's
 * own page setup.
 */
function verifyPreservationCore(op, before, after) {
  const b = sectionState(before && before.primary, op);
  const a = sectionState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const requested = new Set(Object.keys(op.fields));
  // GH #424 WRITE: continueFromPrevious clears the SAME <w:pgNumType w:start> attribute
  // startPageNumber sets (build-rev14.py's own control round: a section already carrying a named,
  // non-null fmt lost its start attribute the same way after the -1 call) -- excluded from the
  // "must stay unchanged" axis here too, so a successful clear is not mistaken for an unrequested
  // change (startPageNumber itself is already refused from co-occurring with it, in plan()).
  if (op.fields.pageNumbering && op.fields.pageNumbering.continueFromPrevious === true) requested.add('startPageNumber');
  // GH #313: `type` was never one of set_page_setup's own FIELDS (it was set only by insert_section_break, at break-creation time), so it was ALWAYS checked as "must stay unchanged". GH #455 U2b: it
  // IS a field now -- when requested it leaves the "must stay unchanged" set (the filter below), when NOT requested it is still checked as unchanged, like every other unrequested axis.
  const axisKeys = { size: ['pageWidth', 'pageHeight'], margins: ['margins'], columns: ['columnsCount', 'columnsSpaces'], startPageNumber: ['startPageNumber'], type: ['type'], headerDistance: ['headerDistance'], footerDistance: ['footerDistance'] };
  const changedOwnSectionFields = Object.keys(axisKeys).filter(f => !requested.has(f)).filter(f => {
    const keyOf = sec => JSON.stringify(axisKeys[f].map(k => sec && sec[k]));
    return keyOf(b.sec) !== keyOf(a.sec);
  });
  const sameOtherSections = otherSectionsKey(b.sections, op.sectionIndex) === otherSectionsKey(a.sections, op.sectionIndex);
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = changedOwnSectionFields.length === 0 && sameOtherSections && sameBody;
  return { ok, evidence: { changedOwnSectionFields, otherSectionsUnchanged: sameOtherSections, bodyUnchanged: sameBody, sectionCount: a.sections.length } };
}

function verifyPreservation(op, before, after) {
  return withPendingRevisionPreservation(verifyPreservationCore(op, before, after), before, after);
}

/** L2: the final section holds exactly the requested fields; the section count as declared.
 * A LIVE finding: `pageNumbering` has NO live getter
 * (fieldMatches above returns `false` for it, always, by design) -- verifyPrimitive already
 * excludes it from the live `done` axis the SAME way (`liveFields`/`hasLiveFields`), but THIS
 * check never did, so a `wholeTaskChecks` for a pageNumbering-only task always read
 * `s.done === false` and the whole task reported EXECUTION_FAILED even though the write applied
 * and the STORED package held the requested value (storedSectionPageNumberingVerify's own,
 * separate proof). Same exclusion here, same reasoning: no live fields left to check after
 * removing pageNumbering means this check has nothing to fail on, so it passes -- the stored
 * verify remains the ONLY evidence for that field, same as verifyPrimitive. */
function wholeTaskChecks(op, finalObservation) {
  const liveFields = { ...op.fields }; delete liveFields.pageNumbering;
  const hasLiveFields = Object.keys(liveFields).length > 0;
  const liveOp = hasLiveFields ? { ...op, fields: liveFields } : op;
  const s = sectionState(finalObservation.primary, liveOp);
  const ok = hasLiveFields ? (s.ok && s.done) : s.ok;
  return [{ name: `${op.id}: section ${op.sectionIndex}/${op.sectionCount} page setup matches ${Object.keys(op.fields).join('+')}`, ok }];
}

/**
 * GH #455 U2b: the STORED verify of a `type` request, judged on the saved package's section types (section-type-xml.cjs, document order), before vs after the write. The live view is not the proof:
 * the n-th stored sectPr is the n-th section, and the requested section holds EXACTLY the requested type, every OTHER section keeps its own, and the section count did not move.
 * Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches, failureReason }.
 */
function storedSectionTypeVerify(op, before, after) {
  if (!op || !op.fields || op.fields.type === undefined) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-type-request' };
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-section-types-unreadable' };
  const mismatches = [];
  if (before.length !== op.sectionCount) return { status: 'NOT_MEASURED', mismatches, failureReason: `stored-section-count-before-differs-from-the-request:${before.length}!=${op.sectionCount}` };
  if (after.length !== before.length) mismatches.push({ part: 'section-count', want: before.length, have: after.length });
  else {
    after.forEach((t, i) => {
      const want = i === op.sectionIndex ? op.fields.type : before[i];
      if (t !== want) mismatches.push({ part: i === op.sectionIndex ? `section[${i}].type` : `section[${i}].type (must not change)`, want, have: t });
    });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null };
}

/**
 * GH #464 U1c-b: the STORED verify of a `headerDistance` / `footerDistance` request, judged on the saved package's `<w:pgMar>` header / footer of every section (section-distance-xml.cjs, document order), before vs after the write: the requested section holds EXACTLY the requested
 * value(s), its OTHER distance and every OTHER section keep their own, the section count did not move. Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches, failureReason }.
 */
function storedSectionDistanceVerify(op, before, after) {
  const asked = ['headerDistance', 'footerDistance'].filter(f => op && op.fields && op.fields[f] !== undefined);
  if (asked.length === 0) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-distance-request' };
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-section-distances-unreadable' };
  const mismatches = [];
  if (before.length !== op.sectionCount) return { status: 'NOT_MEASURED', mismatches, failureReason: `stored-section-count-before-differs-from-the-request:${before.length}!=${op.sectionCount}` };
  if (after.length !== before.length) mismatches.push({ part: 'section-count', want: before.length, have: after.length });
  else {
    after.forEach((s, i) => {
      for (const f of ['headerDistance', 'footerDistance']) {
        const want = i === op.sectionIndex && asked.includes(f) ? op.fields[f] : before[i][f];
        if (s[f] !== want) mismatches.push({ part: i === op.sectionIndex && asked.includes(f) ? `section[${i}].${f}` : `section[${i}].${f} (must not change)`, want, have: s[f] });
      }
    });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null };
}

/**
 * GH #466 U1-G1: the STORED verify of an arbitrary `size` request ({ widthTwips, heightTwips } form only -- the preset { width, height } form is unchanged), judged on the saved package's `<w:pgSz>` / `<w:pgMar>` of every
 * section (section-size-xml.cjs, document order), before vs after the write, by VALUE (the engine re-serialises the sectPr bytes of a real write -- the U1-G1 probe): the addressed section holds exactly the requested w / h and
 * the orientation the ratio implies (w < h portrait, w > h landscape); its margins keep their value (except the ones this same step also asked for); every OTHER section's size and margins and the section count did not move.
 * Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches, failureReason }.
 */
function storedSectionSizeVerify(op, before, after) {
  const sz = op && op.fields && op.fields.size;
  if (!sz || sz.form !== 'twips') return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-arbitrary-size-request' };
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-section-sizes-unreadable' };
  const mismatches = [];
  if (before.length !== op.sectionCount) return { status: 'NOT_MEASURED', mismatches, failureReason: `stored-section-count-before-differs-from-the-request:${before.length}!=${op.sectionCount}` };
  if (after.length !== before.length) return { status: 'MISMATCH', mismatches: [{ part: 'section-count', want: before.length, have: after.length }], failureReason: null };
  const askedMargin = k => (op.fields.margins !== undefined && MARGIN_KEYS.includes(k)) || (k === 'header' && op.fields.headerDistance !== undefined) || (k === 'footer' && op.fields.footerDistance !== undefined);
  after.forEach((s, i) => {
    const b = before[i]; const target = i === op.sectionIndex;
    const want = target ? { widthTwips: sz.width, heightTwips: sz.height, orientation: sz.width > sz.height ? 'landscape' : 'portrait' } : { widthTwips: b.widthTwips, heightTwips: b.heightTwips, orientation: b.orientation };
    for (const k of ['widthTwips', 'heightTwips', 'orientation']) if (s[k] !== want[k]) mismatches.push({ part: target ? `section[${i}].${k}` : `section[${i}].${k} (must not change)`, want: want[k], have: s[k] });
    for (const k of Object.keys(b.margins || {})) {
      if (target && askedMargin(k)) continue;
      if ((s.margins || {})[k] !== b.margins[k]) mismatches.push({ part: `section[${i}].margin.${k} (must not change)`, want: b.margins[k], have: (s.margins || {})[k] });
    }
  });
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null };
}

/**
 * GH #424 U1d: the STORED verify of a `startPageNumber` request, judged on the saved package's `<w:pgNumType>` of every section (section-pgnum-xml.cjs, document order), before vs after the write: the requested section holds EXACTLY the requested start, its fmt / chapStyle and every OTHER section's
 * start / fmt / chapStyle are unchanged, the section count did not move. Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches, failureReason }.
 */
function storedSectionStartVerify(op, before, after) {
  if (!op || !op.fields || op.fields.startPageNumber === undefined) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-start-page-number-request' };
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-section-page-numbers-unreadable' };
  const mismatches = [];
  if (before.length !== op.sectionCount) return { status: 'NOT_MEASURED', mismatches, failureReason: `stored-section-count-before-differs-from-the-request:${before.length}!=${op.sectionCount}` };
  if (after.length !== before.length) mismatches.push({ part: 'section-count', want: before.length, have: after.length });
  else {
    after.forEach((s, i) => {
      for (const f of ['start', 'format', 'chapStyle']) {
        const asked = i === op.sectionIndex && f === 'start'; const want = asked ? op.fields.startPageNumber : before[i][f];
        if (s[f] !== want) mismatches.push({ part: asked ? `section[${i}].start` : `section[${i}].${f} (must not change)`, want, have: s[f] });
      }
    });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null };
}

/**
 * GH #424 WRITE: the STORED verify of a `pageNumbering` request ({ format?, continueFromPrevious? }), judged on the SAME saved `<w:pgNumType>` storedSectionStartVerify above reads
 * (section-pgnum-xml.cjs, document order), before vs after the write: the requested section holds EXACTLY the requested format (or keeps its own, if format was not requested) and EXACTLY
 * `start: null` when continueFromPrevious was requested (the engine's own -1 sentinel removes the stored attribute -- build-rev14.py's own LIVE-measured contract) or keeps its own start otherwise;
 * chapStyle and every OTHER section's start / fmt / chapStyle are unchanged, the section count did not move. This is the ONLY proof the capability has -- the Bridge write itself has no live
 * readback. Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches, failureReason }.
 */
function storedSectionPageNumberingVerify(op, before, after) {
  const pn = op && op.fields && op.fields.pageNumbering;
  if (!pn) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-pageNumbering-request' };
  if (!Array.isArray(before) || !Array.isArray(after)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-section-page-numbers-unreadable' };
  const mismatches = [];
  if (before.length !== op.sectionCount) return { status: 'NOT_MEASURED', mismatches, failureReason: `stored-section-count-before-differs-from-the-request:${before.length}!=${op.sectionCount}` };
  if (after.length !== before.length) mismatches.push({ part: 'section-count', want: before.length, have: after.length });
  else {
    after.forEach((s, i) => {
      const target = i === op.sectionIndex;
      for (const f of ['start', 'format', 'chapStyle']) {
        let want = before[i][f];
        if (target && f === 'start' && pn.continueFromPrevious === true) want = null;
        if (target && f === 'format' && pn.format !== undefined) want = pn.format;
        if (s[f] !== want) mismatches.push({ part: target && ((f === 'start' && pn.continueFromPrevious === true) || (f === 'format' && pn.format !== undefined)) ? `section[${i}].${f}` : `section[${i}].${f} (must not change)`, want, have: s[f] });
      }
    });
  }
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null };
}

/**
 * GH #466 U1-G12: the STORED verify of an UNEQUAL `columns` request ({ widths, spaces }), judged on the saved package's `<w:cols>` of every section (section-cols-xml.cjs, document order) and its page size / margins (section-size-xml.cjs),
 * before vs after the write, by VALUE: the addressed section holds `w:num` = the column count, `w:equalWidth` 0 and EXACTLY the requested <w:col> widths and the gaps between them (the LAST column's own space is the engine's, recorded,
 * never judged); every OTHER section's columns and the section count did not move; the addressed section's page size / margins did not move (unless this same step asks for them). An EQUAL request ({ count, space }) is NOT judged here
 * (the equal path has never had a stored verdict -- no behaviour change for its callers) but the measured hazard is NAMED: an equal layout that still carries <w:col> children (a section that was unequal before) is a `warnings` entry.
 * `before` / `after` = { cols: storedSectionColumns().sections, sizes: storedSectionSizes().sections }. Pure: { status: 'VERIFIED' | 'MISMATCH' | 'NOT_MEASURED', mismatches, failureReason, warnings, stored }.
 */
function storedSectionColumnsVerify(op, before, after) {
  const c = op && op.fields && op.fields.columns;
  if (!c) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'no-columns-request', warnings: [] };
  if (!before || !after || !Array.isArray(before.cols) || !Array.isArray(after.cols)) return { status: 'NOT_MEASURED', mismatches: [], failureReason: 'stored-section-columns-unreadable', warnings: [] };
  const mismatches = []; const warnings = [];
  if (before.cols.length !== op.sectionCount) return { status: 'NOT_MEASURED', mismatches, failureReason: `stored-section-count-before-differs-from-the-request:${before.cols.length}!=${op.sectionCount}`, warnings };
  if (after.cols.length !== before.cols.length) return { status: 'MISMATCH', mismatches: [{ part: 'section-count', want: before.cols.length, have: after.cols.length }], failureReason: null, warnings };
  const tgt = after.cols[op.sectionIndex].cols;
  if (!c.widths) {
    if (tgt && tgt.children.length > 0 && tgt.equalWidth !== '0' && tgt.equalWidth !== 'false') warnings.push(`stale-w:col-children: the equal layout (num=${tgt.num}) still carries ${tgt.children.length} <w:col> children of the section's previous unequal layout (the public API cannot clear them; the word /13 clearStale Bridge does, and set_page_setup calls it there -- on /11-/12 this warning stays)`);
    return { status: 'VERIFIED', mismatches, failureReason: null, warnings, stored: null };
  }
  const n = c.widths.length;
  if (!tgt) mismatches.push({ part: `section[${op.sectionIndex}].cols`, want: 'a <w:cols> element', have: null });
  else {
    if (tgt.num !== String(n)) mismatches.push({ part: `section[${op.sectionIndex}].cols.num`, want: String(n), have: tgt.num });
    if (tgt.equalWidth !== '0' && tgt.equalWidth !== 'false') mismatches.push({ part: `section[${op.sectionIndex}].cols.equalWidth`, want: '0', have: tgt.equalWidth });
    if (tgt.children.length !== n) mismatches.push({ part: `section[${op.sectionIndex}].cols.col-count`, want: n, have: tgt.children.length });
    c.widths.forEach((w, i) => { const k = tgt.children[i]; if (!k || k.w !== String(w)) mismatches.push({ part: `section[${op.sectionIndex}].cols.col[${i}].w`, want: String(w), have: k ? k.w : null }); });
    c.spaces.forEach((g, i) => { const k = tgt.children[i]; if (!k || k.space !== String(g)) mismatches.push({ part: `section[${op.sectionIndex}].cols.col[${i}].space`, want: String(g), have: k ? k.space : null }); });
  }
  after.cols.forEach((s, i) => { if (i !== op.sectionIndex && JSON.stringify(s) !== JSON.stringify(before.cols[i])) mismatches.push({ part: `section[${i}].cols (must not change)`, want: before.cols[i].cols, have: s.cols }); });
  if (Array.isArray(before.sizes) && Array.isArray(after.sizes) && before.sizes.length === after.sizes.length) {
    after.sizes.forEach((s, i) => {
      const own = i === op.sectionIndex; if (own && (op.fields.size !== undefined || op.fields.margins !== undefined || op.fields.headerDistance !== undefined || op.fields.footerDistance !== undefined)) return;
      if (JSON.stringify(s) !== JSON.stringify(before.sizes[i])) mismatches.push({ part: `section[${i}].size/margins (must not change)`, want: before.sizes[i], have: s });
    });
  }
  const last = tgt && tgt.children.length ? tgt.children[tgt.children.length - 1].space : null;
  return { status: mismatches.length ? 'MISMATCH' : 'VERIFIED', mismatches, failureReason: null, warnings, lastColumnSpace: last, stored: { columns: { count: n, widths: c.widths.slice(), spaces: c.spaces.slice() } } };
}

// refs: none -- a page-setup value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = {
  FIELDS, MARGIN_KEYS, TYPE_VALUES, PAGE_NUMBER_FORMAT_VALUES, storedSectionTypeVerify, storedSectionDistanceVerify, storedSectionStartVerify, storedSectionSizeVerify, storedSectionColumnsVerify, storedSectionPageNumberingVerify, START_PAGE_NUMBER_MAX, SIZE_TWIPS_MIN, SIZE_TWIPS_MAX,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  sectionState, fieldMatches, otherFieldsOfSection, otherSectionsKey, bodyKey,
};
