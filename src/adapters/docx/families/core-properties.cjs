'use strict';

const { bodyKey: pageSetupBodyKey } = require('./page-setup.cjs');
const { withPendingRevisionPreservation } = require('./doc-level-revision-exemption.cjs');

/**
 * DOCX `core-properties` family (GH #429, P2, parent #370) -- a NEW capability, not a
 * source-migrated intent; registered via src/adapters/docx/capabilities.cjs's NEW_INTENTS, the
 * same disjoint-list carve-out set_page_setup/define_style use.
 *
 * Shape follows families/page-setup.cjs (document-global target, no paragraph selector), minus
 * the section addressing: docProps/core.xml has exactly one copy per document, so there is no
 * ambiguity to resolve.
 *
 * MEASURED LIVE (GH #429 U1, production probe run):
 *   - `doc.GetCore()` is public and confirmed by introspection to expose Get* / Set* for all 14
 *     docProps/core.xml fields; SetTitle/SetSubject/SetKeywords each returned 'undefined', not
 *     a boolean -- success is read from a FRESH observation (classify/verifyPrimitive), never
 *     from the Set* call's own return value.
 *   - A FRESH session's `doc.GetCore()` returns the title/subject/keywords value this run's own
 *     write just set -- CORRECTLY. It does NOT reliably return lastModifiedBy/modified: a fresh
 *     session answered the FIXTURE's original metadata for those two, not this document's actual
 *     saved state (the server stamps them into the file at save/export time; the editor's own
 *     in-memory model never re-reads them on open). This family's write therefore targets
 *     title/subject/keywords only; docx-driver.cjs's own `includeCoreProperties` read ALWAYS
 *     reports lastModifiedBy/modified as the NAMED 'UNOBSERVABLE:stamped-by-server-at-save'
 *     string, never the unreliable live value, so this family never even attempts to compare them.
 *   - `created` stays null through every measured round: the engine never writes it. A `created`
 *     value is therefore never part of this family's own target/comparison -- only
 *     title/subject/keywords are FIELDS here; creator/lastModifiedBy/created/modified are read-only
 *     (families/core-properties-read, via read_core_properties), never a parameter of this write
 *     (GH #429's own acceptance: identity fields are not caller-writable through the product, even
 *     though the engine itself permits SetCreator -- a deliberate product-level narrowing, not an
 *     engine limit).
 *   - An empty string is REFUSED at plan time, named: the engine treats SetTitle('') as a legitimate
 *     write (clearing the field), but this intent does not offer a way to distinguish "clear this
 *     field" from a caller's mistake -- deletion is explicitly out of scope.
 */

const FIELDS = Object.freeze(['title', 'subject', 'keywords']);
// set_core_properties is a NEW_INTENTS capability (capabilities.cjs), not one of the 28 migrated
// intents -- it is deliberately NOT added to field-contract.cjs's STEP_KEYS (same reasoning as
// page-setup.cjs's own comment on this point); field-contract.cjs's own fail-closed-unknown-field
// protection is therefore re-implemented HERE, locally.
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', ...FIELDS]);

function validateField(name, value, index) {
  if (typeof value !== 'string') return { ok: false, detail: `step ${index}: set_core_properties.${name} must be a string` };
  if (value === '') return { ok: false, detail: `step ${index}: set_core_properties.${name} must be a non-empty string -- clearing a field is not part of this intent` };
  return { ok: true };
}

function plan(step, index) {
  if (step.intent !== 'set_core_properties') return { ok: false, detail: `step ${index}: ${step.intent} is not a core-properties intent` };
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (set_core_properties).${key}` };
  }
  const present = FIELDS.filter(f => step[f] !== undefined);
  if (present.length === 0) return { ok: false, detail: `step ${index}: set_core_properties requires at least one of ${FIELDS.join(', ')}` };
  const fields = {};
  for (const f of present) {
    const v = validateField(f, step[f], index);
    if (!v.ok) return v;
    fields[f] = step[f];
  }
  const selector = Object.freeze({ documentCoreProperties: true });
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector,
      fields: Object.freeze(fields),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation ----------------------------------------------------------------------------

const isUnobservable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;

/** Which of the requested fields already match the live-read value. */
function fieldMatches(core, field, want) {
  return !!core && core[field] === want;
}

/** Which requested fields currently read as UNOBSERVABLE (missing/throwing getter), never a guessed match. */
function unobservableFields(core, fields) {
  return fields.filter(f => isUnobservable(core && core[f]));
}

function coreState(primary, op) {
  const d = primary && primary.document;
  const core = d ? d.core : undefined;
  if (core === null || core === undefined) return { ok: false, reason: 'core-unreadable' };
  if (isUnobservable(core)) return { ok: false, reason: `core-unreadable:${core.slice('UNOBSERVABLE:'.length)}` };
  if (typeof core !== 'object') return { ok: false, reason: 'core-malformed' };
  const fields = Object.keys(op.fields);
  const matches = fields.map(f => fieldMatches(core, f, op.fields[f]));
  const done = matches.length > 0 && matches.every(Boolean);
  const unobservable = unobservableFields(core, fields);
  return { ok: true, core, fields, matches, done, unobservable };
}

// ---- classify / resolve -------------------------------------------------------------------------

function classify(primary, op) {
  const s = coreState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason } };
  if (s.done) return { state: 'SATISFIED', evidence: { fields: op.fields, proof: 'fresh-live-core-matches-every-requested-field' } };
  if (s.unobservable.length) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:core-properties-field-unobservable:${s.unobservable.join(',')}` } };
  return { state: 'APPLY', evidence: { fields: op.fields } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'set_core_properties') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = coreState(primary, op);
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: s.reason.toUpperCase().replace(/-/g, '_').replace(/:/g, '_') };
  if (!s.done && s.unobservable.length) return { ok: false, target: null, selector, ambiguity: `CORE_PROPERTIES_FIELD_UNOBSERVABLE:${s.unobservable.join(',').toUpperCase()}` };
  return { ok: true, target: { kind: 'document_core_properties', fields: op.fields }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'document_core_properties';
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'core-properties-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'coreProperties', action: 'setCoreProperties', fields: target.fields });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * One callCommand, public API only. `doc.GetCore()` then SetTitle/SetSubject/SetKeywords, each
 * ignored for its own return value (U1's own LIVE finding: all three return 'undefined', not a
 * boolean -- success is read back by a FRESH observation, never from this call).
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const core = typeof doc.GetCore === 'function' ? doc.GetCore() : null;
  if (!core) return;
  if (m.fields.title !== undefined && typeof core.SetTitle === 'function') core.SetTitle(m.fields.title);
  if (m.fields.subject !== undefined && typeof core.SetSubject === 'function') core.SetSubject(m.fields.subject);
  if (m.fields.keywords !== undefined && typeof core.SetKeywords === 'function') core.SetKeywords(m.fields.keywords);
} catch (_) {}
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: every requested field now matches, via a fresh live read. */
function verifyPrimitive(op, before, after) {
  const b = coreState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = coreState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const ok = !b.done && a.done;
  return { ok, evidence: { fields: op.fields, coreReadAfter: a.core } };
}

/**
 * L3, PRIMITIVE_INTEGRAL (the same owner placement rule set_page_setup/define_style use for a
 * document/section-global, no-selector intent): preserved -- every OTHER core field this step did
 * not request (creator, and any of title/subject/keywords not in `op.fields`), and the document
 * body (reusing page-setup.cjs's own `bodyKey`, which this intent never touches).
 */
function verifyPreservationCore(op, before, after) {
  const b = coreState(before && before.primary, op);
  const a = coreState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const requested = new Set(Object.keys(op.fields));
  const CORE_AXES = Object.freeze(['title', 'subject', 'keywords', 'creator']);
  const changedOtherFields = CORE_AXES.filter(f => !requested.has(f)).filter(f => b.core[f] !== a.core[f]);
  const sameBody = pageSetupBodyKey(before.primary) === pageSetupBodyKey(after.primary);
  const ok = changedOtherFields.length === 0 && sameBody;
  return { ok, evidence: { changedOtherFields, bodyUnchanged: sameBody } };
}

function verifyPreservation(op, before, after) {
  return withPendingRevisionPreservation(verifyPreservationCore(op, before, after), before, after);
}

/** L2: the final core read holds exactly the requested fields. */
function wholeTaskChecks(op, finalObservation) {
  const s = coreState(finalObservation.primary, op);
  return [{ name: `${op.id}: core properties match ${Object.keys(op.fields).join('+')}`, ok: s.ok && s.done }];
}

// refs: none -- a core-property value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = {
  FIELDS,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  coreState, fieldMatches,
};
