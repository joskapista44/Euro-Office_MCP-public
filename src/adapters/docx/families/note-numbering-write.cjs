'use strict';

const { textUnits, norm, tablesContent } = require('../inventory.cjs');
const { UNRESOLVED } = require('./text.cjs');

/**
 * DOCX `note-numbering-write` family (GH #481 U2/U2b, parent #370). Writes footnote/endnote
 * numbering (numFmt/numStart/numRestart/pos) at section OR document scope, via the word /10
 * Document Server Bridge candidate (docx.notes.numbering.write/v1) -- there is no public-API path
 * (GH #412 LIVE CONFIRMED: ApiDocument/ApiSection expose ZERO footnote/endnote-numbering methods,
 * read or write, at either level). The measured write path (GH #481 U1-U1d, landed 0fbe0b13,
 * docs/evidence/gh481-u1-note-numbering-write-path-20261121/live-prod-ds7-note-numbering-write-path-measured.json):
 *
 *   SECTION scope: the section's own raw object (private_GetImpl(), falling back to
 *     .Section/.Pr/.SectPr) exposes SetFootnoteNumFormat/SetFootnoteNumStart/SetFootnoteNumRestart/
 *     SetFootnotePos (and the Endnote pair) directly -- confirmed persistent across save+reopen,
 *     per section, independently of every other section.
 *   DOCUMENT scope: the document's raw object exposes Get/SetFootnotePr and Get/SetEndnotePr -- a
 *     CAscFootnotePr wrapper with PLAIN, assignable data properties, and `SetFootnotePr(sample,
 *     true)` (second arg = apply to EVERY section) is the measured mechanism that persists: it
 *     lands as a per-section override on every section (the engine does NOT write settings.xml for
 *     this -- a NAMED property, not a hiding defect).
 *
 * GH #481 U2b (parent review finding on U2): a companion Bridge READ (docx.notes.numbering.read/v1)
 * was added because U2's own verifyPrimitive/verifyPreservation, with NO live read at all, could
 * NEVER reach LIVE_VERIFY -- and without that, the session's own persistence barrier never fires
 * (src/core/persistence/verified-writes.cjs: "an uncertain-only task is deliberately not saved"),
 * so the write would never become durable. The read populates `primary.document.sections[i].
 * noteNumbering` (per section, both kinds -- a document-scope write's effect is PROVABLE here too,
 * since it lands as a per-section override) and `primary.document.noteNumberingDocument` (the
 * direct document-level sample, read once). Either field reads the STRING
 * 'UNAVAILABLE:<reason>' instead of an object when the Bridge gate/capability/shape fails --
 * classify()/verifyPrimitive() refuse a NAMED unobservable rather than guess a match.
 *
 * Enum resolution: numFmt/numRestart are NOT hardcoded numbers on either side -- the write handler
 * resolves them from the engine's OWN live enum objects (Asc.c_oAscNumberingFormat /
 * Asc.c_oAscFootnoteRestart) by PascalCase key name; the read handler resolves the SAME objects in
 * reverse (numeric code -> key name, lowercased first letter). `pos` is a raw OOXML string on both
 * sides (measured: a plain string argument/return, not an enum code).
 */

const FIELDS = Object.freeze(['numFmt', 'numStart', 'numRestart', 'pos']);
const SCOPES = Object.freeze(['section', 'document']);
const KINDS = Object.freeze(['footnote', 'endnote']);
const NUMFMT_VALUES = Object.freeze(['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter']);
const NUMRESTART_VALUES = Object.freeze(['continuous', 'eachSect', 'eachPage']);
// ST_FtnPos / ST_EdnPos (ECMA-376) -- the two kinds do NOT share a value set (measured: a footnote
// 'beneathText' silently did not persist on an endnote target -- GH #481 U2's own named refusal,
// never the engine's silent clamp).
const POS_VALUES = Object.freeze({ footnote: Object.freeze(['pageBottom', 'beneathText']), endnote: Object.freeze(['docEnd', 'sectEnd']) });

// NEW_INTENTS capability (capabilities.cjs) -- not one of the 28 migrated intents, so it is
// deliberately NOT in field-contract.cjs's STEP_KEYS (that table's own acceptance test asserts the
// 28-intent registry 1:1); the unknown-field check is re-implemented here, the same as page-setup.cjs.
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'scope', 'sectionIndex', 'kind', ...FIELDS]);

function validatePos(kind, pos, index) {
  const allowed = POS_VALUES[kind];
  if (!allowed.includes(pos)) {
    return { ok: false, detail: `step ${index}: set_note_numbering pos "${pos}" is not valid for kind "${kind}" -- ${kind} accepts ${allowed.join(' or ')} only` };
  }
  return { ok: true };
}

function plan(step, index) {
  if (step.intent !== 'set_note_numbering') return { ok: false, detail: `step ${index}: ${step.intent} is not a note-numbering intent` };
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (set_note_numbering).${key}` };
  }
  if (!SCOPES.includes(step.scope)) return { ok: false, detail: `step ${index}: set_note_numbering requires scope: "section" or "document"` };
  if (!KINDS.includes(step.kind)) return { ok: false, detail: `step ${index}: set_note_numbering requires kind: "footnote" or "endnote"` };
  if (step.scope === 'section') {
    if (!Number.isInteger(step.sectionIndex) || step.sectionIndex < 0) {
      return { ok: false, detail: `step ${index}: set_note_numbering scope "section" requires a non-negative integer sectionIndex` };
    }
  } else if (step.sectionIndex !== undefined) {
    return { ok: false, detail: `step ${index}: set_note_numbering scope "document" does not take sectionIndex -- it applies to every section (the measured SetFootnotePr/SetEndnotePr(sample, true) mechanism)` };
  }
  const present = FIELDS.filter(f => step[f] !== undefined);
  if (present.length === 0) return { ok: false, detail: `step ${index}: set_note_numbering requires at least one of ${FIELDS.join(', ')}` };
  const fields = {};
  if (step.numFmt !== undefined) {
    if (!NUMFMT_VALUES.includes(step.numFmt)) return { ok: false, detail: `step ${index}: set_note_numbering numFmt "${step.numFmt}" is not in the measured/supported set (${NUMFMT_VALUES.join(', ')})` };
    fields.numFmt = step.numFmt;
  }
  if (step.numStart !== undefined) fields.numStart = step.numStart;
  if (step.numRestart !== undefined) {
    if (!NUMRESTART_VALUES.includes(step.numRestart)) return { ok: false, detail: `step ${index}: set_note_numbering numRestart "${step.numRestart}" is not in the measured/supported set (${NUMRESTART_VALUES.join(', ')})` };
    fields.numRestart = step.numRestart;
  }
  if (step.pos !== undefined) {
    const v = validatePos(step.kind, step.pos, index); if (!v.ok) return v;
    fields.pos = step.pos;
  }
  const selector = Object.freeze({ scope: step.scope, kind: step.kind, ...(step.scope === 'section' ? { sectionIndex: step.sectionIndex } : {}) });
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector,
      scope: step.scope, kind: step.kind, ...(step.scope === 'section' ? { sectionIndex: step.sectionIndex } : {}),
      fields: Object.freeze(fields),
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation -----------------------------------------------------------------------------
//
// GH #481 U2b: primary.document.sections[i].noteNumbering[kind] is EITHER a {numFmt,numStart,
// numRestart,pos} object (the Bridge READ succeeded) OR the string 'UNAVAILABLE:<reason>' (gate/
// capability/shape failure) -- never guessed. A document-scope write lands as a per-section
// override on every section (U1-U1d), so reading EVERY section proves a document-scope write's
// effect too; there is no need to trust the separate noteNumberingDocument sample for pass/fail,
// though it is read and carried as diagnostic evidence (the U1 evidence's own
// NOT_APPLICABLE:no-document-sourced-section finding for the direct document-level check).

const sectionsOf = primary => {
  const sections = primary && primary.document && primary.document.sections;
  return Array.isArray(sections) ? sections : null;
};

const isUnavailable = v => typeof v === 'string' && v.indexOf('UNAVAILABLE:') === 0;

/** The observed {numFmt,numStart,numRestart,pos} for one section's one kind, or null if unobservable. */
function observedOf(sec, kind) {
  const v = sec && sec.noteNumbering && sec.noteNumbering[kind];
  return v && typeof v === 'object' ? v : null;
}

/** The named reason a section's one kind is unobservable, or null if it IS observable. */
function unavailableReasonOf(sec, kind) {
  const v = sec && sec.noteNumbering && sec.noteNumbering[kind];
  return isUnavailable(v) ? v.slice('UNAVAILABLE:'.length) : null;
}

/** Every requested field, read via its OWN observed key -- never the write args. */
function fieldsMatch(observed, requested) {
  if (!observed) return false;
  return Object.keys(requested).every(k => observed[k] === requested[k]);
}

/** The raw per-kind value, object OR the 'UNAVAILABLE:<reason>' string -- for equality snapshots
 * where either shape compares fine (a steady unavailable axis reads as "unchanged", correctly). */
function rawFieldOf(sec, kind) {
  return sec && sec.noteNumbering && sec.noteNumbering[kind];
}

/**
 * The single state read, reused by classify/resolve/verifyPrimitive: for scope 'section', the ONE
 * target section's kind; for scope 'document', EVERY section's kind (all must match -- the measured
 * apply-to-every-section mechanism; one straggler section means the write has not fully applied).
 */
function noteNumberingState(primary, op) {
  const sections = sectionsOf(primary);
  if (!sections) return { ok: false, reason: 'sections-unreadable' };
  if (op.scope === 'section') {
    if (op.sectionIndex >= sections.length) return { ok: false, reason: 'section-index-out-of-range', sectionCount: sections.length };
    const sec = sections[op.sectionIndex];
    const unavailableReason = unavailableReasonOf(sec, op.kind);
    if (unavailableReason) return { ok: true, sections, done: false, unavailableReason, target: [sec] };
    const observed = observedOf(sec, op.kind);
    return { ok: true, sections, done: fieldsMatch(observed, op.fields), unavailableReason: null, target: [sec], observed: [observed] };
  }
  const unavailableSec = sections.find(sec => unavailableReasonOf(sec, op.kind) !== null);
  if (unavailableSec) return { ok: true, sections, done: false, unavailableReason: unavailableReasonOf(unavailableSec, op.kind), target: sections };
  const observed = sections.map(sec => observedOf(sec, op.kind));
  const done = observed.every(o => fieldsMatch(o, op.fields));
  return { ok: true, sections, done, unavailableReason: null, target: sections, observed };
}

// ---- classify / resolve --------------------------------------------------------------------------

/** GH #481 U2c (review-corrected pattern, the SAME order image.cjs's own classifyGroupChild()
 * uses after its own LIVE-found bug): the WRITE runtime gate is checked FIRST, before any
 * target-matching work -- a missing word /10 capability is a NAMED, pre-dispatch refusal
 * (FAIL_CLOSED, never reaching dispatchQueue, so no mutation-generation bump happens either), not
 * the DISPATCHED_OUTCOME_UNKNOWN a LIVE run would otherwise find: docx-driver.cjs's own dispatch-
 * time runtime check (the "second line") runs AFTER the executor's generation bump, so it alone
 * can never surface as a clean dispatched:false from the executor's own point of view. Reads
 * primary.internalGate.notesNumberingWriteBridge (inventory.cjs's own whitelist copy). */
const WRITE_GATE_REASON = 'gh481-notes-numbering-write-runtime-not-proven';
function writeGateOk(primary) {
  return !!primary && !!primary.internalGate && primary.internalGate.notesNumberingWriteBridge === true;
}

function classify(primary, op) {
  if (!writeGateOk(primary)) return { state: 'FAIL_CLOSED', evidence: { reason: WRITE_GATE_REASON } };
  const s = noteNumberingState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason, sectionCount: s.sectionCount } };
  if (s.unavailableReason) return { state: 'FAIL_CLOSED', evidence: { reason: `FAIL_CLOSED_UNSUPPORTED_SHAPE:note-numbering-unobservable:${s.unavailableReason}` } };
  if (s.done) {
    if (op.recovery === UNRESOLVED) return { state: 'FAIL_CLOSED', evidence: { reason: 'preservation-baseline-unavailable' } };
    return { state: 'SATISFIED', evidence: { scope: op.scope, kind: op.kind, fields: op.fields, proof: 'fresh-live-read-matches-every-requested-field' } };
  }
  return { state: 'APPLY', evidence: { scope: op.scope, kind: op.kind, fields: op.fields } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'set_note_numbering') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  if (!writeGateOk(primary)) return { ok: false, target: null, selector, ambiguity: 'GH481_NOTES_NUMBERING_WRITE_RUNTIME_NOT_PROVEN' };
  const s = noteNumberingState(primary, op);
  const up = r => r.toUpperCase().replace(/-/g, '_');
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: up(s.reason) };
  if (s.unavailableReason) return { ok: false, target: null, selector, ambiguity: `NOTE_NUMBERING_UNOBSERVABLE:${up(s.unavailableReason)}` };
  return { ok: true, target: { kind: 'note_numbering', scope: op.scope, ...(op.scope === 'section' ? { sectionIndex: op.sectionIndex } : {}), sectionKind: op.kind, fields: op.fields }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'note_numbering' && target.scope === op.scope && target.sectionKind === op.kind
    && (op.scope !== 'section' || target.sectionIndex === op.sectionIndex);
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'note-numbering-target-unresolved' };
}

// ---- lower ----------------------------------------------------------------------------------------

/**
 * One callCommand, dispatched through the word /10 Bridge WRITE (docx.notes.numbering.write/v1) --
 * there is no public-API path (header comment). `bridgeNotesNumberingWrite` is the driver's own
 * dispatch-routing key (docx-driver.cjs reads it to prepend gh481NotesNumberingWritePrelude()), the
 * SAME split image.cjs's own bridgeGroupChildImageResize already uses -- never sent to the Bridge
 * call itself.
 */
function lower(op, target) {
  const meta = Object.freeze({
    family: 'noteNumberingWrite', action: op.scope === 'section' ? 'noteNumberingSetSection' : 'noteNumberingSetDocument',
    bridgeNotesNumberingWrite: true,
    scope: op.scope, kind: op.kind, ...(op.scope === 'section' ? { sectionIndex: target.sectionIndex } : {}), fields: target.fields,
  });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/** `meta` carries TWO different things -- `family`/`action`/`bridgeNotesNumberingWrite` are the
 * DRIVER's own dispatch-routing keys, and scope/kind/sectionIndex/fields are the ACTUAL Bridge args
 * -- the SAME split groupChildResizeCommandBody (image.cjs) already makes. */
const BRIDGE_FIELDS = Object.freeze(['scope', 'kind', 'sectionIndex', 'fields']);
function commandBody(meta) {
  const fields = {};
  for (const k of BRIDGE_FIELDS) if (meta[k] !== undefined) fields[k] = meta[k];
  return `
try {
  const m = ${JSON.stringify(fields)};
  return __eoGh481NotesNumberingWrite(m);
} catch (err) { return { ok: false, stage: 'threw', mutation: 'UNKNOWN', error: String(err).slice(0, 200) }; }
`;
}

// ---- verify -------------------------------------------------------------------------------------

/** L1: the target (one section, or every section for document scope) now matches, via the Bridge
 * READ; it did not already match before (the SAME idempotent-retry shape page-setup.cjs uses). */
function verifyPrimitive(op, before, after) {
  const b = noteNumberingState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = noteNumberingState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  const ok = !b.done && a.done;
  const evidence = { scope: op.scope, kind: op.kind, fields: op.fields, afterUnavailable: a.unavailableReason, observedAfter: a.observed };
  if (ok) return { ok, evidence };
  // GH #481 U2c (a LIVE finding on a disposable rev10c-candidate test instance): a failing L1 told nobody WHY -- write-
  // tools.cjs's own failureOf() only promotes `reason`+`detail` on the DISPATCHED_OUTCOME_UNKNOWN
  // branch, and this function named neither. Named, the SAME table.cjs U12.1d convention: `reason`
  // is the single most specific cause, `detail` a compact diagnosis carrying requested vs.
  // observed values AND field PRESENCE (not just equality) in the fresh post-dispatch read, so a
  // read that silently never populated the field is distinguishable from one that populated it
  // with the wrong value.
  const presentAfter = Array.isArray(a.observed) ? a.observed.map(o => o !== null && o !== undefined) : null;
  const reason = a.unavailableReason ? 'notes-numbering-read-unavailable'
    : b.done ? 'notes-numbering-already-matched-before-write'
    : 'notes-numbering-target-mismatch';
  // GH #481 U2c (a LIVE finding on a disposable rev10c-candidate test instance: observedAfter=[null], unavailable=none -- the field read as
  // neither an object NOR a named UNAVAILABLE string, and the prior detail could not tell a
  // completely ABSENT `sec.noteNumbering` key apart from a present-but-wrong-shaped one). The raw
  // typeof of sec.noteNumbering ITSELF (not just the per-kind value) and of sec.noteNumbering[kind]
  // narrows this on the NEXT run: 'undefined' at the outer level means the whole field never
  // populated (propertyQuery's own runtime gate likely never fired); 'object' at the outer level
  // with 'undefined' at the kind level would point elsewhere (a per-kind key mismatch instead).
  const rawTypeOf = sec => ({ outer: typeof (sec && sec.noteNumbering), kind: typeof (sec && sec.noteNumbering && sec.noteNumbering[op.kind]) });
  const rawAfter = Array.isArray(a.target) ? a.target.map(rawTypeOf) : null;
  const detail = `before.done=${b.done};before.unavailable=${b.unavailableReason || 'none'};after.done=${a.done};after.unavailable=${a.unavailableReason || 'none'};requested=${JSON.stringify(op.fields)};observedAfter=${JSON.stringify(a.observed)};observedAfterPresent=${JSON.stringify(presentAfter)};rawTypeAfter=${JSON.stringify(rawAfter)}`;
  return { ok, evidence: { ...evidence, reason, detail } };
}

/** The main body as the reads see it -- same shape as page-setup.cjs's/header-footer.cjs's own
 * bodyKey, duplicated per this file's one-small-self-contained-copy-per-family convention. */
function bodyKey(primary) {
  const d = (primary && primary.document) || {};
  return JSON.stringify({ units: textUnits(primary).map(u => [u.kind, norm(u.text)]), tables: tablesContent(d.tables), footnotes: d.footnotes || null, endnotes: d.endnotes || null, bookmarks: d.bookmarks || null, images: ((primary && primary.images) || []).length, inMainBody: d.inMainBody === undefined ? null : d.inMainBody });
}

/** Every section's snapshot of BOTH kinds (for the "every OTHER section unchanged" check) --
 * UNAVAILABLE strings compare equal to themselves, so a steady unobservable axis never spuriously
 * reads as "changed". */
function allSectionsSnapshot(sections) {
  return JSON.stringify(sections.map(sec => ({ footnote: rawFieldOf(sec, 'footnote'), endnote: rawFieldOf(sec, 'endnote') })));
}

/**
 * L3, PRIMITIVE_INTEGRAL. Section scope: every OTHER section's BOTH kinds, and this section's OTHER
 * kind, unchanged, plus the body/notes content. Document scope: every section's OTHER kind (not
 * op.kind) unchanged -- the targeted kind is EXPECTED to change on every section, by definition --
 * plus the body/notes content.
 */
function verifyPreservationCore(op, before, after) {
  const bSections = sectionsOf(before && before.primary);
  const aSections = sectionsOf(after && after.primary);
  if (!bSections || !aSections) return { ok: false, evidence: { reason: !bSections ? 'before-sections-unreadable' : 'after-sections-unreadable' } };
  const otherKind = op.kind === 'footnote' ? 'endnote' : 'footnote';
  let sameOthers;
  if (op.scope === 'section') {
    const idx = op.sectionIndex;
    const bOtherSections = bSections.filter((_, i) => i !== idx);
    const aOtherSections = aSections.filter((_, i) => i !== idx);
    const sameOtherSections = allSectionsSnapshot(bOtherSections) === allSectionsSnapshot(aOtherSections);
    const sameOwnOtherKind = JSON.stringify(rawFieldOf(bSections[idx], otherKind)) === JSON.stringify(rawFieldOf(aSections[idx], otherKind));
    sameOthers = sameOtherSections && sameOwnOtherKind;
  } else {
    const bOtherKind = JSON.stringify(bSections.map(sec => rawFieldOf(sec, otherKind)));
    const aOtherKind = JSON.stringify(aSections.map(sec => rawFieldOf(sec, otherKind)));
    sameOthers = bOtherKind === aOtherKind;
  }
  const sameBody = bodyKey(before.primary) === bodyKey(after.primary);
  const ok = sameOthers && sameBody;
  const evidence = { scope: op.scope, otherFieldsUnchanged: sameOthers, bodyUnchanged: sameBody, sectionCount: aSections.length };
  if (ok) return { ok, evidence };
  // GH #481 U2c (same LIVE finding, L3 side): named on failure, same convention as
  // verifyPrimitive above.
  const reason = !sameOthers ? 'notes-numbering-other-section-changed' : 'notes-numbering-body-changed';
  const detail = `otherFieldsUnchanged=${sameOthers};bodyUnchanged=${sameBody};sectionCount=${aSections.length}`;
  return { ok, evidence: { ...evidence, reason, detail } };
}

function verifyPreservation(op, before, after) {
  return verifyPreservationCore(op, before, after);
}

/** L2: the final observation's target (one section, or every section for document scope) matches. */
function wholeTaskChecks(op, finalObservation) {
  const s = noteNumberingState(finalObservation.primary, op);
  return [{ name: `${op.id}: note-numbering (${op.scope}/${op.kind}) matches ${Object.keys(op.fields).join('+')}`, ok: s.ok && s.done, detail: s.ok ? (s.unavailableReason ? `unobservable: ${s.unavailableReason}` : null) : s.reason }];
}

// refs: none -- a note-numbering value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = {
  FIELDS, SCOPES, KINDS, NUMFMT_VALUES, NUMRESTART_VALUES, POS_VALUES,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  noteNumberingState, validatePos, observedOf, unavailableReasonOf, fieldsMatch, rawFieldOf, bodyKey,
};
