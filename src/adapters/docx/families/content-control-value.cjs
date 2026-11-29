'use strict';

const { norm, textUnits, tablesContent } = require('../inventory.cjs');
const { isExemptAnchored, withPendingRevisionPreservation, pendingRevisionTargetGate, textHostBlocks } = require('./doc-level-revision-exemption.cjs');

/**
 * DOCX `content-control-value` family (GH #421, parent #370) -- a NEW
 * capability, not a source-migrated intent; registered via src/adapters/docx/capabilities.cjs's
 * NEW_INTENTS, the same disjoint-list carve-out set_page_setup/define_style/set_core_properties
 * use.
 *
 * Shape follows families/core-properties.cjs (a document-global, no-text-selector intent) for
 * the classify/verify contract, but the TARGET is a specific content control named by its own
 * tag (`selector.tag`, the same identity read_content_controls already reports and GH #420's
 * own rewrite family already targets controls by), never a paragraph text unit.
 *
 * MEASURED LIVE (GH #421 round 1, production probe run, docx-gh421-content-control-values-write-
 * probe.live.cjs):
 *   - checkbox: `SetCheckBoxChecked(bool)` EXISTS and WORKS -- `IsCheckBoxChecked()` read
 *     immediately after each call confirmed true->true and false->false, per-call causality.
 *   - date: `SetDate(Date object OR ISO string)` EXISTS and WORKS -- `GetDate()` read
 *     immediately after confirmed the new date.
 *   - dropdown: round 1 found NO candidate (on the dropdown-list sub-object's own items, nor on
 *     the control itself) moved `GetListPr().LastValue`, and `LastValue`'s own selection
 *     semantics were unconfirmed either way. Round 2's follow-up probe (same harness file)
 *     confirmed the WORKING fallback: `ClearContent()`+`AddText()` on the control's own non-
 *     empty run (the "J2 primitive") replaces the VISIBLE text, keeping `w:dropDownList` intact,
 *     confirmed surviving save+reopen via the stored file. `value` accepts EITHER the item's own
 *     Value or its DisplayText (resolveDropdownItem below) -- exactly one match required, never
 *     a guessed pick among several; the live commandBody() re-resolves against the control's OWN
 *     item list, never trusting classify()'s snapshot. READ symmetry: the content-controls
 *     driver (docx-content-controls-read.cjs) reports `dropdownSelectedValue` as the item whose
 *     DisplayText exactly equals the control's own visible text, never `LastValue`.
 *   - lock: `sdtContentLocked`/`contentLocked` disqualify a write the SAME way GH #420's own
 *     control-preserving rewrite already treats them (content immutable); `sdtLocked`
 *     (structural/delete-protection only) does not -- the SAME distinction this card's read
 *     side and rewrite family already apply.
 *
 * GH #421 v4 (a live finding, two fixes on top of round 2/U2-r3):
 *   - verifyPreservation had REGRESSED from a whole-bodyKey comparison (page-setup.cjs's own
 *     tables/footnotes/endnotes/bookmarks/images/inMainBody, reused by every other document-
 *     global intent) down to comparing ONLY blocks[].text -- a table cell / footnote / bookmark
 *     disturbed by an unrelated bug would have read PASS. Restored: every non-text body
 *     component compared byte-identical; only the targeted control's own host TEXT UNIT (by
 *     position, found via its `.paragraph`) is masked out of the text-unit comparison, never
 *     the whole axis. Missing `blocks` on either side, or an ambiguous/not-found host (a twin
 *     paragraph, or a control inside a table cell -- `textUnits()` never sees cell content) now
 *     fails CLOSED with a named reason (`body-not-observed` / `host-block-ambiguous` /
 *     `host-block-not-found`), never a vacuous pass. The table-cell case is a known, NAMED gap:
 *     a cell-content control's write is provably correct at L1, but L3 cannot currently
 *     distinguish "nothing else in the cell moved" -- it reports UNKNOWN, the safe direction,
 *     until table-cell masking is built.
 *   - dropdown write only rewrote the FIRST non-empty run; a control split across multiple runs
 *     (e.g. "Al"+"pha") kept its other runs' text, producing a visibly duplicated string, and a
 *     rollback that only restored the WHOLE former string into run[0] made it worse. Fixed:
 *     every non-empty run participates -- the first gets the new DisplayText, every other is
 *     cleared; rollback restores EACH run's own captured text, never the concatenated string
 *     into one run.
 *
 * GH #421 v5 (a live finding, two fixes on top of v4):
 *   - a real document commonly has TWO (or more) text units sharing the EXACT same before-text
 *     (two dropdowns both showing "Igen", say) -- v4's own `host-block-ambiguous` refusal was
 *     always safe but reported a correct write as UNKNOWN every time this ordinary shape
 *     occurred. Resolved: among the twins, the control's OWN fresh after-text (ground truth,
 *     read from its `.paragraph` field, never guessed from `op.value`) must equal exactly ONE
 *     twin's after-text, with every other twin staying byte-identical to its own before-text.
 *     Anything else (0 or 2+ matches, or a non-winning twin that also moved) stays
 *     `host-block-ambiguous` -- the same safe default, now only as wide as it needs to be.
 *   - the table-cell gap v4 left open is now PARTIALLY closed: `cellOfDriver` (inventory.cjs)
 *     already reports a cell's own `.text` with full fidelity, so a control living in a
 *     TOP-LEVEL table cell is masked the same way a paragraph's host text unit is -- the cell's
 *     own `.text`/`.paragraphs`/`.paraFormats`/`.inline` masked, every OTHER cell (and every
 *     text unit) compared byte-identical. A control nested two tables deep (a cell's own
 *     `.nestedTables`) is NOT covered by this masking and still falls through to
 *     `host-block-not-found` -- a narrower, but still real and documented, remaining gap.
 *
 * GH #421 U3 (richText): a FOURTH type, `value: string` -- the control's own free-text content,
 * never resolved against an item list (richText has none; `value` IS the target text, unlike
 * dropdown's DisplayText/Value either-shape). Write primitive: the SAME measured J2 mechanism
 * (`ClearContent`+`AddText` on the control's own non-empty runs -- the first gets the new text,
 * every other is cleared; a throw or a verify mismatch rolls back EACH run's own captured text)
 * dropdown already uses, with no item-list step. classify()/verifyPrimitive/verifyPreservation/
 * wholeTaskChecks need no type-specific branch beyond `typeShapeOk`/`alreadyMatches` below --
 * they already read the control generically through `controlState`. `content.text` (the SAME
 * field the read side already reports for a richText control) is the comparison basis, matched
 * with `norm()` (free text, not a typed scalar like checkbox/date) -- the same convention GH
 * #420's own control-text matching already uses.
 */

const SUPPORTED_TYPES = Object.freeze(['checkbox', 'date', 'dropdown', 'richText']);
// content-control-value is a NEW_INTENTS capability (capabilities.cjs), not one of the 28
// migrated intents -- it is deliberately NOT added to field-contract.cjs's STEP_KEYS (the SAME
// reasoning core-properties.cjs/page-setup.cjs already state for their own intents);
// field-contract.cjs's own fail-closed-unknown-field protection is re-implemented HERE, locally.
const STEP_KEYS = Object.freeze(['intent', 'id', 'dependsOn', 'selector', 'value']);

function plan(step, index) {
  if (step.intent !== 'set_content_control_value') return { ok: false, detail: `step ${index}: ${step.intent} is not a content-control-value intent` };
  for (const key of Object.keys(step)) {
    if (!STEP_KEYS.includes(key)) return { ok: false, detail: `field-unsupported: step ${index} (set_content_control_value).${key}` };
  }
  if (!step.selector || typeof step.selector !== 'object' || typeof step.selector.tag !== 'string' || step.selector.tag === '') {
    return { ok: false, detail: `step ${index}: set_content_control_value requires selector.tag (a non-empty string)` };
  }
  if (step.value === undefined) return { ok: false, detail: `step ${index}: set_content_control_value requires value` };
  const value = step.value;
  if (typeof value !== 'boolean' && (typeof value !== 'string' || value === '')) {
    return { ok: false, detail: `step ${index}: set_content_control_value.value must be a boolean or a non-empty string` };
  }
  // GH #421 round 2 (+ U3, richText): a string value is now a date (YYYY-MM-DD), a dropdown
  // selection (the item's own Value or DisplayText), OR a richText control's own free-text
  // content -- plan() cannot tell which without the live control's own type, so all three shapes
  // pass here; classify()/commandBody() decide, against the control actually named by
  // selector.tag, never guessed from the value's own shape.
  const selector = Object.freeze({ tag: step.selector.tag });
  return {
    ok: true,
    operation: {
      id: step.id || `s${index}`, intent: step.intent, selector,
      tag: step.selector.tag, value,
      preservationMode: 'PRIMITIVE_INTEGRAL',
      ...(Array.isArray(step.dependsOn) ? { dependsOn: step.dependsOn } : {}),
    },
  };
}

// ---- the observation ----------------------------------------------------------------------------

const isUnobservable = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;

function controlState(primary, op) {
  const d = primary && primary.document;
  const controls = d ? d.contentControls : undefined;
  if (controls === undefined) return { ok: false, reason: 'content-controls-unread' };
  if (isUnobservable(controls)) return { ok: false, reason: `content-controls-unreadable:${controls.slice('UNOBSERVABLE:'.length)}` };
  if (!Array.isArray(controls)) return { ok: false, reason: 'content-controls-malformed' };
  const matches = controls.filter(c => c && c.tag === op.tag);
  if (matches.length === 0) return { ok: false, reason: 'content-control-tag-not-found' };
  if (matches.length > 1) return { ok: false, reason: 'content-control-tag-ambiguous' };
  return { ok: true, control: matches[0], controls };
}

/** Does the control's OWN type accept `value`'s shape? checkbox needs boolean; date needs the
 * plan()-validated YYYY-MM-DD string; dropdown needs any non-empty string (which item it names
 * is resolved separately, by resolveDropdownItem -- a shape match here says nothing about
 * whether the value names a real item); richText needs any non-empty string too, but names no
 * item -- `value` IS the target text. Any other control type never matches here -- there is
 * no shape that would make it eligible this round. */
function typeShapeOk(control, value) {
  if (control.type === 'checkbox') return typeof value === 'boolean';
  if (control.type === 'date') return typeof value === 'string';
  if (control.type === 'dropdown' || control.type === 'richText') return typeof value === 'string' && value !== '';
  return false;
}

/**
 * GH #421 round 2: resolves `value` (the caller's Value OR DisplayText -- the SAME either-shape
 * the read side's own `dropdownSelectedValue` fallback uses) against the control's own measured
 * item list. Exactly one match required -- 0 or 2+ refuse named, never a guessed pick among
 * several. Returns the item's own canonical selected-value shape (Value when non-empty, else
 * DisplayText) so classify()'s own alreadyMatches() compares against `dropdownSelectedValue`
 * using the SAME fallback rule the driver read already applied, not a re-derived one.
 */
function resolveDropdownItem(control, value) {
  if (!Array.isArray(control.dropdownItems)) return { ok: false, reason: 'dropdown-items-unread' };
  const matches = control.dropdownItems.filter(it => it && (it.value === value || it.displayText === value));
  if (matches.length !== 1) return { ok: false, reason: matches.length === 0 ? 'dropdown-value-not-found' : 'dropdown-value-ambiguous' };
  const item = matches[0];
  const canonical = item.value !== null && item.value !== '' ? item.value : item.displayText;
  return { ok: true, item, canonical };
}

/** Is the control's CURRENT value already exactly `value`? `resolvedDropdown` is classify()'s
 * own resolveDropdownItem() result, passed in rather than re-derived -- dropdown is the only
 * type where "does value match" needs the item list, not just the control's own typed field.
 * richText compares its own free-text `.text` field (the SAME field the read side already
 * reports), normalized -- never the typed-scalar exact-equality checkbox/date use, and never an
 * UNOBSERVABLE: string treated as a match. */
function alreadyMatches(control, value, resolvedDropdown) {
  if (control.type === 'checkbox') return control.checkboxChecked === value;
  if (control.type === 'date') return typeof control.dateIso === 'string' && control.dateIso.slice(0, 10) === value;
  if (control.type === 'dropdown') return !!(resolvedDropdown && resolvedDropdown.ok) && control.dropdownSelectedValue === resolvedDropdown.canonical;
  if (control.type === 'richText') return typeof control.text === 'string' && !isUnobservable(control.text) && norm(control.text) === norm(value);
  return false;
}

// ---- classify / resolve -------------------------------------------------------------------------

/**
 * GH #479 U10.9: a value write on a content control is refused BEFORE dispatch, named, when a pending change sits in the control's host block (or any change cannot
 * be located) -- see pendingRevisionTargetGate. The host is every top-level block whose text is the control's host paragraph (a paragraph, a list item or a table cell).
 * Only an APPLY decision is subject to it (a SATISFIED retry writes nothing). The adapter-level gate already refuses a track-mode-on document and an unreadable
 * revision state; this family has no document-wide gate of its own to open.
 */
function classify(primary, op) {
  const result = classifyCore(primary, op);
  if (result.state !== 'APPLY') return result;
  const s = controlState(primary, op);
  const hosts = s.ok ? textHostBlocks(primary, s.control.paragraph) : [];
  return pendingRevisionTargetGate(primary, op, hosts) || result;
}

function classifyCore(primary, op) {
  const s = controlState(primary, op);
  if (!s.ok) return { state: 'FAIL_CLOSED', evidence: { reason: s.reason } };
  const { control } = s;
  if (control.lock === 'sdtContentLocked' || control.lock === 'contentLocked') {
    return { state: 'FAIL_CLOSED', evidence: { reason: 'content-control-value-content-locked' } };
  }
  if (!SUPPORTED_TYPES.includes(control.type)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `content-control-value-type-unsupported:${control.type}` } };
  }
  if (!typeShapeOk(control, op.value)) {
    return { state: 'FAIL_CLOSED', evidence: { reason: `content-control-value-shape-mismatch:${control.type}` } };
  }
  let resolvedDropdown = null;
  if (control.type === 'dropdown') {
    resolvedDropdown = resolveDropdownItem(control, op.value);
    if (!resolvedDropdown.ok) return { state: 'FAIL_CLOSED', evidence: { reason: `content-control-value-${resolvedDropdown.reason}` } };
  }
  if (alreadyMatches(control, op.value, resolvedDropdown)) {
    return { state: 'SATISFIED', evidence: { tag: op.tag, value: op.value, proof: 'fresh-live-value-matches' } };
  }
  return { state: 'APPLY', evidence: { tag: op.tag, value: op.value, controlType: control.type } };
}

function resolve(primary, selector, ctx = {}) {
  const op = ctx.operation;
  if (!op || op.intent !== 'set_content_control_value') return { ok: false, target: null, selector, ambiguity: 'INVALID_SELECTOR' };
  const s = controlState(primary, op);
  if (!s.ok) return { ok: false, target: null, selector, ambiguity: s.reason.toUpperCase().replace(/-/g, '_').replace(/:/g, '_') };
  return { ok: true, target: { kind: 'content_control_value', tag: op.tag, controlType: s.control.type, value: op.value }, selector, ambiguity: null };
}

function preDispatchCheck(op, target) {
  const same = target && target.kind === 'content_control_value' && target.tag === op.tag;
  return same ? { ok: true } : { ok: false, dispatched: false, detail: 'content-control-value-target-unresolved' };
}

// ---- lower --------------------------------------------------------------------------------------

function lower(op, target) {
  const meta = Object.freeze({ family: 'contentControlValue', action: 'setContentControlValue', tag: target.tag, controlType: target.controlType, value: target.value });
  return { kind: 'callCommand', body: commandBody(meta), meta };
}

/**
 * GH #421 round 1 (the round's own live finding): the SET-side primitives, per type -- never a
 * destructive run-level rewrite, since each has a measured, dedicated setter. Re-verified live,
 * per call, before trusting it: checkbox/date setters return no useful value (unmeasured this
 * round; treated the SAME conservative way core-properties.cjs's SetTitle/SetSubject/SetKeywords
 * already are -- success is read back, never trusted from the call's own return), so a mismatch
 * after the call rolls back to the BEFORE value and re-reads to PROVE the rollback worked, never
 * assumed (the SAME discipline GH #420's own control-run primitive uses).
 */
function commandBody(meta) {
  return `
try {
  const m = ${JSON.stringify(meta)};
  const doc = Api.GetDocument();
  const controls = typeof doc.GetAllContentControls === 'function' ? (doc.GetAllContentControls() || []) : [];
  const matches = controls.filter(c => { try { return typeof c.GetTag === 'function' && c.GetTag() === m.tag; } catch (_e) { return false; } });
  if (matches.length !== 1) return 'content-control-value-live-tag-not-unique';
  const control = matches[0];
  let lock = null;
  try { lock = typeof control.GetLock === 'function' ? control.GetLock() : null; } catch (_e) { lock = 'unreadable'; }
  if (lock === 'sdtContentLocked' || lock === 'contentLocked') return 'content-control-value-live-content-locked';
  if (m.controlType === 'checkbox') {
    if (typeof control.IsCheckBoxChecked !== 'function' || typeof control.SetCheckBoxChecked !== 'function') return 'content-control-value-live-checkbox-no-setter';
    let checkedBefore;
    try { checkedBefore = control.IsCheckBoxChecked(); } catch (_e) { return 'content-control-value-live-checkbox-unreadable'; }
    if (typeof checkedBefore !== 'boolean') return 'content-control-value-live-checkbox-unreadable';
    try { control.SetCheckBoxChecked(m.value); } catch (_e) { return 'content-control-value-live-checkbox-set-threw'; }
    let checkedAfter;
    try { checkedAfter = control.IsCheckBoxChecked(); } catch (_e) { checkedAfter = 'threw'; }
    if (checkedAfter !== m.value) {
      try { control.SetCheckBoxChecked(checkedBefore); } catch (_e) { /* the re-read below is the actual proof */ }
      let restored;
      try { restored = control.IsCheckBoxChecked(); } catch (_e) { restored = 'threw'; }
      return restored === checkedBefore ? 'content-control-value-live-checkbox-verify-failed-rolled-back' : 'content-control-value-rollback-failed';
    }
    return 'ok';
  }
  if (m.controlType === 'date') {
    if (typeof control.GetDate !== 'function' || typeof control.SetDate !== 'function') return 'content-control-value-live-date-no-setter';
    let dateBefore = null;
    try { const d0 = control.GetDate(); dateBefore = d0 && typeof d0.toISOString === 'function' ? d0.toISOString() : null; } catch (_e) { dateBefore = null; }
    let newDate;
    try { newDate = new Date(m.value + 'T00:00:00.000Z'); if (isNaN(newDate.getTime())) return 'content-control-value-live-date-invalid-value'; } catch (_e) { return 'content-control-value-live-date-invalid-value'; }
    try { control.SetDate(newDate); } catch (_e) { return 'content-control-value-live-date-set-threw'; }
    let dateAfter = null;
    try { const d1 = control.GetDate(); dateAfter = d1 && typeof d1.toISOString === 'function' ? d1.toISOString() : null; } catch (_e) { dateAfter = null; }
    if (typeof dateAfter !== 'string' || dateAfter.slice(0, 10) !== m.value) {
      if (dateBefore) { try { control.SetDate(new Date(dateBefore)); } catch (_e) { /* the re-read below is the actual proof */ } }
      let restored = null;
      try { const dr = control.GetDate(); restored = dr && typeof dr.toISOString === 'function' ? dr.toISOString() : null; } catch (_e) { restored = null; }
      return (dateBefore && restored === dateBefore) ? 'content-control-value-live-date-verify-failed-rolled-back' : 'content-control-value-rollback-failed';
    }
    return 'ok';
  }
  if (m.controlType === 'dropdown') {
    // GH #421 round 2: re-resolved LIVE against the control's own item list, never trusted from
    // the snapshot classify() already narrowed on -- the SAME "snapshot is conservative, the
    // live command body is the authority right before mutation" discipline GH #420's own
    // control-preserving rewrite already uses (preservableControlRowFor vs. its own live
    // re-check). 0 or 2+ matches refuse named, never a guessed pick among several.
    if (typeof control.GetDropdownList !== 'function') return 'content-control-value-live-dropdown-no-list';
    let listPr = null;
    try { const dl = control.GetDropdownList(); listPr = dl && typeof dl.GetListPr === 'function' ? dl.GetListPr() : null; } catch (_e) { listPr = null; }
    const items = listPr && Array.isArray(listPr.ListItems) ? listPr.ListItems : null;
    if (!items) return 'content-control-value-live-dropdown-items-unread';
    const itemMatches = items.filter(it => it && (it.Value === m.value || it.DisplayText === m.value));
    if (itemMatches.length === 0) return 'content-control-value-live-dropdown-value-not-found';
    if (itemMatches.length > 1) return 'content-control-value-live-dropdown-value-ambiguous';
    const targetDisplay = itemMatches[0].DisplayText;
    // the J2 primitive (GH #421 round 1/2's own measured, working fallback: ClearContent+AddText
    // on the control's own non-empty run) -- the SAME mechanism, same run-selection, as the
    // harness probe that confirmed it; keeps w:dropDownList intact, only the runs' text changes.
    const readVisible = () => {
      try { const r = control.GetRange(); return r ? String(r.GetText({ Numbering: false }) || '') : null; } catch (_e) { return null; }
    };
    const before = readVisible();
    const runs = [];
    if (typeof control.GetElementsCount === 'function' && typeof control.GetElement === 'function') {
      for (let i = 0; i < control.GetElementsCount(); i += 1) {
        const el = control.GetElement(i);
        if (el && typeof el.GetClassType === 'function' && el.GetClassType() === 'run' && typeof el.GetText === 'function') {
          let t = '';
          try { t = String(el.GetText({ Numbering: false }) || ''); } catch (_e) { t = ''; }
          if (t !== '') runs.push({ el, text: t });
        }
      }
    }
    if (runs.length === 0) return 'content-control-value-live-dropdown-no-run';
    // GH #421 v4: a MULTI-RUN control only had its FIRST non-empty run rewritten -- every OTHER
    // non-empty run kept its old text, producing a visibly duplicated string. Every non-empty
    // run now participates: the first gets the new DisplayText, every other is cleared; a
    // rollback (on a throw mid-sequence, or a verified mismatch) restores EACH run's own
    // captured text, never the whole former string into one run.
    let setThrew = false;
    try {
      runs[0].el.ClearContent();
      runs[0].el.AddText(targetDisplay);
      for (let i = 1; i < runs.length; i += 1) runs[i].el.ClearContent();
    } catch (_e) { setThrew = true; }
    const after = readVisible();
    if (setThrew || after !== targetDisplay) {
      let restoreThrew = false;
      try {
        for (const r of runs) { r.el.ClearContent(); r.el.AddText(r.text); }
      } catch (_e) { restoreThrew = true; }
      const restored = readVisible();
      return (!restoreThrew && before !== null && restored === before) ? 'content-control-value-live-dropdown-verify-failed-rolled-back' : 'content-control-value-rollback-failed';
    }
    return 'ok';
  }
  if (m.controlType === 'richText') {
    // GH #421 U3: the SAME J2 primitive (ClearContent+AddText on the control's own non-empty
    // runs) the dropdown branch above uses -- richText has no item list to resolve against,
    // m.value IS the target text, written directly.
    const readVisible = () => {
      try { const r = control.GetRange(); return r ? String(r.GetText({ Numbering: false }) || '') : null; } catch (_e) { return null; }
    };
    const before = readVisible();
    const runs = [];
    if (typeof control.GetElementsCount === 'function' && typeof control.GetElement === 'function') {
      for (let i = 0; i < control.GetElementsCount(); i += 1) {
        const el = control.GetElement(i);
        if (el && typeof el.GetClassType === 'function' && el.GetClassType() === 'run' && typeof el.GetText === 'function') {
          let t = '';
          try { t = String(el.GetText({ Numbering: false }) || ''); } catch (_e) { t = ''; }
          if (t !== '') runs.push({ el, text: t });
        }
      }
    }
    if (runs.length === 0) return 'content-control-value-live-richtext-no-run';
    let setThrew = false;
    try {
      runs[0].el.ClearContent();
      runs[0].el.AddText(m.value);
      for (let i = 1; i < runs.length; i += 1) runs[i].el.ClearContent();
    } catch (_e) { setThrew = true; }
    const after = readVisible();
    if (setThrew || after !== m.value) {
      let restoreThrew = false;
      try {
        for (const r of runs) { r.el.ClearContent(); r.el.AddText(r.text); }
      } catch (_e) { restoreThrew = true; }
      const restored = readVisible();
      return (!restoreThrew && before !== null && restored === before) ? 'content-control-value-live-richtext-verify-failed-rolled-back' : 'content-control-value-rollback-failed';
    }
    return 'ok';
  }
  return 'content-control-value-live-type-unsupported';
} catch (_) { return 'content-control-value-live-exception'; }
`;
}

/** Fires strictly before any mutating Set* call on this intent's own command body. Excludes the
 * SAME classes text.cjs's own REWRITE_NO_WRITE_REASONS already excludes: the Set* call itself
 * (its own failure does not prove nothing landed) and every "...-rolled-back"/"...-rollback-
 * failed" reason (a write was attempted before those fire). 'content-control-value-live-
 * exception' is a blanket catch around the WHOLE body, so it can fire either before or after a
 * mutating call -- never treated as no-write, the SAME conservative default used wherever this
 * ambiguity exists elsewhere in this card. */
const CONTENT_CONTROL_VALUE_NO_WRITE_REASONS = Object.freeze([
  'content-control-value-live-tag-not-unique',
  'content-control-value-live-content-locked',
  'content-control-value-live-checkbox-no-setter',
  'content-control-value-live-checkbox-unreadable',
  'content-control-value-live-date-no-setter',
  'content-control-value-live-date-invalid-value',
  'content-control-value-live-dropdown-no-list',
  'content-control-value-live-dropdown-items-unread',
  'content-control-value-live-dropdown-value-not-found',
  'content-control-value-live-dropdown-value-ambiguous',
  'content-control-value-live-dropdown-no-run',
  'content-control-value-live-richtext-no-run',
  'content-control-value-live-type-unsupported',
]);

// ---- verify -------------------------------------------------------------------------------------

/** The control's own CURRENT value, comparable across before/after -- the SAME per-type field
 * `alreadyMatches` reads, never a re-derived shape. Used only to detect whether the control moved
 * AT ALL (core, mutationCertainty), never to decide whether a write is correct -- that remains
 * `alreadyMatches`'s own job. */
function comparableValueOf(control) {
  if (control.type === 'checkbox') return control.checkboxChecked;
  if (control.type === 'date') return control.dateIso;
  if (control.type === 'dropdown') return control.dropdownSelectedValue;
  if (control.type === 'richText') return control.text;
  return undefined;
}

/** L1: the targeted control's value now matches, via a fresh live read. */
function verifyPrimitive(op, before, after) {
  const b = controlState(before && before.primary, op);
  if (!b.ok) return { ok: false, evidence: { reason: `before-${b.reason}` } };
  const a = controlState(after && after.primary, op);
  if (!a.ok) return { ok: false, evidence: { reason: `after-${a.reason}` } };
  // dropdown's own canonical-value resolution is read-side data (the control's own item list),
  // never state that would change ACROSS the write itself -- resolved once, fresh, per side.
  const bDrop = b.control.type === 'dropdown' ? resolveDropdownItem(b.control, op.value) : null;
  const aDrop = a.control.type === 'dropdown' ? resolveDropdownItem(a.control, op.value) : null;
  const wasAlready = alreadyMatches(b.control, op.value, bDrop);
  const nowMatches = alreadyMatches(a.control, op.value, aDrop);
  // core (mutationCertainty, an owner-authorized core decision): `unchanged` -- the control's own
  // comparable value, read fresh in AFTER, equals what it was BEFORE. Generic, family-agnostic,
  // never derived from `ok` alone (a FAIL can also mean the write landed on the WRONG value, which
  // is not "unchanged").
  const unchanged = comparableValueOf(a.control) === comparableValueOf(b.control);
  return { ok: !wasAlready && nowMatches, evidence: { tag: op.tag, controlType: a.control.type, value: op.value, afterControl: a.control, unchanged } };
}

/** The document's text units with `.blocks` required; `null` (never an empty array) when the
 * primary carries no `blocks` at all -- the caller fails CLOSED on that, never vacuously true. */
function textUnitsOf(primary) {
  return Array.isArray(primary && primary.blocks) ? textUnits(primary) : null;
}

/**
 * The ONE text unit that is this control's host. Named, not vacuous: a control that lives inside
 * a table cell is never found here (`textUnits()` only sees top-level paragraph/heading/list
 * units, never cell content) -- that is reported as `host-block-not-found`, the same as any
 * other miss, not specially carved out.
 *
 * GH #421 v5 (a live finding): a real document commonly has TWO (or more) units sharing the
 * EXACT same before-text -- two dropdowns both showing "Igen", two unchecked checkboxes' own
 * host paragraphs, etc. Picking the first such "twin" would mask the WRONG one; refusing
 * unconditionally (v4's own behaviour) is always safe but reports a correct write as UNKNOWN
 * every time this ordinary shape occurs. Resolved here instead: among the twins, the control's
 * OWN fresh after-text (`afterHostText` -- read directly from `a.control.paragraph`, ground
 * truth, never guessed from `op.value`) must equal EXACTLY ONE twin's after-text, and every
 * OTHER twin must stay byte-identical to its own before-text. Anything else (0 or 2+ matches,
 * or a non-winning twin that also moved) stays `host-block-ambiguous` -- the SAME safe default,
 * now only as wide as it needs to be.
 */
function findHostUnit(beforeUnits, afterUnits, hostText, afterHostText) {
  if (typeof hostText !== 'string') return { ok: false, reason: 'host-block-not-found' };
  const idxs = [];
  beforeUnits.forEach((u, i) => { if (norm(u.text) === norm(hostText)) idxs.push(i); });
  if (idxs.length === 0) return { ok: false, reason: 'host-block-not-found' };
  if (idxs.length === 1) return { ok: true, index: idxs[0] };
  if (typeof afterHostText !== 'string' || !Array.isArray(afterUnits) || afterUnits.length !== beforeUnits.length) {
    return { ok: false, reason: 'host-block-ambiguous' };
  }
  const matches = idxs.filter(i => norm(afterUnits[i].text) === norm(afterHostText));
  if (matches.length !== 1) return { ok: false, reason: 'host-block-ambiguous' };
  const winner = matches[0];
  const othersUnchanged = idxs.every(i => i === winner || norm(afterUnits[i].text) === norm(beforeUnits[i].text));
  if (!othersUnchanged) return { ok: false, reason: 'host-block-ambiguous' };
  return { ok: true, index: winner };
}

/**
 * GH #421 v5 (a live finding): every TOP-LEVEL table cell's own text, with its own
 * [tableIdx, rowIdx, cellIdx] path -- `cellOfDriver` (inventory.cjs) already reports a cell's
 * `.text` with full fidelity, so a control living in a table cell CAN be masked the same way a
 * paragraph is, closing part of the module header's own documented gap. Nested tables (a cell's
 * own `.nestedTables`) are deliberately OUT of scope here, narrower than before: a control nested
 * two tables deep still falls through to `host-block-not-found`, same as today.
 */
function flattenTableCells(tables) {
  const out = [];
  (Array.isArray(tables) ? tables : []).forEach((t, ti) => (t.rows || []).forEach((r, ri) => (r || []).forEach((c, ci) => {
    out.push({ text: c && typeof c.text === 'string' ? c.text : null, path: [ti, ri, ci] });
  })));
  return out;
}

/** The ONE table cell that is this control's host -- the SAME twin-disambiguation
 * (`afterHostText`, the control's own ground-truth after-text) `findHostUnit` above uses for
 * paragraphs, applied to cells instead. */
function findHostCell(beforeTables, afterTables, hostText, afterHostText) {
  if (typeof hostText !== 'string') return { ok: false, reason: 'host-cell-not-found' };
  const beforeCells = flattenTableCells(beforeTables);
  const idxs = [];
  beforeCells.forEach((c, i) => { if (c.text !== null && norm(c.text) === norm(hostText)) idxs.push(i); });
  if (idxs.length === 0) return { ok: false, reason: 'host-cell-not-found' };
  if (idxs.length === 1) return { ok: true, path: beforeCells[idxs[0]].path };
  const afterCells = flattenTableCells(afterTables);
  if (typeof afterHostText !== 'string' || afterCells.length !== beforeCells.length) return { ok: false, reason: 'host-cell-ambiguous' };
  const matches = idxs.filter(i => afterCells[i].text !== null && norm(afterCells[i].text) === norm(afterHostText));
  if (matches.length !== 1) return { ok: false, reason: 'host-cell-ambiguous' };
  const winner = matches[0];
  const othersUnchanged = idxs.every(i => i === winner || norm(afterCells[i].text || '') === norm(beforeCells[i].text || ''));
  if (!othersUnchanged) return { ok: false, reason: 'host-cell-ambiguous' };
  return { ok: true, path: beforeCells[winner].path };
}

/** page-setup.cjs's own bodyKey, with the host CELL (never a text unit -- a table is invisible
 * to `textUnits()`) masked: its `.text`/`.paragraphs`/`.paraFormats`/`.inline` replaced by
 * `null`, every OTHER cell (and every text unit, unmasked -- none of them is the host here)
 * compared byte-identical. */
function maskedBodyKeyForCell(primary, path) {
  const d = (primary && primary.document) || {};
  const units = textUnitsOf(primary) || [];
  const maskedTables = (Array.isArray(d.tables) ? d.tables : []).map((t, ti) => ({
    format: t.format,
    rows: (t.rows || []).map((r, ri) => (r || []).map((c, ci) => (
      ti === path[0] && ri === path[1] && ci === path[2] ? { ...c, text: null, paragraphs: null, paraFormats: null, inline: null } : c
    ))),
  }));
  return JSON.stringify({
    units: units.map(u => [u.kind, norm(u.text)]),
    tables: maskedTables,
    footnotes: d.footnotes || null,
    endnotes: d.endnotes || null,
    bookmarks: d.bookmarks || null,
    images: ((primary && primary.images) || []).length,
    inMainBody: d.inMainBody === undefined ? null : d.inMainBody,
  });
}

/** page-setup.cjs's own bodyKey (tables/footnotes/endnotes/bookmarks/images/inMainBody, reused
 * by every other document-global intent), with ONE difference: the text unit at `hostIndex` is
 * masked (its text replaced by `null`) rather than compared -- every OTHER component, text or
 * not, stays byte-identical. `units` is the caller's own already-computed `textUnits()` list, so
 * before/after each mask against positions resolved from their OWN side. */
function maskedBodyKey(primary, units, hostIndex) {
  const d = (primary && primary.document) || {};
  const maskedUnits = units.map((u, i) => [u.kind, i === hostIndex ? null : norm(u.text)]);
  return JSON.stringify({
    units: maskedUnits,
    tables: tablesContent(d.tables),
    footnotes: d.footnotes || null,
    endnotes: d.endnotes || null,
    bookmarks: d.bookmarks || null,
    images: ((primary && primary.images) || []).length,
    inMainBody: d.inMainBody === undefined ? null : d.inMainBody,
  });
}

/**
 * L3, PRIMITIVE_INTEGRAL (the same owner placement rule set_core_properties/set_page_setup use
 * for a single-target, no-paragraph-selector intent): preserved -- every OTHER content control
 * (by tag) byte-identical, and the WHOLE body (page-setup.cjs's own bodyKey components: tables,
 * footnotes, endnotes, bookmarks, images, inMainBody, and every OTHER text unit) byte-identical,
 * with the targeted control's OWN host text unit masked (never excluded from the axis entirely --
 * its displayed value is EXPECTED to change by the write, and L1/verifyPrimitive already decides
 * whether it changed to the right one; a whole-body hash would otherwise read a correct write as
 * corruption, since the targeted paragraph's own text necessarily differs before/after a
 * checkbox glyph or a formatted date changes). FAILS CLOSED, named, when the host cannot be
 * resolved to exactly one text unit -- never a vacuous pass (see the module header for the
 * table-cell gap this still leaves open).
 */
function verifyPreservationCore(op, before, after) {
  const b = controlState(before && before.primary, op);
  const a = controlState(after && after.primary, op);
  if (!b.ok || !a.ok) return { ok: false, evidence: { reason: !b.ok ? `before-${b.reason}` : `after-${a.reason}` } };
  const bOthers = b.controls.filter(c => c && c.tag !== op.tag);
  const aOthers = a.controls.filter(c => c && c.tag !== op.tag);
  const sameCount = bOthers.length === aOthers.length;
  const othersUnchanged = sameCount && bOthers.every(bc => {
    const ac = aOthers.find(x => x.tag === bc.tag);
    return !!ac && JSON.stringify(ac) === JSON.stringify(bc);
  });
  const beforeUnits = textUnitsOf(before.primary);
  const afterUnits = textUnitsOf(after.primary);
  let bodyUnchangedOutsideTarget = false;
  let hostBlockIndex = null;
  let hostCellPath = null;
  let bodyReason = null;
  if (!beforeUnits || !afterUnits) {
    bodyReason = 'body-not-observed';
  } else {
    const host = findHostUnit(beforeUnits, afterUnits, b.control.paragraph, a.control.paragraph);
    if (host.ok) {
      if (beforeUnits.length !== afterUnits.length) {
        bodyReason = 'body-unit-count-changed';
      } else {
        hostBlockIndex = host.index;
        bodyUnchangedOutsideTarget = maskedBodyKey(before.primary, beforeUnits, hostBlockIndex) === maskedBodyKey(after.primary, afterUnits, hostBlockIndex);
        if (!bodyUnchangedOutsideTarget) bodyReason = 'body-changed-outside-target';
      }
    } else if (host.reason === 'host-block-not-found') {
      // GH #421 v5 (a live finding): `textUnits()` never sees table-cell content at all, so a
      // paragraph-level miss here is not necessarily a true absence -- the host may live in a
      // cell. Tried ONLY as a fallback, after the (far more common) paragraph case already
      // failed to find anything.
      const beforeTables = before.primary && before.primary.document ? before.primary.document.tables : null;
      const afterTables = after.primary && after.primary.document ? after.primary.document.tables : null;
      const cell = findHostCell(beforeTables, afterTables, b.control.paragraph, a.control.paragraph);
      if (cell.ok) {
        hostCellPath = cell.path;
        bodyUnchangedOutsideTarget = maskedBodyKeyForCell(before.primary, cell.path) === maskedBodyKeyForCell(after.primary, cell.path);
        if (!bodyUnchangedOutsideTarget) bodyReason = 'body-changed-outside-target';
      } else {
        bodyReason = cell.reason === 'host-cell-ambiguous' ? 'host-cell-ambiguous' : 'host-block-not-found';
      }
    } else {
      bodyReason = host.reason;
    }
  }
  return { ok: othersUnchanged && bodyUnchangedOutsideTarget, evidence: { othersUnchanged, bodyUnchangedOutsideTarget, hostBlockIndex, hostCellPath, bodyReason } };
}

/** GH #479 U10.9: the pending-revision re-proof rides on the family's own L3 (additive; `ok` follows the core, a changed revision set fails it, named). */
function verifyPreservation(op, before, after) {
  const core = verifyPreservationCore(op, before, after);
  return isExemptAnchored(op) ? withPendingRevisionPreservation(core, before, after) : core;
}

/** L2: the final read holds exactly the requested value. */
function wholeTaskChecks(op, finalObservation) {
  const s = controlState(finalObservation.primary, op);
  const drop = s.ok && s.control.type === 'dropdown' ? resolveDropdownItem(s.control, op.value) : null;
  return [{ name: `${op.id}: content control ${op.tag} value matches`, ok: s.ok && alreadyMatches(s.control, op.value, drop) }];
}

// refs: none -- a control's typed value is not a body text unit a later step can name by reference.
function producedText() {
  return null;
}

module.exports = {
  SUPPORTED_TYPES,
  plan, classify, resolve, preDispatchCheck, lower, commandBody,
  CONTENT_CONTROL_VALUE_NO_WRITE_REASONS,
  verifyPrimitive, verifyPreservation, wholeTaskChecks, producedText,
  controlState, alreadyMatches, typeShapeOk, resolveDropdownItem, comparableValueOf,
  // core (mutationCertainty, an owner-authorized core decision): the SAME list, under the
  // GENERIC family-interface name the core reads -- never a family-specific branch in core code.
  noWriteReasons: CONTENT_CONTROL_VALUE_NO_WRITE_REASONS,
};
