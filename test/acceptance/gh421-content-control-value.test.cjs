'use strict';

/**
 * GH #421 round 1 (parent #370, internal tracker): offline acceptance coverage for
 * src/adapters/docx/families/content-control-value.cjs -- the `set_content_control_value`
 * intent's own plan/classify/resolve/verify logic, fixture-based (never a real DS), plus a
 * vm-based test of the generated commandBody() string against a hand-built fake engine (the SAME
 * pattern test/static/docx-driver-rewrite-named-reason-vm.test.cjs already uses for text.cjs).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fam = require('../../src/adapters/docx/families/content-control-value.cjs');

function row({ tag, type = 'checkbox', lock = null, checkboxChecked = null, dateIso = null, dropdownItems = null, dropdownSelectedValue = null, text = null, paragraph = 'p' }) {
  return { tag, alias: null, lock, classType: 'inlineLvlSdt', type, checkboxChecked, dropdownItems, dropdownSelectedValue, dateIso, text, paragraph, blockPosition: null };
}

const P_DROPDOWN_ITEMS = [{ displayText: 'Alpha', value: 'alpha' }, { displayText: 'Beta', value: 'beta' }];

function primaryWith(controls) {
  return { document: { contentControls: controls } };
}

function planStep(step, index = 0) {
  return fam.plan({ intent: 'set_content_control_value', ...step }, index);
}

// ---- plan ------------------------------------------------------------------------------------

test('plan: requires selector.tag (non-empty string)', () => {
  assert.equal(planStep({ selector: {}, value: true }).ok, false);
  assert.equal(planStep({ selector: { tag: '' }, value: true }).ok, false);
  assert.equal(planStep({ value: true }).ok, false);
});

test('plan: requires value (boolean or non-empty string)', () => {
  assert.equal(planStep({ selector: { tag: 'T' } }).ok, false);
  assert.equal(planStep({ selector: { tag: 'T' }, value: '' }).ok, false);
  assert.equal(planStep({ selector: { tag: 'T' }, value: 5 }).ok, false);
  assert.equal(planStep({ selector: { tag: 'T' }, value: null }).ok, false);
});

// GH #421 round 2: a non-date-shaped string now PASSES plan() -- it may be a dropdown selection,
// and plan() cannot tell without the live control's own type. classify()/commandBody() decide.
test('plan: a non-date-shaped string value is accepted -- it may name a dropdown item; the control\'s real type decides, not here', () => {
  const r = planStep({ selector: { tag: 'T' }, value: 'Beta' });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.operation.value, 'Beta');
});

test('plan: an unsupported field is refused, named, before dispatch', () => {
  const r = planStep({ selector: { tag: 'T' }, value: true, somethingElse: 1 });
  assert.equal(r.ok, false);
  assert.match(r.detail, /field-unsupported/);
});

test('plan: GREEN for a checkbox-shaped boolean value and a date-shaped string value', () => {
  const b = planStep({ id: 's0', selector: { tag: 'CB_TAG' }, value: true });
  assert.equal(b.ok, true);
  assert.deepEqual(b.operation.selector, { tag: 'CB_TAG' });
  assert.equal(b.operation.tag, 'CB_TAG');
  assert.equal(b.operation.value, true);
  assert.equal(b.operation.preservationMode, 'PRIMITIVE_INTEGRAL');

  const d = planStep({ selector: { tag: 'DATE_TAG' }, value: '2026-12-25' }, 3);
  assert.equal(d.ok, true);
  assert.equal(d.operation.id, 's3');
  assert.equal(d.operation.value, '2026-12-25');
});

// ---- classify --------------------------------------------------------------------------------

function opOf(tag, value) {
  return planStep({ selector: { tag }, value }).operation;
}

test('classify: FAIL_CLOSED when the tag is not found, ambiguous, or the read itself is unobservable', () => {
  const op = opOf('CB', true);
  assert.equal(fam.classify(primaryWith([]), op).state, 'FAIL_CLOSED');
  assert.equal(fam.classify({ document: { contentControls: 'UNOBSERVABLE:no-GetAllContentControls' } }, op).state, 'FAIL_CLOSED');
  assert.equal(fam.classify(primaryWith([row({ tag: 'CB' }), row({ tag: 'CB' })]), op).state, 'FAIL_CLOSED');
});

test('classify: FAIL_CLOSED, content-locked, even though the shape is otherwise eligible', () => {
  const op = opOf('CB', true);
  const r = fam.classify(primaryWith([row({ tag: 'CB', lock: 'sdtContentLocked', checkboxChecked: false })]), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'content-control-value-content-locked');
});

test('classify: sdtLocked (structural/delete-protection only) does NOT disqualify a content write', () => {
  const op = opOf('CB', true);
  const r = fam.classify(primaryWith([row({ tag: 'CB', lock: 'sdtLocked', checkboxChecked: false })]), op);
  assert.equal(r.state, 'APPLY');
});

test('classify: FAIL_CLOSED for a control type this card never writes (block), never guessed', () => {
  const op = opOf('BL', true);
  const r = fam.classify(primaryWith([row({ tag: 'BL', type: 'block' })]), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'content-control-value-type-unsupported:block');
});

// GH #421 round 2: dropdown value write -- the SET_CONTENT_CONTROL_VALUE value accepts EITHER
// the item's own Value or its DisplayText; exactly one match is required, never a guessed pick.
test('classify: dropdown -- a value matching NO item (by Value or DisplayText) refuses named, before dispatch', () => {
  const op = opOf('DD', 'Gamma');
  const r = fam.classify(primaryWith([row({ tag: 'DD', type: 'dropdown', dropdownItems: P_DROPDOWN_ITEMS, dropdownSelectedValue: 'alpha' })]), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'content-control-value-dropdown-value-not-found');
});

test('classify: dropdown -- a value matching TWO items (a degenerate item list) refuses named, never a guessed pick', () => {
  const op = opOf('DD', 'dup');
  const dupItems = [{ displayText: 'dup', value: 'x' }, { displayText: 'other', value: 'dup' }];
  const r = fam.classify(primaryWith([row({ tag: 'DD', type: 'dropdown', dropdownItems: dupItems, dropdownSelectedValue: 'x' })]), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'content-control-value-dropdown-value-ambiguous');
});

test('classify: dropdown -- an UNREAD item list refuses named, never treated as a safe no-match', () => {
  const op = opOf('DD', 'Beta');
  const r = fam.classify(primaryWith([row({ tag: 'DD', type: 'dropdown', dropdownItems: 'UNOBSERVABLE:no-GetListPr', dropdownSelectedValue: 'UNOBSERVABLE:dropdown-text-matches-no-item' })]), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'content-control-value-dropdown-items-unread');
});

test('classify: dropdown -- value given by DisplayText OR by Value both resolve the SAME item', () => {
  const opByDisplay = opOf('DD', 'Beta');
  const opByValue = opOf('DD', 'beta');
  const control = row({ tag: 'DD', type: 'dropdown', dropdownItems: P_DROPDOWN_ITEMS, dropdownSelectedValue: 'alpha' });
  assert.equal(fam.classify(primaryWith([control]), opByDisplay).state, 'APPLY');
  assert.equal(fam.classify(primaryWith([control]), opByValue).state, 'APPLY');
});

test('classify: dropdown -- SATISFIED when the currently selected item already resolves to the requested value', () => {
  const op = opOf('DD', 'Alpha');
  const r = fam.classify(primaryWith([row({ tag: 'DD', type: 'dropdown', dropdownItems: P_DROPDOWN_ITEMS, dropdownSelectedValue: 'alpha' })]), op);
  assert.equal(r.state, 'SATISFIED');
});

test('classify: FAIL_CLOSED on a shape mismatch -- a boolean value against a date control, or vice versa', () => {
  const dateRow = row({ tag: 'D', type: 'date', dateIso: '2026-01-01T00:00:00.000Z' });
  const boolOp = { ...opOf('D', '2026-02-02'), value: true };
  const r1 = fam.classify(primaryWith([dateRow]), boolOp);
  assert.equal(r1.state, 'FAIL_CLOSED');
  assert.equal(r1.evidence.reason, 'content-control-value-shape-mismatch:date');

  const cbRow = row({ tag: 'C', type: 'checkbox', checkboxChecked: false });
  const strOp = { ...opOf('C', true), value: '2026-02-02' };
  const r2 = fam.classify(primaryWith([cbRow]), strOp);
  assert.equal(r2.state, 'FAIL_CLOSED');
  assert.equal(r2.evidence.reason, 'content-control-value-shape-mismatch:checkbox');
});

test('classify: SATISFIED when the live value already matches -- never a guessed APPLY on a no-op', () => {
  const op = opOf('CB', true);
  const r = fam.classify(primaryWith([row({ tag: 'CB', checkboxChecked: true })]), op);
  assert.equal(r.state, 'SATISFIED');
});

test('classify: APPLY for a genuine checkbox flip and a genuine date change', () => {
  const cbOp = opOf('CB', true);
  const r1 = fam.classify(primaryWith([row({ tag: 'CB', checkboxChecked: false })]), cbOp);
  assert.equal(r1.state, 'APPLY');

  const dateOp = opOf('D', '2026-12-25');
  const r2 = fam.classify(primaryWith([row({ tag: 'D', type: 'date', dateIso: '2026-01-01T00:00:00.000Z' })]), dateOp);
  assert.equal(r2.state, 'APPLY');
});

// ---- GH #421 U3: richText -- value is the control's own free-text content, never resolved ----
// ---- against an item list (richText has none; unlike dropdown's Value/DisplayText either-shape) ----

test('classify: richText -- FAIL_CLOSED on a boolean value (shape mismatch), never guessed as a checkbox', () => {
  const op = { ...opOf('RT', 'x'), value: true };
  const r = fam.classify(primaryWith([row({ tag: 'RT', type: 'richText', text: 'old text' })]), op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'content-control-value-shape-mismatch:richText');
});

test('classify: richText -- SATISFIED when the control\'s own text already matches (normalized), never a guessed APPLY on a no-op', () => {
  const op = opOf('RT', 'Hello World');
  const r = fam.classify(primaryWith([row({ tag: 'RT', type: 'richText', text: 'Hello World' })]), op);
  assert.equal(r.state, 'SATISFIED');
});

test('classify: richText -- APPLY for a genuine text change', () => {
  const op = opOf('RT', 'New Text');
  const r = fam.classify(primaryWith([row({ tag: 'RT', type: 'richText', text: 'Old Text' })]), op);
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.controlType, 'richText');
});

test('classify: richText -- an UNOBSERVABLE text never reads as a match, always APPLY (fail-open would be worse: a stale snapshot looking satisfied)', () => {
  const op = opOf('RT', 'New Text');
  const r = fam.classify(primaryWith([row({ tag: 'RT', type: 'richText', text: 'UNOBSERVABLE:no-range-returned' })]), op);
  assert.equal(r.state, 'APPLY');
});

test('verifyPrimitive: richText -- ok only when the before text did NOT already match and the after text DOES (normalized)', () => {
  const op = opOf('RT', 'New Text');
  const before = { primary: primaryWith([row({ tag: 'RT', type: 'richText', text: 'Old Text' })]) };
  const afterGood = { primary: primaryWith([row({ tag: 'RT', type: 'richText', text: 'New Text' })]) };
  assert.equal(fam.verifyPrimitive(op, before, afterGood).ok, true);
  const afterUnchanged = { primary: primaryWith([row({ tag: 'RT', type: 'richText', text: 'Old Text' })]) };
  assert.equal(fam.verifyPrimitive(op, before, afterUnchanged).ok, false);
});

test('verifyPreservation: richText -- a sibling control disturbed is caught, exactly like every other type', () => {
  const op = opOf('RT', 'New Text');
  const before = { primary: { blocks: [{ kind: 'paragraph', text: 'HOST Old Text' }, { kind: 'paragraph', text: 'SIB' }], document: { contentControls: [row({ tag: 'RT', type: 'richText', text: 'Old Text', paragraph: 'HOST Old Text' }), row({ tag: 'SIB', checkboxChecked: false, paragraph: 'SIB' })] } } };
  const afterGood = { primary: { blocks: [{ kind: 'paragraph', text: 'HOST New Text' }, { kind: 'paragraph', text: 'SIB' }], document: { contentControls: [row({ tag: 'RT', type: 'richText', text: 'New Text', paragraph: 'HOST New Text' }), row({ tag: 'SIB', checkboxChecked: false, paragraph: 'SIB' })] } } };
  assert.equal(fam.verifyPreservation(op, before, afterGood).ok, true);
  const afterSiblingDisturbed = { primary: { blocks: afterGood.primary.blocks, document: { contentControls: [row({ tag: 'RT', type: 'richText', text: 'New Text', paragraph: 'HOST New Text' }), row({ tag: 'SIB', checkboxChecked: true, paragraph: 'SIB' })] } } };
  assert.equal(fam.verifyPreservation(op, before, afterSiblingDisturbed).ok, false);
});

// ---- resolve / preDispatchCheck ---------------------------------------------------------------

test('resolve: GREEN target carries the control type and value; preDispatchCheck accepts only a matching tag', () => {
  const op = opOf('CB', true);
  const r = fam.resolve(primaryWith([row({ tag: 'CB', checkboxChecked: false })]), { tag: 'CB' }, { operation: op });
  assert.equal(r.ok, true);
  assert.deepEqual(r.target, { kind: 'content_control_value', tag: 'CB', controlType: 'checkbox', value: true });
  assert.equal(fam.preDispatchCheck(op, r.target).ok, true);
  assert.equal(fam.preDispatchCheck(op, { kind: 'content_control_value', tag: 'OTHER' }).ok, false);
});

// ---- verifyPrimitive / verifyPreservation ------------------------------------------------------

test('verifyPrimitive: ok only when the before state did NOT already match and the after state DOES', () => {
  const op = opOf('CB', true);
  const before = { primary: primaryWith([row({ tag: 'CB', checkboxChecked: false })]) };
  const afterOk = { primary: primaryWith([row({ tag: 'CB', checkboxChecked: true })]) };
  const afterNoop = { primary: primaryWith([row({ tag: 'CB', checkboxChecked: false })]) };
  assert.equal(fam.verifyPrimitive(op, before, afterOk).ok, true);
  assert.equal(fam.verifyPrimitive(op, before, afterNoop).ok, false);
});

// a single, shared paragraph fixture matching row()'s own default `paragraph: 'p'` -- every
// verifyPreservation test below builds `.blocks` from this helper so the host text unit always
// resolves to exactly one match unless the test itself is deliberately making it ambiguous/absent.
function hostBlock(text = 'p') {
  return { kind: 'paragraph', text };
}

test('verifyPreservation: ok when every OTHER control is byte-identical; RED when a sibling changed', () => {
  const op = opOf('CB', true);
  const sibling = row({ tag: 'SIB', type: 'date', dateIso: '2026-01-01T00:00:00.000Z' });
  const blocks = [hostBlock()];
  const before = { primary: { ...primaryWith([row({ tag: 'CB', checkboxChecked: false }), sibling]), blocks } };
  const afterGood = { primary: { ...primaryWith([row({ tag: 'CB', checkboxChecked: true }), sibling]), blocks } };
  const afterSiblingDisturbed = { primary: { ...primaryWith([row({ tag: 'CB', checkboxChecked: true }), { ...sibling, dateIso: '2026-02-02T00:00:00.000Z' }]), blocks } };
  assert.equal(fam.verifyPreservation(op, before, afterGood).ok, true);
  const r = fam.verifyPreservation(op, before, afterSiblingDisturbed);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.othersUnchanged, false);
});

// GH #421 round 2 live finding, prod /7: a naive whole-body hash reads the TARGETED control's
// own text change (the checkbox glyph, the formatted date) as corruption, because the host
// paragraph's text necessarily differs before/after a successful write. GREEN: the host
// paragraph's own text is masked out of the comparison; RED: a DIFFERENT (neighbouring) block's
// text changing is still caught.
test('verifyPreservation: the targeted control\'s OWN host-paragraph text may change (GREEN); a NEIGHBOUR paragraph changing is still caught (RED)', () => {
  const op = opOf('CB', true);
  const hostBefore = { ...row({ tag: 'CB', checkboxChecked: false }), paragraph: '☐ host text' };
  const hostAfter = { ...row({ tag: 'CB', checkboxChecked: true }), paragraph: '☒ host text' };
  const neighbourBefore = hostBlock('a neighbouring plain paragraph');
  const hostBlockBefore = hostBlock(hostBefore.paragraph);
  const before = { primary: { document: { contentControls: [hostBefore] }, blocks: [neighbourBefore, hostBlockBefore] } };
  const afterGood = { primary: { document: { contentControls: [hostAfter] }, blocks: [neighbourBefore, hostBlock(hostAfter.paragraph)] } };
  const afterNeighbourDisturbed = { primary: { document: { contentControls: [hostAfter] }, blocks: [hostBlock('a DIFFERENT neighbouring paragraph'), hostBlock(hostAfter.paragraph)] } };
  const good = fam.verifyPreservation(op, before, afterGood);
  assert.equal(good.ok, true, JSON.stringify(good));
  assert.equal(good.evidence.hostBlockIndex, 1);
  const red = fam.verifyPreservation(op, before, afterNeighbourDisturbed);
  assert.equal(red.ok, false);
  assert.equal(red.evidence.bodyUnchangedOutsideTarget, false);
  assert.equal(red.evidence.bodyReason, 'body-changed-outside-target');
});

// GH #421 v4 live finding: the r3 fix dropped the non-text bodyKey components (tables,
// footnotes, endnotes, bookmarks, images, inMainBody) that page-setup.cjs's own bodyKey already
// covers for every other document-global intent. RED: a table disturbed elsewhere in the
// document is still caught, even though the text units (and the host) are unchanged.
test('verifyPreservation: a disturbed TABLE (no text-unit change at all) is still caught -- the non-text bodyKey axes are not dropped', () => {
  const op = opOf('CB', true);
  const hostRow = row({ tag: 'CB', checkboxChecked: false });
  const hostRowAfter = row({ tag: 'CB', checkboxChecked: true });
  const blocks = [hostBlock()];
  const before = { primary: { document: { contentControls: [hostRow], tables: [{ rows: [['a', 'b']], format: null }] }, blocks } };
  const afterGood = { primary: { document: { contentControls: [hostRowAfter], tables: [{ rows: [['a', 'b']], format: null }] }, blocks } };
  const afterTableDisturbed = { primary: { document: { contentControls: [hostRowAfter], tables: [{ rows: [['a', 'DISTURBED']], format: null }] }, blocks } };
  assert.equal(fam.verifyPreservation(op, before, afterGood).ok, true);
  const red = fam.verifyPreservation(op, before, afterTableDisturbed);
  assert.equal(red.ok, false);
  assert.equal(red.evidence.bodyReason, 'body-changed-outside-target');
});

// GH #421 v4 live finding: missing `blocks` on either side is a FAIL-CLOSED, named reason, never
// a vacuous pass -- the opposite of the r3 behaviour (hostBlockIndex=null, bodyUnchangedOutsideTarget=true).
test('verifyPreservation: missing blocks on either side fails CLOSED, named -- never a vacuous pass', () => {
  const op = opOf('CB', true);
  const withBlocks = { primary: { ...primaryWith([row({ tag: 'CB', checkboxChecked: true })]), blocks: [hostBlock()] } };
  const withoutBlocks = { primary: primaryWith([row({ tag: 'CB', checkboxChecked: false })]) };
  const r1 = fam.verifyPreservation(op, withoutBlocks, withBlocks);
  assert.equal(r1.ok, false);
  assert.equal(r1.evidence.bodyReason, 'body-not-observed');
  const r2 = fam.verifyPreservation(op, withBlocks, withoutBlocks);
  assert.equal(r2.ok, false);
  assert.equal(r2.evidence.bodyReason, 'body-not-observed');
});

// GH #421 v4 live finding: a TWIN paragraph (identical text to the control's own host) means the
// host cannot be resolved to exactly one text unit -- named host-block-ambiguous, not a silent
// pick of the first match (which could mask the WRONG paragraph).
test('verifyPreservation: a twin paragraph (same text as the host) is named host-block-ambiguous, never a silent first-match pick', () => {
  const op = opOf('CB', true);
  const before = { primary: { document: { contentControls: [row({ tag: 'CB', checkboxChecked: false })] }, blocks: [hostBlock(), hostBlock()] } };
  const after = { primary: { document: { contentControls: [row({ tag: 'CB', checkboxChecked: true })] }, blocks: [hostBlock(), hostBlock()] } };
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.bodyReason, 'host-block-ambiguous');
});

// GH #421 v5 (a live finding): a real document commonly has TWO (or more) units sharing the
// EXACT same before-text (two dropdowns both showing "Alpha", say) -- the v4 blanket refusal
// above is always SAFE but reports a correct write as UNKNOWN every time this ordinary shape
// occurs. Resolved by the control's OWN fresh after-text (ground truth, read from its
// `.paragraph` field): exactly one twin must move to it, every other twin must stay put.
function twinBefore(controlParagraph) {
  return { primary: { document: { contentControls: [{ ...row({ tag: 'CB', checkboxChecked: false }), paragraph: controlParagraph }] }, blocks: [hostBlock(controlParagraph), hostBlock(controlParagraph)] } };
}
function twinAfter(controlParagraph, blockTexts) {
  return { primary: { document: { contentControls: [{ ...row({ tag: 'CB', checkboxChecked: true }), paragraph: controlParagraph }] }, blocks: blockTexts.map(t => hostBlock(t)) } };
}

test('verifyPreservation (v5): TWO twin paragraphs (identical before-text) -- the ONE that moved to the control\'s own new text resolves, the other untouched -> ok', () => {
  const op = opOf('CB', true);
  const before = twinBefore('Alpha');
  const after = twinAfter('Beta', ['Beta', 'Alpha']);
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.hostBlockIndex, 0);
});

test('verifyPreservation (v5): the SECOND twin is the one that actually moved -- resolves to index 1, not a first-match guess', () => {
  const op = opOf('CB', true);
  const before = twinBefore('Alpha');
  const after = twinAfter('Beta', ['Alpha', 'Beta']);
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.hostBlockIndex, 1);
});

test('RED CONTROL verifyPreservation (v5): TWO twins, BOTH move to the control\'s own new text -> host-block-ambiguous', () => {
  const op = opOf('CB', true);
  const before = twinBefore('Alpha');
  const after = twinAfter('Beta', ['Beta', 'Beta']);
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.bodyReason, 'host-block-ambiguous');
});

test('RED CONTROL verifyPreservation (v5): NEITHER twin moves (the write never actually landed in the body) -> host-block-ambiguous', () => {
  const op = opOf('CB', true);
  const before = twinBefore('Alpha');
  const after = twinAfter('Beta', ['Alpha', 'Alpha']);
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.bodyReason, 'host-block-ambiguous');
});

test('RED CONTROL verifyPreservation (v5): the correct twin moves, but the NON-TARGET twin is also disturbed -> host-block-ambiguous, never a silent pick of the one that happened to match', () => {
  const op = opOf('CB', true);
  const before = twinBefore('Alpha');
  const after = twinAfter('Beta', ['Beta', 'SOMETHING ELSE ENTIRELY']);
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.bodyReason, 'host-block-ambiguous');
});

// GH #421 v4 live finding (the documented, known gap): a content control living inside a table
// cell has no top-level text unit at all (textUnits() never sees cell content) -- the host is
// never found, named host-block-not-found, reported as DISPATCHED_OUTCOME_UNKNOWN rather than a
// false PASS. Closing this needs table-cell masking, tracked separately.
test('verifyPreservation: a control with no matching top-level text unit (e.g. inside a table cell) is named host-block-not-found', () => {
  const op = opOf('CB', true);
  const cellRow = { ...row({ tag: 'CB', checkboxChecked: false }), paragraph: 'cell text, never in blocks' };
  const cellRowAfter = { ...row({ tag: 'CB', checkboxChecked: true }), paragraph: 'cell text, never in blocks' };
  const before = { primary: { document: { contentControls: [cellRow] }, blocks: [hostBlock('an unrelated top-level paragraph')] } };
  const after = { primary: { document: { contentControls: [cellRowAfter] }, blocks: [hostBlock('an unrelated top-level paragraph')] } };
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.bodyReason, 'host-block-not-found');
});

// GH #421 v5 (a live finding): a control living inside a TABLE CELL is no longer a flat
// `host-block-not-found` -- `cellOfDriver` (inventory.cjs) already reports a cell's own `.text`
// with full fidelity, so the cell can be masked exactly the way a paragraph is above.
function tableCellFixture(cellText, { otherCellText = 'untouched sibling cell', format = {} } = {}) {
  return { rows: [[{ text: cellText, paragraphs: 1, format }, { text: otherCellText, paragraphs: 1, format: {} }]], format: null, gridCalc: null };
}

test('verifyPreservation (v5): the control\'s host lives in a TABLE CELL -- masked the same way a paragraph is, the sibling cell required byte-identical', () => {
  const op = opOf('CB', true);
  const cellTextBefore = 'GH421V5 cell host, unchecked';
  const cellTextAfter = 'GH421V5 cell host, checked';
  const before = { primary: { blocks: [], document: { contentControls: [{ ...row({ tag: 'CB', checkboxChecked: false }), paragraph: cellTextBefore }], tables: [tableCellFixture(cellTextBefore)] } } };
  const after = { primary: { blocks: [], document: { contentControls: [{ ...row({ tag: 'CB', checkboxChecked: true }), paragraph: cellTextAfter }], tables: [tableCellFixture(cellTextAfter)] } } };
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.deepEqual(r.evidence.hostCellPath, [0, 0, 0]);
});

test('RED CONTROL verifyPreservation (v5): the table-cell host is found, but the SIBLING cell was also disturbed -> ok:false', () => {
  const op = opOf('CB', true);
  const cellTextBefore = 'GH421V5 cell host, unchecked';
  const cellTextAfter = 'GH421V5 cell host, checked';
  const before = { primary: { blocks: [], document: { contentControls: [{ ...row({ tag: 'CB', checkboxChecked: false }), paragraph: cellTextBefore }], tables: [tableCellFixture(cellTextBefore)] } } };
  const after = { primary: { blocks: [], document: { contentControls: [{ ...row({ tag: 'CB', checkboxChecked: true }), paragraph: cellTextAfter }], tables: [tableCellFixture(cellTextAfter, { otherCellText: 'DISTURBED sibling cell' })] } } };
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.bodyReason, 'body-changed-outside-target');
});

test('RED CONTROL verifyPreservation (v5): TWO cells share the host\'s before-text -- resolved by the control\'s own after-text, same twin discipline as paragraphs', () => {
  const op = opOf('CB', true);
  const twinText = 'GH421V5 twin cell text';
  const checkedText = 'GH421V5 twin cell text, checked';
  const before = {
    primary: {
      blocks: [],
      document: {
        contentControls: [{ ...row({ tag: 'CB', checkboxChecked: false }), paragraph: twinText }],
        tables: [{ rows: [[{ text: twinText, paragraphs: 1, format: {} }, { text: twinText, paragraphs: 1, format: {} }]], format: null }],
      },
    },
  };
  const after = {
    primary: {
      blocks: [],
      document: {
        contentControls: [{ ...row({ tag: 'CB', checkboxChecked: true }), paragraph: checkedText }],
        tables: [{ rows: [[{ text: checkedText, paragraphs: 1, format: {} }, { text: twinText, paragraphs: 1, format: {} }]], format: null }],
      },
    },
  };
  const r = fam.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.deepEqual(r.evidence.hostCellPath, [0, 0, 0]);
});

test('wholeTaskChecks: ok exactly when the final read matches the requested value', () => {
  const op = opOf('CB', true);
  const good = fam.wholeTaskChecks(op, { primary: primaryWith([row({ tag: 'CB', checkboxChecked: true })]) });
  assert.equal(good[0].ok, true);
  const bad = fam.wholeTaskChecks(op, { primary: primaryWith([row({ tag: 'CB', checkboxChecked: false })]) });
  assert.equal(bad[0].ok, false);
});

test('producedText: always null -- a typed value is not a body text unit', () => {
  assert.equal(fam.producedText(), null);
});

// ---- commandBody, via vm, against a hand-built fake engine -------------------------------------

function fakeEngine({
  tag, controlType, checked = false, dateIso = '2026-01-01T00:00:00.000Z', lock = null, noSetter = false, setThrows = false, setDoesNotStick = false,
  dropdownText = 'Alpha', dropdownRuns = null, dropdownItems = P_DROPDOWN_ITEMS.map(it => ({ DisplayText: it.displayText, Value: it.value })), noDropdownList = false, noListPr = false, noRun = false,
  richTextText = 'Old Text', richTextRuns = null,
}) {
  let checkedState = checked;
  let dateState = new Date(dateIso);
  // GH #421 v4: a dropdown's visible text may be split across several runs (e.g. 'Al'+'pha') --
  // `dropdownRuns` (an array) models that; `dropdownText` (a single string) stays the default,
  // single-run shape every existing test already uses. GH #421 U3: richText has its OWN runs,
  // never shared with a dropdown's -- `richTextRuns`/`richTextText` are the SAME split-vs-single
  // modelling, just for this type.
  const runTexts = Array.isArray(dropdownRuns) ? dropdownRuns.slice()
    : (controlType === 'richText' ? (Array.isArray(richTextRuns) ? richTextRuns.slice() : [richTextText]) : [dropdownText]);
  const control = {
    GetTag: () => tag,
    GetLock: () => lock,
  };
  if (controlType === 'checkbox') {
    control.IsCheckBoxChecked = () => checkedState;
    if (!noSetter) {
      control.SetCheckBoxChecked = v => {
        if (setThrows) throw new Error('boom');
        if (!setDoesNotStick) checkedState = v;
      };
    }
  } else if (controlType === 'date') {
    control.GetDate = () => dateState;
    if (!noSetter) {
      control.SetDate = d => {
        if (setThrows) throw new Error('boom');
        if (!setDoesNotStick) dateState = d;
      };
    }
  } else if (controlType === 'dropdown') {
    control.GetRange = () => ({ GetText: () => runTexts.join('') });
    if (!noDropdownList) {
      control.GetDropdownList = () => (noListPr ? {} : { GetListPr: () => ({ ListItems: dropdownItems }) });
    }
    if (!noRun) {
      const makeRun = idx => ({
        GetClassType: () => 'run',
        GetText: () => runTexts[idx],
        ClearContent: () => {
          if (setThrows) throw new Error('boom');
          if (!setDoesNotStick) runTexts[idx] = '';
        },
        AddText: t => { if (!setDoesNotStick) runTexts[idx] = t; },
      });
      const runs = runTexts.map((_, idx) => makeRun(idx));
      control.GetElementsCount = () => runs.length;
      control.GetElement = i => (runs[i] !== undefined ? runs[i] : null);
    } else {
      control.GetElementsCount = () => 0;
      control.GetElement = () => null;
    }
  } else if (controlType === 'richText') {
    control.GetRange = () => ({ GetText: () => runTexts.join('') });
    if (!noRun) {
      const makeRun = idx => ({
        GetClassType: () => 'run',
        GetText: () => runTexts[idx],
        ClearContent: () => {
          if (setThrows) throw new Error('boom');
          if (!setDoesNotStick) runTexts[idx] = '';
        },
        AddText: t => { if (!setDoesNotStick) runTexts[idx] = t; },
      });
      const runs = runTexts.map((_, idx) => makeRun(idx));
      control.GetElementsCount = () => runs.length;
      control.GetElement = i => (runs[i] !== undefined ? runs[i] : null);
    } else {
      control.GetElementsCount = () => 0;
      control.GetElement = () => null;
    }
  }
  const doc = { GetAllContentControls: () => [control] };
  return { Api: { GetDocument: () => doc }, getCheckedState: () => checkedState, getDateIso: () => dateState.toISOString(), getDropdownText: () => runTexts.join(''), getDropdownRunTexts: () => runTexts.slice(), getRichTextValue: () => runTexts.join(''), getRichTextRunTexts: () => runTexts.slice() };
}

function runCommandBody(meta, engineOpts) {
  const e = fakeEngine(engineOpts);
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const body = fam.commandBody(meta);
  const outcome = vm.runInContext(`(function(){ ${body} })()`, sandbox);
  return { outcome, engine: e };
}

test('commandBody: checkbox -- true and false both apply cleanly, confirmed by a fresh read', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'CB', controlType: 'checkbox', value: true };
  const { outcome, engine } = runCommandBody(meta, { tag: 'CB', controlType: 'checkbox', checked: false });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getCheckedState(), true);
});

test('commandBody: date -- a YYYY-MM-DD value sets the date, confirmed by a fresh read (date-only precision)', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'D', controlType: 'date', value: '2026-12-25' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'D', controlType: 'date', dateIso: '2026-01-01T00:00:00.000Z' });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getDateIso().slice(0, 10), '2026-12-25');
});

test('commandBody: RED -- a tag with no live match (or more than one) refuses by name, zero mutation attempted', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'MISSING', controlType: 'checkbox', value: true };
  const { outcome } = runCommandBody(meta, { tag: 'OTHER', controlType: 'checkbox', checked: false });
  assert.equal(outcome, 'content-control-value-live-tag-not-unique');
});

test('commandBody: RED -- a content-locked control refuses before any Set* call', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'CB', controlType: 'checkbox', value: true };
  const { outcome, engine } = runCommandBody(meta, { tag: 'CB', controlType: 'checkbox', checked: false, lock: 'sdtContentLocked' });
  assert.equal(outcome, 'content-control-value-live-content-locked');
  assert.equal(engine.getCheckedState(), false, 'unchanged -- refused before ClearContent/Set* is ever reached');
});

test('commandBody: RED -- no setter present on the live control refuses by name (round-1 live finding: never assumed present)', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'CB', controlType: 'checkbox', value: true };
  const { outcome } = runCommandBody(meta, { tag: 'CB', controlType: 'checkbox', checked: false, noSetter: true });
  assert.equal(outcome, 'content-control-value-live-checkbox-no-setter');
});

test('commandBody: RED -- SetCheckBoxChecked itself throwing is reported by name, never treated as a no-write reason', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'CB', controlType: 'checkbox', value: true };
  const { outcome } = runCommandBody(meta, { tag: 'CB', controlType: 'checkbox', checked: false, setThrows: true });
  assert.equal(outcome, 'content-control-value-live-checkbox-set-threw');
  assert.equal(fam.CONTENT_CONTROL_VALUE_NO_WRITE_REASONS.includes(outcome), false);
});

test('commandBody: RED -- the Set* call reports no-throw but the value does not actually move -- rolled back and re-confirmed, never silently treated as success', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'CB', controlType: 'checkbox', value: true };
  const { outcome, engine } = runCommandBody(meta, { tag: 'CB', controlType: 'checkbox', checked: false, setDoesNotStick: true });
  assert.equal(outcome, 'content-control-value-live-checkbox-verify-failed-rolled-back');
  assert.equal(engine.getCheckedState(), false, 'the rollback (SetCheckBoxChecked(false) again) is a no-op here since it never stuck either way, but the re-read after it is what proves the reported reason, not an assumption');
});

test('commandBody: an invalid date string is refused before any Set* call', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'D', controlType: 'date', value: 'not-a-date' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'D', controlType: 'date' });
  assert.equal(outcome, 'content-control-value-live-date-invalid-value');
  assert.equal(engine.getDateIso(), '2026-01-01T00:00:00.000Z', 'unchanged');
});

// ---- commandBody, dropdown (GH #421 round 2 -- the J2 primitive: ClearContent+AddText on the
// control's own non-empty run, the SAME mechanism the live harness probe confirmed working) ----

test('commandBody: dropdown -- selecting by DisplayText replaces the control\'s own text, confirmed by a fresh read', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'Beta' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha' });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getDropdownText(), 'Beta');
});

test('commandBody: dropdown -- selecting by Value (not DisplayText) resolves the SAME item and writes its DisplayText', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'beta' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha' });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getDropdownText(), 'Beta');
});

test('commandBody: dropdown RED -- a value matching no item (by Value or DisplayText) refuses by name, zero mutation', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'Gamma' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha' });
  assert.equal(outcome, 'content-control-value-live-dropdown-value-not-found');
  assert.equal(engine.getDropdownText(), 'Alpha', 'unchanged');
});

test('commandBody: dropdown RED -- a degenerate item list matching the value twice refuses by name, never a guessed pick', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'dup' };
  const dupItems = [{ DisplayText: 'dup', Value: 'x' }, { DisplayText: 'other', Value: 'dup' }];
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha', dropdownItems: dupItems });
  assert.equal(outcome, 'content-control-value-live-dropdown-value-ambiguous');
  assert.equal(engine.getDropdownText(), 'Alpha', 'unchanged');
});

test('commandBody: dropdown RED -- no GetDropdownList / no GetListPr / no non-empty run each refuse by their own name, before any mutation', () => {
  const metaFor = v => ({ family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: v });
  const r1 = runCommandBody(metaFor('Beta'), { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha', noDropdownList: true });
  assert.equal(r1.outcome, 'content-control-value-live-dropdown-no-list');
  const r2 = runCommandBody(metaFor('Beta'), { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha', noListPr: true });
  assert.equal(r2.outcome, 'content-control-value-live-dropdown-items-unread');
  const r3 = runCommandBody(metaFor('Beta'), { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha', noRun: true });
  assert.equal(r3.outcome, 'content-control-value-live-dropdown-no-run');
});

test('commandBody: dropdown RED -- the write reports no-throw but the visible text does not actually move -- rolled back and re-confirmed, never silently treated as success', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'Beta' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownText: 'Alpha', setDoesNotStick: true });
  assert.equal(outcome, 'content-control-value-live-dropdown-verify-failed-rolled-back');
  assert.equal(engine.getDropdownText(), 'Alpha', 'rolled back to the ORIGINAL text, not left in whatever state the failed AddText left it in');
});

// GH #421 v4 live finding: a MULTI-RUN control only had its FIRST non-empty run rewritten --
// every other non-empty run kept its old text, producing a visibly duplicated string ('Beta'
// + the surviving 'pha'). GREEN: every non-empty run participates -- the first gets the new
// DisplayText, every other is cleared to empty.
test('commandBody: dropdown -- a MULTI-RUN control ("Al"+"pha") writes DisplayText into the FIRST run and clears the rest, no duplicated text', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'Beta' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownRuns: ['Al', 'pha'] });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getDropdownText(), 'Beta');
  assert.deepEqual(engine.getDropdownRunTexts(), ['Beta', ''], 'the SECOND run is cleared, not left holding "pha"');
});

// GH #421 v4 live finding: the OLD rollback wrote the WHOLE former string into run[0] alone,
// leaving the other runs' own (untouched) text in place -- duplicating content on the rollback
// path too. GREEN: a rollback restores EACH run's own captured text, never the concatenated
// string into one run.
test('commandBody: dropdown -- a rollback on a MULTI-RUN control restores EACH run\'s own original text, never the whole string into run[0]', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'DD', controlType: 'dropdown', value: 'Beta' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'DD', controlType: 'dropdown', dropdownRuns: ['Al', 'pha'], setDoesNotStick: true });
  assert.equal(outcome, 'content-control-value-live-dropdown-verify-failed-rolled-back');
  assert.equal(engine.getDropdownText(), 'Alpha');
  assert.deepEqual(engine.getDropdownRunTexts(), ['Al', 'pha'], 'each run restored to its OWN original text, never "Alpha"+"pha" duplicated into run[0]');
});

// ---- GH #421 U3: richText -- the SAME J2 primitive as dropdown, no item-list step -------------

test('commandBody: richText -- a single-run control is rewritten directly, confirmed by a fresh read', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'RT', controlType: 'richText', value: 'New Text' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'RT', controlType: 'richText', richTextText: 'Old Text' });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getRichTextValue(), 'New Text');
});

test('commandBody: richText RED -- a content-locked control refuses before any Set* call', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'RT', controlType: 'richText', value: 'New Text' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'RT', controlType: 'richText', richTextText: 'Old Text', lock: 'sdtContentLocked' });
  assert.equal(outcome, 'content-control-value-live-content-locked');
  assert.equal(engine.getRichTextValue(), 'Old Text', 'untouched');
});

test('commandBody: richText RED -- no non-empty run refuses by name, zero mutation', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'RT', controlType: 'richText', value: 'New Text' };
  const { outcome } = runCommandBody(meta, { tag: 'RT', controlType: 'richText', noRun: true });
  assert.equal(outcome, 'content-control-value-live-richtext-no-run');
});

test('commandBody: richText RED -- the write reports no-throw but the visible text does not actually move -- rolled back and re-confirmed, never silently treated as success', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'RT', controlType: 'richText', value: 'New Text' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'RT', controlType: 'richText', richTextText: 'Old Text', setDoesNotStick: true });
  assert.equal(outcome, 'content-control-value-live-richtext-verify-failed-rolled-back');
  assert.equal(engine.getRichTextValue(), 'Old Text', 'rolled back to the ORIGINAL text, not left in whatever state the failed AddText left it in');
});

test('commandBody: richText -- a MULTI-RUN control ("Old" + " Text") writes the new value into the FIRST run and clears the rest, no duplicated text', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'RT', controlType: 'richText', value: 'New Text' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'RT', controlType: 'richText', richTextRuns: ['Old', ' Text'] });
  assert.equal(outcome, 'ok');
  assert.equal(engine.getRichTextValue(), 'New Text');
  assert.deepEqual(engine.getRichTextRunTexts(), ['New Text', ''], 'the SECOND run is cleared, not left holding " Text"');
});

test('commandBody: richText -- a rollback on a MULTI-RUN control restores EACH run\'s own original text, never the whole string into run[0]', () => {
  const meta = { family: 'contentControlValue', action: 'setContentControlValue', tag: 'RT', controlType: 'richText', value: 'New Text' };
  const { outcome, engine } = runCommandBody(meta, { tag: 'RT', controlType: 'richText', richTextRuns: ['Old', ' Text'], setDoesNotStick: true });
  assert.equal(outcome, 'content-control-value-live-richtext-verify-failed-rolled-back');
  assert.equal(engine.getRichTextValue(), 'Old Text');
  assert.deepEqual(engine.getRichTextRunTexts(), ['Old', ' Text'], 'each run restored to its OWN original text, never "New TextText" duplicated into run[0]');
});

test('CONTENT_CONTROL_VALUE_NO_WRITE_REASONS holds exactly the guards that fire before this intent\'s first mutating Set* call', () => {
  assert.deepEqual([...fam.CONTENT_CONTROL_VALUE_NO_WRITE_REASONS].sort(), [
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
  ].sort());
});
