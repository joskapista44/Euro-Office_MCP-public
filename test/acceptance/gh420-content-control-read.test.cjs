'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { readContentControlsInto } = require('../../src/drivers/eurooffice/docx-content-controls-read.cjs');
const { OPERATIONS, STATUS, DOCX_PROJECTIONS } = require('../../src/server/read-tools.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

/**
 * GH #420 U2: read_content_controls -- offline coverage. The driver function
 * (readContentControlsInto) is run here against SCRIPTED control stand-ins, never a real DS;
 * the inventory pass-through (contentControlRowOf) and the read-tools dispatch wiring
 * (DOCX_PROJECTIONS.read_content_controls + the OPERATIONS.docx registration) are exercised
 * through the real pipeline functions on a fake document, following the gh268b pattern.
 */

const run = doc => { const info = {}; readContentControlsInto(doc, info); return info.contentControls; };

test('readContentControlsInto: a checkbox is detected via IsCheckBoxChecked() succeeding (never a separate is-a-checkbox getter)', () => {
  const c = {
    GetTag: () => 'cb1', GetAlias: () => 'Checkbox One', GetLock: () => 'unlocked', GetClassType: () => 'inlineLvlSdt',
    IsCheckBoxChecked: () => true,
    IsDropDownList: () => { throw new Error('must be a checkbox or dropdown'); },
    GetDate: () => { throw new Error('must be a date picker'); },
    GetParentParagraph: () => ({ GetText: () => 'parent text\r\n' }),
  };
  const [row] = run({ GetAllContentControls: () => [c] });
  // GH #420 U2 round 16: `text` is only computed for richText inline controls (a NEW per-
  // control field, read_content_controls' own public contract) -- null here, same null-fallback
  // every other typed field already carries for the WRONG type.
  assert.deepEqual(row, { tag: 'cb1', alias: 'Checkbox One', lock: 'unlocked', classType: 'inlineLvlSdt', type: 'checkbox', checkboxChecked: true, dropdownItems: null, dropdownSelectedValue: null, dateIso: null, text: null, paragraph: 'parent text', blockPosition: null });
});

test('readContentControlsInto: a dropdown is detected via IsDropDownList() -- checked BEFORE date, since IsCheckBoxChecked already ruled out checkbox; dropdownItems reads the measured GetListPr().ListItems shape', () => {
  const c = {
    GetTag: () => 'dd1', GetAlias: () => null, GetLock: () => null, GetClassType: () => 'blockLvlSdt',
    IsCheckBoxChecked: () => { throw new Error('must be a checkbox'); },
    IsDropDownList: () => true,
    GetDate: () => { throw new Error('must be a date picker'); },
    GetPosInParent: () => 9,
    // GH #420 U2 round 2 LIVE, prod /7: the measured shape of GetDropdownList().GetListPr().
    GetDropdownList: () => ({ GetListPr: () => ({ ListItems: [{ DisplayText: 'Alpha', Value: 'alpha' }, { DisplayText: 'Beta', Value: 'beta' }], LastValue: -1 }) }),
  };
  const [row] = run({ GetAllContentControls: () => [c] });
  assert.equal(row.type, 'dropdown');
  assert.deepEqual(row.dropdownItems, [{ displayText: 'Alpha', value: 'alpha' }, { displayText: 'Beta', value: 'beta' }]);
  // GH #421 round 2: now confirmed and wired -- the selected item is the one whose own
  // DisplayText matches the control's OWN visible text (GetRange().GetText()). This fixture is
  // BLOCK-level (classType blockLvlSdt), and that read is scoped to inline controls only (the
  // SAME scope `text` above already carries), so there is genuinely no text to match against --
  // the SAME named reason an inline dropdown with no matching item would report, never null.
  assert.equal(row.dropdownSelectedValue, 'UNOBSERVABLE:dropdown-text-matches-no-item', 'never null, never a guessed value -- no control text was available to match against an item');
  // GH #420 U2 LIVE, prod /7: GetPosInParent() measured a plain number -- read directly.
  assert.equal(row.blockPosition, 9);
  assert.equal(row.checkboxChecked, null);
  assert.equal(row.paragraph, null, 'a block-level control never gets GetParentParagraph pulled');
});

test('readContentControlsInto: dropdownItems gaps are named on the field alone -- missing GetDropdownList, missing GetListPr, a non-array ListItems, and a throw each get their own reason; never attempted for a non-dropdown', () => {
  const base = { GetTag: () => 'x', GetClassType: () => 'blockLvlSdt', IsCheckBoxChecked: () => { throw new Error('nope'); }, GetDate: () => { throw new Error('nope'); } };
  const noMethod = { ...base, IsDropDownList: () => true };
  const noListPr = { ...base, IsDropDownList: () => true, GetDropdownList: () => ({}) };
  const badItems = { ...base, IsDropDownList: () => true, GetDropdownList: () => ({ GetListPr: () => ({ ListItems: 'not-an-array' }) }) };
  const throwing = { ...base, IsDropDownList: () => true, GetDropdownList: () => { throw new Error('boom'); } };
  const notDropdown = { ...base, IsDropDownList: () => false, GetDropdownList: () => ({ GetListPr: () => ({ ListItems: [] }) }) };
  const [r0, r1, r2, r3, r4] = run({ GetAllContentControls: () => [noMethod, noListPr, badItems, throwing, notDropdown] });
  assert.equal(r0.dropdownItems, 'UNOBSERVABLE:no-GetDropdownList');
  assert.equal(r1.dropdownItems, 'UNOBSERVABLE:no-GetListPr');
  assert.match(r2.dropdownItems, /^UNOBSERVABLE:GetListPr-ListItems-not-an-array/);
  assert.match(r3.dropdownItems, /^UNOBSERVABLE:boom/);
  assert.equal(r4.dropdownItems, null, 'IsDropDownList() false -- never attempted, never guessed');
});

test('readContentControlsInto: GetPosInParent gaps are named on the field alone -- missing method, a throw, and a non-number return each get their own reason', () => {
  const noMethod = { GetTag: () => 'b1', GetClassType: () => 'blockLvlSdt', IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => false, GetDate: () => { throw new Error('nope'); } };
  const throwing = { ...noMethod, GetTag: () => 'b2', GetPosInParent: () => { throw new Error('boom'); } };
  const wrongType = { ...noMethod, GetTag: () => 'b3', GetPosInParent: () => '9' };
  const [r0, r1, r2] = run({ GetAllContentControls: () => [noMethod, throwing, wrongType] });
  assert.equal(r0.blockPosition, 'UNOBSERVABLE:no-GetPosInParent');
  assert.match(r1.blockPosition, /^UNOBSERVABLE:boom/);
  assert.equal(r2.blockPosition, 'UNOBSERVABLE:GetPosInParent-returned-string', 'never silently coerced, never guessed');
});

test('readContentControlsInto: a date picker is detected via GetDate()+toISOString, only tried once checkbox/dropdown are both ruled out', () => {
  const c = {
    GetTag: () => 'dp1', GetAlias: () => 'Date', GetLock: () => null, GetClassType: () => 'inlineLvlSdt',
    IsCheckBoxChecked: () => { throw new Error('must be a checkbox'); },
    IsDropDownList: () => false,
    GetDate: () => new Date('2026-11-13T00:00:00.000Z'),
    GetParentParagraph: () => ({ GetText: () => 'd' }),
  };
  const [row] = run({ GetAllContentControls: () => [c] });
  assert.equal(row.type, 'date');
  assert.equal(row.dateIso, '2026-11-13T00:00:00.000Z');
  assert.equal(row.checkboxChecked, null);
  assert.equal(row.dropdownSelectedValue, null, 'not a dropdown -- null, not UNOBSERVABLE');
});

test('readContentControlsInto: rich-text falls back by classType (block vs inline) when none of the three typed probes match', () => {
  const block = { GetTag: () => 'rt-block', GetAlias: null, GetLock: null, GetClassType: () => 'blockLvlSdt', IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => false, GetDate: () => { throw new Error('nope'); } };
  const inline = { GetTag: () => 'rt-inline', GetAlias: null, GetLock: null, GetClassType: () => 'inlineLvlSdt', IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => false, GetDate: () => { throw new Error('nope'); }, GetParentParagraph: () => ({ GetText: () => 'p' }) };
  const [b, i] = run({ GetAllContentControls: () => [block, inline] });
  assert.equal(b.type, 'block');
  assert.equal(b.blockPosition, 'UNOBSERVABLE:no-GetPosInParent', 'this fixture never set GetPosInParent -- the dedicated test above covers the measured number');
  assert.equal(i.type, 'richText');
  assert.equal(i.paragraph, 'p');
  // GetAlias/GetLock were plain null fields, not functions -- never called, never guessed
  assert.equal(b.alias, null); assert.equal(i.lock, null);
});

test('readContentControlsInto (round 16): a rich-text inline control\'s OWN text is read via GetRange() with no arguments -- the SAME measured accessor paragraph-lookup.cjs\'s own inlineSdtContentRangeOf already uses; a BLOCK-level control never gets this field at all (null, not attempted)', () => {
  const inline = {
    GetTag: () => 'rt1', GetAlias: null, GetLock: null, GetClassType: () => 'inlineLvlSdt',
    IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => false, GetDate: () => { throw new Error('nope'); },
    GetParentParagraph: () => ({ GetText: () => 'prefix rt-own-text suffix' }),
    GetRange: () => ({ GetText: () => 'rt-own-text' }),
  };
  const block = {
    GetTag: () => 'rt-block', GetAlias: null, GetLock: null, GetClassType: () => 'blockLvlSdt',
    IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => false, GetDate: () => { throw new Error('nope'); },
    GetRange: () => ({ GetText: () => 'SHOULD NEVER BE READ for a block-level control' }),
  };
  const [i, b] = run({ GetAllContentControls: () => [inline, block] });
  assert.equal(i.text, 'rt-own-text', 'the control\'s OWN text, NOT the containing paragraph\'s (which also carries the prefix/suffix)');
  assert.equal(i.paragraph, 'prefix rt-own-text suffix');
  assert.equal(b.text, null, 'block-level is never read for `text` -- scoped to richText inline controls only');
});

// GH #421 round 2: dropdownSelectedValue is now wired -- the item whose own DisplayText EXACTLY
// equals the control's own visible text (the SAME GetRange() read `text` above uses, now also
// scoped to dropdown). Never GetListPr()'s own LastValue (round 1's own finding: unconfirmed).
test('readContentControlsInto (round 2): dropdownSelectedValue is the item whose DisplayText matches the control\'s OWN visible text; reports the item\'s Value, falling back to its DisplayText when Value is empty; no match is named, never null', () => {
  const dd = (visibleText, items) => ({
    GetTag: () => 'dd', GetAlias: null, GetLock: null, GetClassType: () => 'inlineLvlSdt',
    IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => true, GetDate: () => { throw new Error('nope'); },
    GetDropdownList: () => ({ GetListPr: () => ({ ListItems: items }) }),
    GetRange: () => ({ GetText: () => visibleText }),
  });
  const items = [{ DisplayText: 'Alpha', Value: 'alpha' }, { DisplayText: 'Beta', Value: 'beta' }];
  const [matched] = run({ GetAllContentControls: () => [dd('Beta', items)] });
  assert.equal(matched.dropdownSelectedValue, 'beta');

  const [noMatch] = run({ GetAllContentControls: () => [dd('Gamma', items)] });
  assert.equal(noMatch.dropdownSelectedValue, 'UNOBSERVABLE:dropdown-text-matches-no-item');

  // an item whose own Value is empty falls back to its DisplayText -- the SAME either-shape the
  // write side (set_content_control_value) accepts, so a write-then-read round trip agrees.
  const noValueItems = [{ DisplayText: 'OnlyLabel', Value: '' }];
  const [fallback] = run({ GetAllContentControls: () => [dd('OnlyLabel', noValueItems)] });
  assert.equal(fallback.dropdownSelectedValue, 'OnlyLabel');
});

test('readContentControlsInto (round 16): `text` is NAMED UNOBSERVABLE on a missing GetRange, a null range, or a throw -- never guessed, never left undefined', () => {
  // IsCheckBoxChecked/IsDropDownList/GetDate must all THROW (never just return a falsy value --
  // IsCheckBoxChecked() succeeding with `false` means "a checkbox, unchecked", the SAME type
  // probe convention this file's other richText fixtures already follow), so `type` correctly
  // falls through to 'richText' and the new `text` computation actually runs.
  const noGetRange = { GetTag: () => 'a', GetAlias: null, GetLock: null, GetClassType: () => 'inlineLvlSdt', IsCheckBoxChecked: () => { throw new Error('nope'); }, IsDropDownList: () => false, GetDate: () => { throw new Error('nope'); }, GetParentParagraph: () => ({ GetText: () => 'p' }) };
  const nullRange = { ...noGetRange, GetTag: () => 'b', GetRange: () => null };
  const throwingRange = { ...noGetRange, GetTag: () => 'c', GetRange: () => { throw new Error('boom'); } };
  const [a, b2, c] = run({ GetAllContentControls: () => [noGetRange, nullRange, throwingRange] });
  assert.equal(a.text, 'UNOBSERVABLE:no-GetRange');
  assert.equal(b2.text, 'UNOBSERVABLE:no-range-returned');
  assert.match(c.text, /^UNOBSERVABLE:/);
});

test('readContentControlsInto: a throwing/missing getter on one control is NAMED UNOBSERVABLE on that field only, never crashes the whole list', () => {
  const broken = { GetTag: () => { throw new Error('boom'); }, GetAlias: () => 'ok', GetClassType: () => { throw new Error('also boom'); }, IsCheckBoxChecked: () => false, IsDropDownList: () => false, GetDate: () => null };
  const noMethods = {};
  const parentThrows = { GetTag: () => 't', GetClassType: () => 'inlineLvlSdt', IsCheckBoxChecked: () => false, IsDropDownList: () => false, GetDate: () => null, GetParentParagraph: () => { throw new Error('no parent'); } };
  const [r0, r1, r2] = run({ GetAllContentControls: () => [broken, noMethods, parentThrows] });
  assert.match(r0.tag, /^UNOBSERVABLE:/); assert.equal(r0.alias, 'ok'); assert.match(r0.classType, /^UNOBSERVABLE:/);
  assert.equal(r1.tag, null); assert.equal(r1.type, 'richText', 'no GetClassType at all -> falls through to the richText default');
  assert.match(r2.paragraph, /^UNOBSERVABLE:/);
});

test('readContentControlsInto: no controls -> an empty list, not a gap; a missing/throwing GetAllContentControls -> a named whole-list gap', () => {
  assert.deepEqual(run({ GetAllContentControls: () => [] }), []);
  const info1 = {}; readContentControlsInto({}, info1); assert.equal(info1.contentControls, 'UNOBSERVABLE:no-GetAllContentControls');
  const info2 = {}; readContentControlsInto({ GetAllContentControls: () => { throw new Error('dead'); } }, info2); assert.match(info2.contentControls, /^UNOBSERVABLE:/);
  const info3 = {}; readContentControlsInto(null, info3); assert.equal(info3.contentControls, 'UNOBSERVABLE:no-GetAllContentControls');
});

const payloadWith = document => ({ html: '<p></p>', document });

test('inventory.cjs normalizeInventory: contentControlRowOf passes every field through as a primitive or string; a wrong-typed field becomes null, never guessed', () => {
  const document = { contentControls: [
    { tag: 't1', alias: 'a1', lock: 'unlocked', classType: 'inlineLvlSdt', type: 'checkbox', checkboxChecked: true, dropdownItems: null, dropdownSelectedValue: null, dateIso: null, paragraph: 'p', blockPosition: null },
    // GH #420 U2: blockPosition:7 is a VALID measured number here (GetPosInParent() LIVE)
    // -- it must pass through unchanged, not be coerced to null by a string-only shape.
    // dropdownItems is the measured array shape; its own elements get re-shaped (DisplayText/Value
    // style names are never accepted verbatim -- 7 (a number, not an object) becomes {null,null}).
    // GH #420 U2 round 16: `text: 99` is a wrong-typed (number, not string) field -- the SAME
    // null-fallback as every other field here, never guessed into a coerced string.
    { tag: 42, alias: {}, lock: [], classType: null, type: null, checkboxChecked: 'UNOBSERVABLE:x', dropdownItems: [{ displayText: 'A', value: 'a' }, 7], dropdownSelectedValue: 5, dateIso: false, text: 99, paragraph: null, blockPosition: 7 },
    // the actual wrong-type case: a non-number, non-string blockPosition (never produced by the
    // driver itself, but this layer's own null-fallback is tested on the shape, not the source);
    // dropdownItems: {} (not an array, not a string) -> null, same null-fallback.
    { tag: 't3', alias: null, lock: null, classType: 'blockLvlSdt', type: 'block', checkboxChecked: null, dropdownItems: {}, dropdownSelectedValue: null, dateIso: null, paragraph: null, blockPosition: {} },
    // an UNOBSERVABLE string for dropdownItems passes through unchanged, same as every other field.
    { tag: 't4', alias: null, lock: null, classType: 'blockLvlSdt', type: 'dropdown', checkboxChecked: null, dropdownItems: 'UNOBSERVABLE:no-GetDropdownList', dropdownSelectedValue: null, dateIso: null, paragraph: null, blockPosition: null },
  ] };
  const inv = normalizeInventory(payloadWith(document));
  assert.deepEqual(inv.document.contentControls[0], { tag: 't1', alias: 'a1', lock: 'unlocked', classType: 'inlineLvlSdt', type: 'checkbox', checkboxChecked: true, dropdownItems: null, dropdownSelectedValue: null, dateIso: null, text: null, paragraph: 'p', blockPosition: null });
  assert.deepEqual(inv.document.contentControls[1], { tag: null, alias: null, lock: null, classType: null, type: null, checkboxChecked: 'UNOBSERVABLE:x', dropdownItems: [{ displayText: 'A', value: 'a' }, { displayText: null, value: null }], dropdownSelectedValue: null, dateIso: null, text: null, paragraph: null, blockPosition: 7 });
  assert.deepEqual(inv.document.contentControls[2], { tag: 't3', alias: null, lock: null, classType: 'blockLvlSdt', type: 'block', checkboxChecked: null, dropdownItems: null, dropdownSelectedValue: null, dateIso: null, text: null, paragraph: null, blockPosition: null });
  assert.deepEqual(inv.document.contentControls[3], { tag: 't4', alias: null, lock: null, classType: 'blockLvlSdt', type: 'dropdown', checkboxChecked: null, dropdownItems: 'UNOBSERVABLE:no-GetDropdownList', dropdownSelectedValue: null, dateIso: null, text: null, paragraph: null, blockPosition: null });
});

test('inventory.cjs normalizeInventory: a whole-list string gap passes through unchanged; neither array nor string -> UNOBSERVABLE:unread', () => {
  assert.equal(normalizeInventory(payloadWith({ contentControls: 'UNOBSERVABLE:no-GetAllContentControls' })).document.contentControls, 'UNOBSERVABLE:no-GetAllContentControls');
  assert.equal(normalizeInventory(payloadWith({})).document.contentControls, 'UNOBSERVABLE:unread');
  assert.equal(normalizeInventory(payloadWith({ contentControls: null })).document.contentControls, 'UNOBSERVABLE:unread');
});

test('read-tools.cjs: read_content_controls is registered in OPERATIONS.docx as ACCEPTED (GH #420 U2 round 3: the field shapes are measured, PARTIAL -> ACCEPTED so the dispatch wiring itself can actually run) and wired into DOCX_PROJECTIONS', () => {
  const op = OPERATIONS.docx.read_content_controls;
  assert.ok(op, 'read_content_controls must be registered');
  assert.equal(op.status, STATUS.ACCEPTED);
  assert.deepEqual(op.args, {}, 'ACCEPTED entries carry an args map, matching the house convention (e.g. read_images)');
  assert.equal(typeof DOCX_PROJECTIONS.read_content_controls, 'function');
});

test('read-tools.cjs: DOCX_PROJECTIONS.read_content_controls is a thin pass-through of inv.document.contentControls, with scope and the gap/null convention', () => {
  const proj = DOCX_PROJECTIONS.read_content_controls;
  const rows = [{ tag: 't', alias: null, lock: null, classType: 'inlineLvlSdt', type: 'richText', checkboxChecked: null, dropdownItems: null, dropdownSelectedValue: null, dateIso: null, paragraph: 'p', blockPosition: null }];
  const ok = proj({ document: { contentControls: rows } });
  assert.deepEqual(ok.contentControls, rows);
  assert.equal(typeof ok.scope, 'string');
  const gap = proj({ document: { contentControls: 'UNOBSERVABLE:no-GetAllContentControls' } });
  assert.equal(gap.contentControls, null);
  assert.equal(gap.gap, 'UNOBSERVABLE:no-GetAllContentControls');
  const noDoc = proj({ document: null });
  assert.equal(noDoc.contentControls, null);
  assert.equal(noDoc.gap, 'UNOBSERVABLE:unread');
});
