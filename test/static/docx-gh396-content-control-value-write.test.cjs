'use strict';

/**
 * GH #396 U2: offline-only checks on test/live/docx-gh396-content-control-value-write.live.cjs --
 * the file itself needs a real DS session and is NOT run here. This is a RAW-BUILDER PROBE (no
 * docx_execute_task), the same discipline as GH #394 -- every generated round body is checked for
 * syntax (vm.Script) and for the exact literal embedded (RED: a JSON-encoded value must never
 * collapse to the bare string "null"/"false", and the dropdown value must be embedded verbatim,
 * never its display text).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh396-content-control-value-write.live.cjs';
const skip = needsPrivate('test/live/docx-gh396-content-control-value-write.live.cjs');

test('extraSetupBody / every round-body generator is syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.extraSetupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.checkboxWriteBody('T1', true)}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.checkboxWriteBody('T1', false)}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.dropdownWriteBody('T2', 'beta')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.dateWriteBody('T3', '2027-01-01T00:00:00.000Z')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.richTextWriteBody('T4', 'new text')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.richTextWriteTwiceBody('T4', 'new text')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.duplicateTagReadBody('T5')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.redControlBody('ZZZ', 'T2', 'ZZZ-value')}})`));
});

test('checkboxWriteBody embeds the exact boolean literal, never the string "true"/"false"', { skip }, () => {
  const h = require(HARNESS);
  const bodyTrue = h.checkboxWriteBody('GH396CHECKBOX_TAG', true);
  assert.match(bodyTrue, /GetContentControlsByTag\("GH396CHECKBOX_TAG"\)/);
  assert.match(bodyTrue, /c\.SetCheckBoxChecked\(true\)/);
  assert.doesNotMatch(bodyTrue, /SetCheckBoxChecked\("true"\)/, 'RED: a JSON-stringified boolean must stay a bare literal, not a quoted string');
  const bodyFalse = h.checkboxWriteBody('GH396CHECKBOX_TAG', false);
  assert.match(bodyFalse, /c\.SetCheckBoxChecked\(false\)/);
});

test('dropdownWriteBody embeds the ITEM VALUE verbatim (never the display text) -- the parameter name on the public API is misleading per U1', { skip }, () => {
  const h = require(HARNESS);
  const body = h.dropdownWriteBody('GH395DROPDOWN_TAG', 'beta');
  assert.match(body, /c\.SelectListItem\("beta"\)/);
  // NEG. KONTROLL: the display text ('Beta', capitalized) must NOT appear as the embedded argument --
  // this probe is testing the VALUE path, on purpose, per the U1 source finding (GetTextByValue).
  assert.doesNotMatch(body, /SelectListItem\("Beta"\)/);
});

test('dateWriteBody embeds a real Date(...) constructor call from the ISO string, not a bare string compare', { skip }, () => {
  const h = require(HARNESS);
  const body = h.dateWriteBody('GH396DATE_TAG', '2027-03-15T00:00:00.000Z');
  assert.match(body, /new Date\("2027-03-15T00:00:00\.000Z"\)/);
  assert.match(body, /c\.SetDate\(new Date\(/);
});

test('richTextWriteBody / richTextWriteTwiceBody: RemoveAllElements then AddText, twice only in the Twice variant', { skip }, () => {
  const h = require(HARNESS);
  const once = h.richTextWriteBody('T', 'hello');
  assert.equal((once.match(/RemoveAllElements\(\)/g) || []).length, 1);
  assert.equal((once.match(/AddText\("hello"\)/g) || []).length, 1);
  const twice = h.richTextWriteTwiceBody('T', 'hello');
  assert.equal((twice.match(/RemoveAllElements\(\)/g) || []).length, 2, 'the idempotence variant calls RemoveAllElements twice');
  assert.equal((twice.match(/AddText\("hello"\)/g) || []).length, 2, 'and AddText twice, with the SAME text both times');
});

test('redControlBody: a bogus tag AND a bogus dropdown value, both embedded exactly, never substituted by a real fixture value', { skip }, () => {
  const h = require(HARNESS);
  const body = h.redControlBody('ZZZ-tag-cannot-exist', 'GH395DROPDOWN_TAG', 'ZZZ-value-cannot-exist');
  assert.match(body, /GetContentControlsByTag\("ZZZ-tag-cannot-exist"\)/);
  assert.match(body, /GetContentControlsByTag\("GH395DROPDOWN_TAG"\)/);
  assert.match(body, /SelectListItem\("ZZZ-value-cannot-exist"\)/);
});

test('this card\'s own fixture constants are distinct from the #395 ones it reuses, no accidental tag collision', { skip }, () => {
  const h = require(HARNESS);
  const h395 = require('../live/docx-gh395-content-controls-boundary.live.cjs');
  const own = [h.P_DATE_TAG, h.P_CONTENTLOCKED_BASE, h.P_DUP_TAG, h.P_DUP_A_TEXT, h.P_DUP_B_TEXT];
  const reused = [h395.P_PLAIN_BASE, h395.P_CHECKBOX_TAG, h395.P_LOCKED_BASE, h395.P_WITNESS_BASE];
  for (const a of own) for (const b of reused) assert.notEqual(a, b);
  // and this card's OWN fixtures are pairwise distinct from each other too.
  assert.equal(new Set(own).size, own.length);
});
