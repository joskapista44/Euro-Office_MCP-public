'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const runtime = require('../../src/core/runtime-identity.cjs');
const { internalGateOf } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #378 U2b-2 review fix (point 2): /6 = /5 + docx.hyperlink.remove.write/v1, and
 * test/static/docx-gh378-hyperlink-remove-bridge-handler.test.cjs already proves every OTHER /5
 * capability (including every WRITE handler) is byte-identical on /6 -- B18 (numbering-remove WRITE),
 * B21 (section-variant READ), GH #292 S4 (style next/link WRITE) and GH #293 L7 (list members READ +
 * list detach WRITE) are therefore widened to [/5, /6] too (core/runtime-identity.cjs), not left /5-
 * only: a /5 -> /6 live DS apply would otherwise FAIL_CLOSED all four the moment the handshake answers
 * /6, the SAME outage class the XLSX /18 and /21 widenings exist to avoid.
 *
 * This file is the single, direct proof: /6 carries all five gates (the four pre-existing + GH #378's
 * own) true; /5 carries the four pre-existing true and its own false; every retired word revision
 * (/1 through /4) carries none.
 */

const WORD5 = runtime.RUNTIMES.docx; // { documentServerVersion: '9.3.5', patchVersion: '.../5' }
const WORD6 = runtime.DOCX_RUNTIME_6;
const WORD5_ID = runtime.runtimeIdOf(WORD5);
const WORD6_ID = runtime.runtimeIdOf(WORD6);
// GH #428 B6 (compatibility-only release): /7 widens these same five lists onto a THIRD entry --
// the assertions below now check [/5, /6, /7], not [/5, /6] (docx-gh428-bridge-runtime-widen.test.cjs
// is the direct proof for /7's own new capability, GH #428 B7); /7's own new capability is out of
// THIS file's own scope (it tests the /5 -> /6 transition), kept here only so this file does not
// assert something false about the CURRENT list contents.
const WORD7_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_7);
// GH #470 (card comment #ref, LIVE finding on the the production host rev8-candidate): /8 widens these same
// five lists onto a FOURTH entry, on the SAME byte-identity warrant (build-rev8.py's additive
// substitution; docx-gh470-runtime8-capability-widening.test.cjs is the direct proof). Out of
// THIS file's own scope, kept here only so it does not assert something false about the list.
const WORD8_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_8);
// GH #486 U2a (rev9-candidate): /9 widens EVERY
// pre-existing docx capability list (not just this one) onto a FIFTH entry -- a difflib opcode
// diff against the rev8 input confirms every handler OTHER than hyperlink-remove's own is
// byte-identical (docx-gh486-u2a-field-hyperlink-remove-bridge-handler.test.cjs is the direct proof
// for the NEW field-removal coverage THIS capability's own handler gains on /9). Out of THIS
// file's own scope, kept here only so it does not assert something false about the list.
const WORD9_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_9);
// GH #485 U3 Unit C (rev10-candidate): /10 widens EVERY pre-existing docx capability list
// (not just this one) onto a SIXTH entry -- build-rev10.py's own substitution is scoped to the
// manifest-append + helper-prepend only, so every handler OTHER than the new group-child-image
// one is byte-identical. Out of THIS file's own scope, kept here only so it does not assert
// something false about the list.
const WORD10_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_10);
// GH #488 (rev11-candidate): /11 widens EVERY pre-existing docx capability list (not just this
// one) onto a SEVENTH entry -- build-rev11.py's own additive-substitution construction proves
// every handler OTHER than the four new (a)/(b)/(c)/(d) ones is byte-identical. Out of THIS
// file's own scope, kept here only so it does not assert something false about the list.
const WORD11_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_11);
// GH #443 U2 (rev12-candidate): /12 widens EVERY pre-existing docx capability list (not just
// this one) onto an EIGHTH entry -- build-rev12.py's own additive-substitution construction
// proves every handler OTHER than the new docx.shape.lineEnds.write/v1 one is byte-identical.
// Out of THIS file's own scope, kept here only so it does not assert something false about the list.
const WORD12_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_12);
// GH #453 "B" (rev13-candidate): /13 widens EVERY pre-existing docx capability list (not just
// this one) onto a NINTH entry -- build-rev13.py's own additive-substitution construction proves
// every handler OTHER than the new docx.chart.lineChart.showMarker.write/v1 one is byte-identical.
// Out of THIS file's own scope, kept here only so it does not assert something false about the list.
const WORD13_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_13);
// GH #424 WRITE (rev14-candidate): /14 widens EVERY pre-existing docx capability list (not just
// this one) onto a TENTH entry -- build-rev14.py's own additive-substitution construction proves
// every handler OTHER than the new docx.section.pageNumbering.write/v1 one is byte-identical.
// Out of THIS file's own scope, kept here only so it does not assert something false about the list.
const WORD14_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_14);
// GH #422 U7 (rev15-candidate): /15 widens EVERY pre-existing docx capability list onto an ELEVENTH entry -- build-rev15.py's own additive-substitution construction proves every handler OTHER than the new docx.paragraph.fieldSpans.read/v1 one is byte-identical.
const WORD15_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_15);
const WORD16_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_16); // GH #453 C U2: /16 = /15 + the axisScale / barGap writes
const WORD17_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_17); // GH #441 U-AF2: /17 = /16 + the textbox autofit write
const WORD18_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_18); // GH #453 D U2: /18 = /17 + the chart data write
const WORD19_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_19); // GH #507 U19: /19 = /18 + the next/link clear write (+ the GH #508 numbering fix, unrelated to this list)
const RETIRED = ['1', '2', '3', '4'].map(n => `9.3.5|euro-office-bridge-word-v1/9.3.5.0/${n}`);
const GATE_KEYS = ['numberingRemoveBridge', 'sectionVariant', 'styleNextLinkBridge', 'listScopeBridge'];

test('the four pre-existing capability-specific lists each carry [/5, /6, /7, /8, /9, /10], frozen, in that order', () => {
  for (const [name, entries] of [
    ['DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS', runtime.DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS],
    ['DOCX_B21_BRIDGE_READ_RUNTIME_IDS', runtime.DOCX_B21_BRIDGE_READ_RUNTIME_IDS],
    ['DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS', runtime.DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS],
    ['DOCX_GH293L7_BRIDGE_RUNTIME_IDS', runtime.DOCX_GH293L7_BRIDGE_RUNTIME_IDS],
  ]) {
    assert.deepEqual([...entries], [WORD5_ID, WORD6_ID, WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID], name);
    assert.ok(Object.isFrozen(entries), `${name} frozen`);
  }
});

test('the GH #378 U2b-2 capability-specific list widened to [/6, /7, /8, /9, /10] -- it stays OFF /5 (the capability does not exist there)', () => {
  assert.deepEqual([...runtime.DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS], [WORD6_ID, WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID]);
});

test('word /6, /7, /8, /9 and /10 carry all four pre-existing gates true, PLUS the GH #378 one; word /5 carries the four, but not that one', () => {
  const g5 = internalGateOf(WORD5_ID);
  const g6 = internalGateOf(WORD6_ID);
  const g7 = internalGateOf(WORD7_ID);
  const g8 = internalGateOf(WORD8_ID);
  const g9 = internalGateOf(WORD9_ID);
  const g10 = internalGateOf(WORD10_ID);
  assert.deepEqual(GATE_KEYS.map(k => g5[k]), [true, true, true, true], JSON.stringify(g5));
  assert.equal(g5.hyperlinkRemoveBridge, false, 'word /5 does not carry docx.hyperlink.remove.write/v1');
  assert.deepEqual(GATE_KEYS.map(k => g6[k]), [true, true, true, true], JSON.stringify(g6));
  assert.equal(g6.hyperlinkRemoveBridge, true, 'word /6 carries docx.hyperlink.remove.write/v1');
  assert.deepEqual(GATE_KEYS.map(k => g7[k]), [true, true, true, true], JSON.stringify(g7));
  assert.equal(g7.hyperlinkRemoveBridge, true, 'word /7 carries docx.hyperlink.remove.write/v1 too, on the SAME widening');
  assert.deepEqual(GATE_KEYS.map(k => g8[k]), [true, true, true, true], JSON.stringify(g8));
  assert.equal(g8.hyperlinkRemoveBridge, true, 'word /8 carries docx.hyperlink.remove.write/v1 too, on the SAME widening');
  assert.deepEqual(GATE_KEYS.map(k => g9[k]), [true, true, true, true], JSON.stringify(g9));
  assert.equal(g9.hyperlinkRemoveBridge, true, 'word /9 carries docx.hyperlink.remove.write/v1 too, on the SAME widening (GH #486 U2a extends the handler, not a new capability)');
  assert.deepEqual(GATE_KEYS.map(k => g10[k]), [true, true, true, true], JSON.stringify(g10));
  assert.equal(g10.hyperlinkRemoveBridge, true, 'word /10 carries docx.hyperlink.remove.write/v1 too, on the SAME widening (GH #485 U3 Unit C adds a new capability, not a change to this one)');
});

test('NEGATIVE CONTROL: every retired word revision (/1 through /4) carries NONE of the four, and not the GH #378 one either', () => {
  for (const id of RETIRED) {
    const g = internalGateOf(id);
    assert.deepEqual(GATE_KEYS.map(k => g[k]), [false, false, false, false], id);
    assert.equal(g.hyperlinkRemoveBridge, false, id);
  }
});

test('the GENERAL accepted docx list is the SAME four entries, same order, plus GH #486 U2a\'s /9 and GH #485 U3 Unit C\'s /10', () => {
  assert.deepEqual([...runtime.ACCEPTED_RUNTIMES.docx].map(runtime.runtimeIdOf), [WORD5_ID, WORD6_ID, WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID]);
  assert.deepEqual([...runtime.DOCX_RUNTIME_IDS], [WORD5_ID, WORD6_ID, WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID]);
});
