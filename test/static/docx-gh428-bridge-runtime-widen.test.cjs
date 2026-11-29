'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const runtime = require('../../src/core/runtime-identity.cjs');
const { internalGateOf } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #428 B2: /7 = /6 + docx.document.protection.read/v1, and
 * test/static/docx-gh428-protection-bridge-handler.test.cjs already proves every OTHER /6 capability
 * (including every WRITE handler) is byte-identical on /7 -- B18 (numbering-remove WRITE), B21
 * (section-variant READ), GH #292 S4 (style next/link WRITE), GH #293 L7 (list members READ + list
 * detach WRITE) and GH #378 (hyperlink remove WRITE) are therefore widened to [/5, /6, /7] (or
 * [/6, /7] for GH #378, which never existed on /5) in core/runtime-identity.cjs, not left /6-only:
 * a /6 -> /7 live DS apply would otherwise FAIL_CLOSED all five the moment the handshake answers /7,
 * the SAME outage class the /5 -> /6 widening (docx-gh378-bridge-runtime-widen.test.cjs) exists to
 * avoid.
 *
 * This file is the single, direct proof: /7 carries all five gates true (the four pre-existing +
 * GH #378's own, the SAME GATE_KEYS the /5 -> /6 widening test already checks); the new capability's
 * OWN gate (`documentProtectionBridge`), wired into internalGateOf by GH #428 B3 (this unit's own
 * driver-side work), is checked separately below -- true on /7, false everywhere else.
 */

const WORD6_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_6);
const WORD7_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_7);
// GH #470 (card comment #ref, LIVE finding on the the production host rev8-candidate): /8 widened these same
// five lists AND the GH #428 list onto a further entry, on the SAME byte-identity warrant
// (build-rev8.py's additive substitution; docx-gh470-runtime8-capability-widening.test.cjs is the
// direct proof). /7 is therefore no longer the LAST entry in any of them -- it is the second-to-last.
const WORD8_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_8);
// GH #486 U2a: /9 widens EVERY pre-existing capability list below onto
// a further entry (build-rev9.py's substitution is scoped to the hyperlink-remove handler alone --
// a difflib opcode diff against the rev8 input confirms every other handler, including GH #428's
// own, is byte-identical), the SAME "widen every pre-existing list, not just the one being changed"
// discipline GH #470's own /8 widening (docx-gh470-runtime8-capability-widening.test.cjs) already
// established.
const WORD9_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_9);
// GH #485 U3 Unit C (rev10-candidate): /10 widens EVERY pre-existing capability list below onto a
// further entry (build-rev10.py's substitution is scoped to the new group-child-image handler
// alone), the SAME "widen every pre-existing list" discipline GH #470's /8 and GH #486 U2a's /9
// widenings already established.
const WORD10_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_10);
// GH #488 (rev11-candidate): /11 widens EVERY pre-existing capability list below onto a further
// entry (build-rev11.py's substitution is scoped to the four new capabilities alone), the SAME
// "widen every pre-existing list" discipline GH #470/#486 U2a/#485 U3's own widenings established.
const WORD11_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_11);
// GH #443 U2 (rev12-candidate): /12 widens EVERY pre-existing capability list below onto a
// further entry (build-rev12.py's substitution is scoped to the new docx.shape.lineEnds.write/v1
// handler alone), the SAME "widen every pre-existing list" discipline GH #470/#486 U2a/#485 U3/#488
// own widenings established.
const WORD12_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_12);
// GH #453 "B" (rev13-candidate): /13 widens EVERY pre-existing capability list below onto a
// further entry (build-rev13.py's substitution is scoped to the new
// docx.chart.lineChart.showMarker.write/v1 handler alone), the SAME "widen every pre-existing
// list" discipline every prior widening established.
const WORD13_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_13);
// GH #424 WRITE (rev14-candidate): /14 widens EVERY pre-existing capability list below onto a
// further entry (build-rev14.py's substitution is scoped to the new
// docx.section.pageNumbering.write/v1 handler alone), the SAME "widen every pre-existing list"
// discipline every prior widening established.
const WORD14_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_14);
// GH #422 U7 (rev15-candidate): /15 widens EVERY pre-existing docx capability list onto an ELEVENTH entry -- build-rev15.py's own additive-substitution construction proves every handler OTHER than the new docx.paragraph.fieldSpans.read/v1 one is byte-identical.
const WORD15_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_15);
const WORD16_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_16); // GH #453 C U2: /16 = /15 + the axisScale / barGap writes
const WORD17_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_17); // GH #441 U-AF2: /17 = /16 + the textbox autofit write
const WORD18_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_18); // GH #453 D U2: /18 = /17 + the chart data write
const WORD19_ID = runtime.runtimeIdOf(runtime.DOCX_RUNTIME_19); // GH #507 U19: /19 = /18 + the next/link clear write (+ the unrelated GH #508 numbering fix)
const RETIRED = ['1', '2', '3', '4'].map(n => `9.3.5|euro-office-bridge-word-v1/9.3.5.0/${n}`);
const GATE_KEYS = ['numberingRemoveBridge', 'sectionVariant', 'styleNextLinkBridge', 'listScopeBridge', 'hyperlinkRemoveBridge'];

test('the four pre-existing (pre-GH#378) capability-specific lists each carry /7, /8, /9, then (GH #485 U3 Unit C) /10, frozen', () => {
  for (const [name, entries] of [
    ['DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS', runtime.DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS],
    ['DOCX_B21_BRIDGE_READ_RUNTIME_IDS', runtime.DOCX_B21_BRIDGE_READ_RUNTIME_IDS],
    ['DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS', runtime.DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS],
    ['DOCX_GH293L7_BRIDGE_RUNTIME_IDS', runtime.DOCX_GH293L7_BRIDGE_RUNTIME_IDS],
  ]) {
    assert.deepEqual(entries.slice(-13), [WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID], name);
    assert.ok(Object.isFrozen(entries), `${name} frozen`);
  }
});

test('the GH #378 capability-specific list carries /7, then /8, /9, then (GH #485 U3 Unit C) /10, frozen', () => {
  assert.deepEqual(runtime.DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS.slice(-13), [WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID]);
  assert.ok(Object.isFrozen(runtime.DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS));
});

test('the GH #428 capability-specific list is [/7, /8, /9, /10] -- the brand-new capability did not widen onto /1../6 (it does not exist there), but GH #470, GH #486 U2a and GH #485 U3 Unit C widened it onto /8, /9 and /10', () => {
  assert.deepEqual([...runtime.DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS], [WORD7_ID, WORD8_ID, WORD9_ID, WORD10_ID, WORD11_ID, WORD12_ID, WORD13_ID, WORD14_ID, WORD15_ID, WORD16_ID, WORD17_ID, WORD18_ID, WORD19_ID]);
});

test('word /7, /8, /9 and /10 carry all five pre-existing gates true; word /6 carries the four pre-GH#378 and GH#378 itself, same as before', () => {
  const g6 = internalGateOf(WORD6_ID);
  const g7 = internalGateOf(WORD7_ID);
  const g8 = internalGateOf(WORD8_ID);
  const g9 = internalGateOf(WORD9_ID);
  const g10 = internalGateOf(WORD10_ID);
  assert.deepEqual(GATE_KEYS.map(k => g6[k]), [true, true, true, true, true], JSON.stringify(g6));
  assert.deepEqual(GATE_KEYS.map(k => g7[k]), [true, true, true, true, true], JSON.stringify(g7));
  assert.deepEqual(GATE_KEYS.map(k => g8[k]), [true, true, true, true, true], JSON.stringify(g8));
  assert.deepEqual(GATE_KEYS.map(k => g9[k]), [true, true, true, true, true], JSON.stringify(g9));
  assert.deepEqual(GATE_KEYS.map(k => g10[k]), [true, true, true, true, true], JSON.stringify(g10));
});

test('NEGATIVE CONTROL: every retired word revision (/1 through /4) carries NONE of the five', () => {
  for (const id of RETIRED) {
    const g = internalGateOf(id);
    assert.deepEqual(GATE_KEYS.map(k => g[k]), [false, false, false, false, false], id);
  }
});

test('the GENERAL accepted docx list carries /7 as its third entry', () => {
  // GH #470: /8 (word.revision-single.write/v1) landed after this test, as a FOURTH entry --
  // /7 stays the third, not the last. GH #486 U2a: /9 landed as a FIFTH entry. GH #485 U3 Unit C:
  // /10 landed as a SIXTH entry. GH #488: /11 landed as a SEVENTH entry, same reasoning.
  // GH #424 WRITE: /14 landed as a TENTH entry, same reasoning (via /12 and /13 first).
  const ids = [...runtime.ACCEPTED_RUNTIMES.docx].map(runtime.runtimeIdOf);
  assert.equal(ids[2], WORD7_ID);
  assert.equal(ids.length, 15); // GH #453 D U2: /18 landed as a FOURTEENTH entry; GH #507 U19: /19 landed as a FIFTEENTH entry, same reasoning; GH #453 C U2: /16 landed as a TWELFTH entry, GH #441 U-AF2: /17 as a THIRTEENTH, same reasoning (/15 as the ELEVENTH, GH #422 U7)
  assert.equal(ids[4], WORD9_ID);
  assert.equal(ids[5], WORD10_ID);
  assert.deepEqual([...runtime.DOCX_RUNTIME_IDS], ids);
});

// GH #428 B3: the gate key's own axis -- true on /7 and (GH #470's, then GH #486 U2a's, then GH
// #485 U3 Unit C's widening) /8, /9 and /10, false everywhere else (/6 and every retired
// revision), the SAME shape DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS carries.
test('documentProtectionBridge: true on /7, /8, /9 and /10, false on /6 and every retired revision', () => {
  assert.equal(internalGateOf(WORD7_ID).documentProtectionBridge, true);
  assert.equal(internalGateOf(WORD8_ID).documentProtectionBridge, true);
  assert.equal(internalGateOf(WORD9_ID).documentProtectionBridge, true);
  assert.equal(internalGateOf(WORD10_ID).documentProtectionBridge, true);
  assert.equal(internalGateOf(WORD6_ID).documentProtectionBridge, false);
  for (const id of RETIRED) assert.equal(internalGateOf(id).documentProtectionBridge, false, id);
  assert.equal(internalGateOf(null).documentProtectionBridge, false);
});
