'use strict';

/**
 * GH #486 U2a/U2b (review finding, confirmed against main 81b760bc): inventory.cjs's own
 * `internalGateOf()` whitelist never copied `hyperlinkRemoveFieldBridge`/
 * `hyperlinkRemoveNoteSafeBridge` from docx-driver.cjs's own `internalGateOf()` result -- so
 * hyperlink-remove.cjs's own `primary.internalGate.hyperlinkRemoveFieldBridge`/
 * `hyperlinkRemoveNoteSafeBridge` reads always saw `undefined`, on EVERY runtime, since the day
 * those branches were written: the field-removal and note-safe-unwrap capability never activated.
 *
 * This is the THIRD time this exact bug class has landed (GH #470 v10 found it for
 * `sectionVariant`/`listScopeBridge`/`documentProtectionBridge`/`revisionAcceptBridge`; a fourth
 * capability -- GH #485 U3 Unit C's `groupChildImageResizeBridge`/`groupChildImageReplaceBridge`
 * -- was caught and fixed in the SAME round this file's own fix landed, before it could become a
 * fourth incident). `docx-gh470-inventory-internal-gate-whitelist.test.cjs` already covers the
 * wiring END TO END for the GH #470 keys specifically -- it does NOT generalize, which is exactly
 * why this recurred twice more after it landed. THIS file adds the missing, OSZTÁLY-level guard:
 * every key the driver's own `internalGateOf()` ever produces must appear in inventory.cjs's own
 * copy, BY NAME, with no hardcoded key list on either side -- so the next capability added to the
 * driver cannot silently slip through this whitelist a fourth time.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { internalGateOf: driverInternalGateOf } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { internalGateOf: inventoryInternalGateOf } = require('../../src/adapters/docx/inventory.cjs');

const SOME_RUNTIME = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/9';

test('COMPLETENESS: every key docx-driver.cjs\'s internalGateOf() produces appears, by name, in inventory.cjs\'s own internalGateOf() output -- no hardcoded key list on either side', () => {
  const driverGate = driverInternalGateOf(SOME_RUNTIME);
  const copied = inventoryInternalGateOf({ internalGate: driverGate });
  assert.ok(copied, 'inventory.cjs internalGateOf must not reject a well-formed driver gate object');
  const driverKeys = Object.keys(driverGate).sort();
  const copiedKeys = Object.keys(copied).sort();
  const missing = driverKeys.filter(k => !copiedKeys.includes(k));
  assert.deepEqual(missing, [], `driver key(s) silently dropped by inventory.cjs's whitelist: ${missing.join(', ')}`);
});

test('COMPLETENESS, VALUE-LEVEL: every key is not just PRESENT but carries the driver\'s own true/false value through unchanged (a key present but hardcoded to false would pass the name-only check above and still be the same bug)', () => {
  const allTrueGate = Object.fromEntries(Object.keys(driverInternalGateOf(SOME_RUNTIME)).map(k => [k, k === 'runtime' ? SOME_RUNTIME : true]));
  const copied = inventoryInternalGateOf({ internalGate: allTrueGate });
  for (const k of Object.keys(allTrueGate)) {
    if (k === 'runtime') continue;
    assert.equal(copied[k], true, `key '${k}' did not carry its true value through -- hardcoded or dropped`);
  }
});

test('RED CONTROL: the OLD, narrower whitelist (reproduced verbatim, local to this test -- not re-exported) fails BOTH completeness checks for the two GH #486 keys this fix adds', () => {
  // The pre-fix shape, BEFORE this round's fix: carried the GH #470 v10 fix's four keys plus the
  // GH #485 U3 Unit C keys that landed in the SAME round as this one, but NOT
  // hyperlinkRemoveNoteSafeBridge/hyperlinkRemoveFieldBridge -- reproduced here, not from the
  // live file, so this test keeps discriminating even after the real fix is long landed.
  function oldGateOf(runtime) {
    const g = runtime && runtime.internalGate;
    if (!g || typeof g !== 'object') return null;
    return Object.freeze({
      runtime: typeof g.runtime === 'string' ? g.runtime : null,
      numberingRemoveBridge: g.numberingRemoveBridge === true,
      sectionVariant: g.sectionVariant === true,
      styleNextLinkBridge: g.styleNextLinkBridge === true,
      listScopeBridge: g.listScopeBridge === true,
      hyperlinkRemoveBridge: g.hyperlinkRemoveBridge === true,
      documentProtectionBridge: g.documentProtectionBridge === true,
      revisionAcceptBridge: g.revisionAcceptBridge === true,
      groupChildImageResizeBridge: g.groupChildImageResizeBridge === true,
      groupChildImageReplaceBridge: g.groupChildImageReplaceBridge === true,
    });
  }
  const driverGate = driverInternalGateOf(SOME_RUNTIME);
  const oldCopied = oldGateOf({ internalGate: driverGate });
  const missing = Object.keys(driverGate).filter(k => !(k in oldCopied));
  // GH #479 U11.2c-B/-A added two more keys (hyperlinkRemoveTrackedBridge/hyperlinkAddTrackedBridge), GH #481 U2/U2b a fifth and sixth (notesNumberingWriteBridge/notesNumberingReadBridge), GH #488 U2 a seventh (imageAltTitleWriteBridge), GH #450 U2 (a)/(b) an eighth and ninth (tableExactHeightWriteBridge/tableGridSyncBridge), GH #453 U2 a tenth (chartSeriesMarkerSymbolSizeWriteBridge), GH #443 U2 an eleventh (lineEndsWriteBridge), GH #453 "B" a twelfth (lineChartShowMarkerWriteBridge), GH #466 U1-G8/-G12 a thirteenth and fourteenth (tableRowCantSplitWriteBridge/sectionColumnsClearStaleWriteBridge), and GH #424 WRITE a fifteenth (pageNumberingWriteBridge), plus GH #422 U7 (fieldSpansReadBridge), GH #453 C U2 (chartAxisScaleWriteBridge/chartBarGapWriteBridge), GH #441 U-AF2 (textboxAutofitWriteBridge), GH #453 D U2 (chartDataWriteBridge), and GH #507 U19 a twentieth (styleNextLinkClearBridge): the OLD shape, reproduced verbatim, is missing all of them -- exactly these twenty, not more, not fewer.
  assert.deepEqual(missing.sort(), ['chartAxisScaleWriteBridge', 'chartBarGapWriteBridge', 'chartDataWriteBridge', 'chartSeriesMarkerSymbolSizeWriteBridge', 'fieldSpansReadBridge', 'hyperlinkAddTrackedBridge', 'hyperlinkRemoveFieldBridge', 'hyperlinkRemoveNoteSafeBridge', 'hyperlinkRemoveTrackedBridge', 'imageAltTitleWriteBridge', 'lineChartShowMarkerWriteBridge', 'lineEndsWriteBridge', 'notesNumberingReadBridge', 'notesNumberingWriteBridge', 'pageNumberingWriteBridge', 'sectionColumnsClearStaleWriteBridge', 'styleNextLinkClearBridge', 'tableExactHeightWriteBridge', 'tableGridSyncBridge', 'tableRowCantSplitWriteBridge', 'textboxAutofitWriteBridge'], 'the old shape must be missing EXACTLY the keys added since -- not more, not fewer');
  // and the REAL (fixed) pipeline, same runtime, is NOT missing them:
  const newCopied = inventoryInternalGateOf({ internalGate: driverGate });
  assert.equal(newCopied.hyperlinkRemoveFieldBridge, driverGate.hyperlinkRemoveFieldBridge);
  assert.equal(newCopied.hyperlinkRemoveNoteSafeBridge, driverGate.hyperlinkRemoveNoteSafeBridge);
});

test('END TO END (the SAME wiring docx-gh470-inventory-internal-gate-whitelist.test.cjs already proves for its own four keys, extended here to the two GH #486 keys): the family (hyperlink-remove.cjs) actually receives these two keys through the real pipeline, not just a hand-built fixture', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const WORD_9_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/9';
  const WORD_8_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8';
  const primaryFor = runtimeId => {
    const inv = normalizeInventory({ html: '<p>x</p>', runtime: { internalGate: driverInternalGateOf(runtimeId) } });
    assert.ok(inv, 'normalizeInventory must not reject this minimal payload');
    return inv;
  };
  const p9 = primaryFor(WORD_9_ID);
  assert.equal(p9.internalGate.hyperlinkRemoveFieldBridge, true, 'this is exactly the field the review finding showed always undefined');
  assert.equal(p9.internalGate.hyperlinkRemoveNoteSafeBridge, true);
  const p8 = primaryFor(WORD_8_ID);
  assert.equal(p8.internalGate.hyperlinkRemoveFieldBridge, false, 'word /8 does not carry the GH #486 U2a/U2b capability -- unaffected by this fix, fail-closed as before');
  assert.equal(p8.internalGate.hyperlinkRemoveNoteSafeBridge, false);
});
