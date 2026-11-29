'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const driverModule = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * M8 DOCX internal build gate (owner decision A, owner channel, 2026-10-05) -- NARROWED by the
 * W-B1920-C1 word-bridge cutover. Of the three original internal dependencies, only
 * CParagraph.RemoveNumPr (WRITE) still goes through this build-gate mechanism: BUILD VERIFIED (the
 * driver's per-dependency list) AND CAPABILITY VERIFIED (present, expected shape); on an unknown /
 * unparsable build the affected operation is refused BEFORE the write (0 dispatch, 0 write, 0
 * command, no default). The other two (list-level format READ, table grid READ) no longer use this
 * mechanism at all -- they are cut over to the Word bridge (docx.numbering.levelFormat.read/v1,
 * docx.table.effectiveGrid.read/v1), fail-closed at the driver's own read (null on any bridge
 * failure, no internal fallback); their family-level "unavailable" refusal is covered by
 * test/acceptance/docx-m5-gate78.test.cjs (script.levelFormatsUnreadable / script.gridUnreadable),
 * which this file no longer duplicates. The fake uses the REAL driver's gate (internalGateOf /
 * the B18 / B21 runtime gates); script.runtime simulates another runtime. M11.5d.4: B18 (the numbering removal) left this
 * internal mechanism -- it runs only through the word /2 Bridge WRITE, refused PREWRITE on every other runtime.
 */

// since owner decision (B) (internal tracker) the gate key is the served Word bridge manifest's runtime identity
// DS9346 (owner D5=B, VALTAS, docs/DS9346-RUNTIME-RETIREMENT.md): VERIFIED (DOCX_RUNTIME_ID) is now the single
// ACCEPTED 9.3.5.0 identity (/5 since the GH #292 S4 D-state) -- it carries BOTH numberingRemoveBridge AND sectionVariant (B18 and B21 collapse
// to the same one-entry list). The historical word /1, /2, /3 (9.3.4.60) identities are all RETIRED -- kept
// here, under their old names, purely as negative (off-list) examples.
const { DOCX_RUNTIME_ID: VERIFIED, DOCX_RUNTIME_IDS, cacheKeyOf } = require('../../src/core/runtime-identity.cjs');
const VERIFIED_V1 = '9.3.4|euro-office-bridge-word-v1/9.3.4.60/1'; // retired: M11.5d, word /1 (no Bridge WRITE/READ)
const VERIFIED_V2 = '9.3.4|euro-office-bridge-word-v1/9.3.4.60/2'; // retired: M11.5d.1, the compat Word /2
const VERIFIED_V3 = '9.3.4|euro-office-bridge-word-v1/9.3.4.60/3'; // retired: M11.5e.2, the compat Word /3 (B21 Bridge READ)
const UNKNOWN = '9.3.4|euro-office-bridge-word-v1/9.3.4.60/0';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const A = 'Alpha item.';
const E1 = 'Existing one.';
const E2 = 'Existing two.';
const Z = 'Closing paragraph.';
const listDoc = () => [
  { text: 'Intro heading', level: 1, props: { ...PLAIN, bold: true } },
  { text: A, props: { ...PLAIN } },
  { text: E1, props: { ...PLAIN }, list: { type: 'bullet', level: 0, numId: 'e1' } },
  { text: E2, props: { ...PLAIN }, list: { type: 'bullet', level: 0, numId: 'e1' } },
  { text: Z, props: { ...PLAIN } },
];
const cell = text => ({ span: 1, paras: [{ text, props: { ...PLAIN } }] });
const grid = () => ({ rows: [0, 1, 2].map(r => [0, 1, 2].map(c => cell(`G r${r}c${c}`))), gridCalc: [14.586, 14.586, 18.9] });
const tableStore = () => createStore([{ text: 'Merge heading', level: 1, props: { ...PLAIN, bold: true } }], { doc: { tables: [grid()] } });

async function run(store, task, script = {}) {
  let t = 0;
  const driver = createFakeDocxDriver(store, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'm8-docx-build-gate', steps });
const reason = (x, i) => { const e = x.appliedOperations[i].evidence; return (e && e.evidence && e.evidence.reason) || (e && e.reason); };
const status = (x, i) => x.appliedOperations[i].status;

// M11.5d.4: B18 left the internal build gate -- the numbering removal runs ONLY through the word /2 Bridge WRITE; every
// other runtime (word /1 included) refuses it PREWRITE with the named reason, never a direct internal fallback.
const B18_REFUSAL = 'docx-numbering-remove-bridge-write-runtime-not-proven';
const USERS = [
  ['B18 numbering removal (Bridge WRITE)', () => createStore(listDoc()), [{ intent: 'remove_list', selector: { text: E1 } }], 0],
];

for (const [name, store, steps, at] of USERS) {
  test(`B18 runtime gate (POSITIVE): ${name} on the accepted 9.3.5.0/3 runtime -> APPLIED`, async () => {
    const { x } = await run(store(), task(...steps), { runtime: VERIFIED });
    assert.ok(x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(x.appliedOperations.map(e => [e.status, e.evidence])));
  });

  for (const [label, build] of [['retired word /1 (no Bridge WRITE)', VERIFIED_V1], ['retired word /2', VERIFIED_V2], ['retired word /3', VERIFIED_V3], ['unknown build', UNKNOWN], ['unparsable build (null)', null]]) {
    test(`B18 runtime gate (NEGATIVE): ${name} on ${label} -> refused PREWRITE, 0 dispatch / 0 write / 0 command for the step`, async () => {
      const s = store();
      const durableBefore = JSON.stringify(s.durable);
      const { x, driver, m } = await run(s, task(...steps), { runtime: build });
      assert.equal(status(x, at), OPERATION_STATUS.FAILED);
      assert.equal(reason(x, at), B18_REFUSAL);
      assert.equal(driver.calls.dispatch, at, 'only the steps before it dispatched');
      assert.equal(m.writes, at);
      assert.equal(m.commands, at);
      assert.equal(driver.calls.refusedInternal || 0, 0, 'the adapter refused first; the driver second line was not even reached');
      if (at === 0) assert.equal(JSON.stringify(s.durable), durableBefore, 'nothing written');
      else assert.notEqual(durableBefore, null);
    });
  }
}

test('B18 runtime gate (NEGATIVE): the removal via outdent at level 0 -- the Bridge WRITE alone not proven -> refused PREWRITE, 0 dispatch for the step', async () => {
  const steps = [{ intent: 'set_list_level', selector: { text: E2 }, level: 0 }, { intent: 'outdent_list_item', selector: { text: E2 } }];
  const ok = await run(createStore(listDoc()), task(...steps), { runtime: VERIFIED });
  assert.ok(ok.x.appliedOperations.every(e => [OPERATION_STATUS.APPLIED, OPERATION_STATUS.SATISFIED].includes(e.status)), JSON.stringify(ok.x.appliedOperations.map(e => [e.status, e.evidence])));
  const { x, driver } = await run(createStore(listDoc()), task(...steps), { runtime: VERIFIED, gateOverride: { numberingRemoveBridge: false } });
  assert.equal(status(x, 1), OPERATION_STATUS.FAILED);
  assert.equal(reason(x, 1), B18_REFUSAL);
  assert.equal(driver.calls.refusedInternal || 0, 0);
  assert.ok(driver.calls.dispatch <= 1, 'no dispatch for the removal step');
});

test('B18 driver second line: a removal command reaching dispatch off word /2 is refused BEFORE anything is sent (no internal fallback)', async () => {
  const d = driverModule.createEuroOfficeDocxDriver({ url: 'http://unused.invalid', user: 'u', pass: 'p', loadPlaywright: () => ({ ok: false }) });
  const r = await d.dispatch(null, { kind: 'callCommand', body: 'return 1;', meta: { family: 'list', listAction: 'remove_list', bridgeNumberingRemove: true } });
  assert.deepEqual([r.ok, r.dispatched, r.outcome], [false, false, 'b18-bridge-write-runtime-not-proven']);
  for (const rt of [VERIFIED_V1, VERIFIED_V2, VERIFIED_V3, UNKNOWN, null]) assert.equal(driverModule.internalWriteRefusal({ meta: { bridgeNumberingRemove: true } }, rt).outcome, 'b18-bridge-write-runtime-not-proven', String(rt));
  assert.equal(driverModule.internalWriteRefusal({ meta: { bridgeNumberingRemove: true } }, VERIFIED), null, 'the accepted 9.3.5.0/3 runtime: let through');
  assert.equal(driverModule.internalWriteRefusal({ meta: {} }, VERIFIED), null, 'a non-removal command is not touched');
});

// The list-level-format / table-grid "unavailable" family refusal is covered by
// test/acceptance/docx-m5-gate78.test.cjs (script.levelFormatsUnreadable / script.gridUnreadable) --
// those two no longer run through THIS build-gate mechanism, so not duplicated here.

test('build gate does NOT block DOCX operations that do not use the three dependencies (unknown build)', async () => {
  const listOk = await run(createStore(listDoc()), task(
    { intent: 'apply_list', selector: { text: A }, type: 'bullet', level: 0 },
    { intent: 'format_text', selector: { text: Z }, format: { bold: true } },
  ), { runtime: UNKNOWN });
  assert.ok(listOk.x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify(listOk.x.appliedOperations.map(e => [e.status, e.evidence])));
  // a vertical merge and its ROW-only split (1 column: no grid read), on the same unknown build
  const MERGE_V = { intent: 'merge_table_cells', selector: { tableCell: { text: 'G r0c0', tableAnchor: 'G r2c2' } }, endSelector: { tableCell: { text: 'G r1c0' } }, terminalMergedText: 'G r0c0 G r1c0', terminalMergedSpan: { rows: 2, cols: 1 } };
  const SPLIT_V = { intent: 'split_table_cell', selector: { tableCell: { text: 'G r0c0 G r1c0', tableAnchor: 'G r2c2' } }, splitRows: 2, splitCols: 1 };
  const tableOk = await run(tableStore(), task(MERGE_V, SPLIT_V), { runtime: UNKNOWN });
  assert.ok(tableOk.x.appliedOperations.length === 2 && tableOk.x.appliedOperations.every(e => e.status === OPERATION_STATUS.APPLIED), JSON.stringify([tableOk.x.stopDetail, tableOk.x.appliedOperations.map(e => [e.status, e.evidence])]));
});

test('driver second line: dispatch refuses a command naming an internal dependency on an unverified build, before anything is sent', async () => {
  const d = driverModule.createEuroOfficeDocxDriver({ url: 'http://unused.invalid', user: 'u', pass: 'p', loadPlaywright: () => ({ ok: false }) });
  for (const internal of [['CParagraph.RemoveNumPr'], ['Some.UnknownDependency']]) {
    const r = await d.dispatch(null, { kind: 'callCommand', body: 'return 1;', meta: { internal } });
    assert.deepEqual([r.ok, r.dispatched, r.outcome], [false, false, 'internal-docx-runtime-not-verified'], JSON.stringify(internal));
  }
});

test('driver gate: the gate key is the Word manifest runtime id (the URL cache key is diagnostic only); B18 = B21 = S4 = L7 = [9.3.5.0/5, 9.3.5.0/6, 9.3.5.0/7, 9.3.5.0/8] (DS9346 + the GH #292 S4 D-state: every older word revision is retired; GH #378 U2b-2 review fix #ref point 2: /6 widened onto all four; GH #428 B6: /7 widened onto the same four; GH #470: /8 widened onto the same six, all byte-identity warrants)', () => {
  assert.equal(cacheKeyOf('https://eurooffice.example.org/9.3.4-94bc577ecccd9583be1b130bd5a6b407/web-apps/apps/documenteditor/main/index.html?x=1'), '9.3.4-94bc577ecccd9583be1b130bd5a6b407');
  assert.equal(VERIFIED, '9.3.5|euro-office-bridge-word-v1/9.3.5.0/5');
  // DS9346 (owner D5=B, docs/DS9346-RUNTIME-RETIREMENT.md): the historical word /2 /3 9.3.4.60 chain is retired.
  // GH #292 S4 D-state (owner GO 2026-10-24): word /3 and /4 are retired too (with their DS rollback points) -- /5 (= /4 + the
  // GH #293 L7 list members READ / list detach WRITE; every /3 and /4 handler byte-identical, the handler-identity tests) is
  // the single accepted Word runtime, and every Bridge gate list collapses to it.
  // GH #378 U2b-2 review fix (point 2): /6 = /5 + docx.hyperlink.remove.write/v1, every /5 handler
  // (including B18/B21/S4/L7's own) proven byte-identical (test/static/docx-gh378-hyperlink-remove-bridge-
  // handler.test.cjs + docx-gh378-bridge-runtime-widen.test.cjs) -- without widening these four, a /5 -> /6 live
  // apply would FAIL_CLOSED all four capabilities (the same outage class the XLSX /18 and /21 widenings avoid).
  const WORD6 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/6';
  // GH #428 B6 (compatibility-only release): /7 = /6 + docx.document.protection.read/v1 (its own
  // product wiring lands in B7), every /6 handler (including these four's own) proven byte-identical
  // (docx-gh428-protection-bridge-handler.test.cjs + docx-gh428-bridge-runtime-widen.test.cjs) --
  // widened onto all four on the SAME warrant the /5 -> /6 step used.
  const WORD7 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/7';
  const OLD3 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/3';
  const OLD4 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/4';
  // GH #470 (card comment #ref, LIVE finding on the the production host rev8-candidate): /8 widens onto these
  // same six pre-existing lists too, not just the general accepted list -- build-rev8.py's own
  // additive-substitution construction proves every earlier handler stays byte-identical, the
  // SAME warrant GH #378's /6 and GH #428's /7 widenings used (docx-gh470-runtime8-capability-
  // widening.test.cjs). Without this, every one of these capabilities looked unproven on /8.
  const WORD8 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8';
  // GH #486 U2a: /9 widens onto these same six pre-existing lists too --
  // build-rev9.py's own additive-substitution construction (a difflib opcode diff against the rev8
  // input confirms it) proves every handler OTHER than hyperlink-remove's own is byte-identical,
  // the SAME warrant GH #470's /8 widening used.
  const WORD9 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/9';
  // GH #485 U3 Unit C (owner GO for development): /10 widens onto these same six pre-existing
  // lists too -- build-rev10.py's own additive-substitution construction proves every earlier
  // handler stays byte-identical, the SAME warrant GH #470's /8 and GH #486 U2a's /9 widenings used.
  const WORD10 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/10';
  // GH #488: /11 widens onto these same six pre-existing lists too -- build-rev11.py's own
  // additive-substitution construction (FOUR new capabilities, every earlier handler byte-
  // identical against a SHA-pinned /10 input) proves the SAME warrant GH #470's /8, GH #486
  // U2a's /9 and GH #485 U3's /10 widenings used.
  const WORD11 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/11';
  // GH #443 U2: /12 widens the SAME six pre-existing lists onto an eighth entry (build-rev12.py
  // adds exactly ONE new capability, docx.shape.lineEnds.write/v1, every earlier handler byte-
  // identical against a SHA-pinned /11 input), the SAME warrant every prior widening used.
  const WORD12 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/12';
  // GH #453 "B": /13 widens the SAME six pre-existing lists onto a NINTH entry (build-rev13.py
  // adds exactly ONE new capability, docx.chart.lineChart.showMarker.write/v1, every earlier
  // handler byte-identical against a SHA-pinned /12 input), the SAME warrant every prior
  // widening used. NOT YET LIVE on a real DS -- the entry exists so the gate is ready the moment
  // the the production host round confirms it.
  const WORD13 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/13';
  // GH #424 WRITE: /14 widens the SAME six pre-existing lists onto a TENTH entry (build-rev14.py
  // adds exactly ONE new capability, docx.section.pageNumbering.write/v1, every earlier handler
  // byte-identical against a SHA-pinned /13 input), the SAME warrant every prior widening used.
  // NOT YET LIVE on a real DS -- the entry exists so the gate is ready the moment the the production host round
  // confirms it.
  const WORD14 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/14';
  const WORD15 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/15';
  const WORD16 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/16';
  // GH #441 U-AF2: /17 widens the SAME pre-existing lists onto a further entry (build-rev17.py
  // adds exactly ONE new capability, docx.shape.textbox.autofit.write/v1, every earlier handler
  // byte-identical against a SHA-pinned /16 input), the SAME warrant every prior widening used.
  const WORD17 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/17';
  const WORD18 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/18';
  // GH #453 D U2: /18 widens the SAME pre-existing lists onto a further entry (build-rev18.py adds
  // docx.chart.data.write/v1, every earlier handler byte-identical), the SAME warrant used above.
  // GH #507 U19: /19 widens the SAME pre-existing lists onto a further entry (build-rev19.py adds
  // docx.style.nextLink.clear/v1 and fixes two unrelated numbering handlers -- GH #508 -- every
  // OTHER handler byte-identical by its own additive-substitution construction).
  const WORD19 = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/19';
  assert.deepEqual([...driverModule.B18_BRIDGE_WRITE_RUNTIMES], [VERIFIED, WORD6, WORD7, WORD8, WORD9, WORD10, WORD11, WORD12, WORD13, WORD14, WORD15, WORD16, WORD17, WORD18, WORD19]);
  assert.ok(Object.isFrozen(driverModule.B18_BRIDGE_WRITE_RUNTIMES));
  assert.deepEqual([...DOCX_RUNTIME_IDS], [VERIFIED, WORD6, WORD7, WORD8, WORD9, WORD10, WORD11, WORD12, WORD13, WORD14, WORD15, WORD16, WORD17, WORD18, WORD19]);
  assert.equal(driverModule.internalGateOf(VERIFIED_V1).numberingRemoveBridge, false, 'retired word /1: no longer accepted at all');
  assert.equal(driverModule.internalGateOf(VERIFIED_V2).numberingRemoveBridge, false, 'retired word /2');
  assert.equal(driverModule.internalGateOf(VERIFIED_V3).numberingRemoveBridge, false, 'retired word /3');
  const ok = driverModule.internalGateOf(VERIFIED);
  // GH #378 U2b-2: hyperlinkRemoveBridge joins the gate's own key set; word /5 does NOT carry it (its own
  // capability-specific list, DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS, is /6-only -- the brand-new capability
  // itself did NOT widen, only the four PRE-EXISTING ones did).
  // GH #428 B3: documentProtectionBridge joins the gate's own key set too; word /5 and /6 do NOT carry it
  // (its own capability-specific list, DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS, is /7-only -- the
  // brand-new capability itself did not widen onto the earlier revisions either).
  // GH #470: revisionAcceptBridge joins the gate's own key set too; its own capability-specific
  // list (DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS) is /8-ONLY -- the brand-new capability itself did
  // not widen onto the earlier revisions, the SAME "new capability's own list stays narrower"
  // rule DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS and DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS use.
  // GH #485 U3 Unit C: groupChildImageResizeBridge joins the gate's own key set too; its own
  // capability-specific list (DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS) is /10-ONLY --
  // the brand-new capability itself did not widen onto the earlier revisions, the SAME "new
  // capability's own list stays narrower" rule DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS uses.
  // GH #485 U3 Unit C follow-up: groupChildImageReplaceBridge joins the gate's own key set the
  // SAME way, on its own /10-ONLY list (DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS).
  // GH #481 U2/U2b (U2c, confirmed on the the production host rev10c LIVE round, #ref): notesNumberingWriteBridge
  // AND its companion notesNumberingReadBridge join the gate's own key set too, each on its own
  // /10-ONLY list (DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS /
  // DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS), the SAME pattern as the GH #479 U11.2c pair.
  // GH #450 U2 (a)/(b): tableExactHeightWriteBridge AND tableGridSyncBridge join the gate's own key set too, each on its own /11-ONLY list. GH #453 U2: chartSeriesMarkerSymbolSizeWriteBridge, the SAME way.
  // GH #443 U2: lineEndsWriteBridge joins the gate's own key set too, on its own /12-ONLY list (DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_IDS), the SAME way.
  assert.deepEqual(Object.keys(ok).sort(), ['chartAxisScaleWriteBridge', 'chartBarGapWriteBridge', 'chartDataWriteBridge', 'chartSeriesMarkerSymbolSizeWriteBridge', 'documentProtectionBridge', 'fieldSpansReadBridge', 'groupChildImageReplaceBridge', 'groupChildImageResizeBridge', 'hyperlinkAddTrackedBridge', 'hyperlinkRemoveBridge', 'hyperlinkRemoveFieldBridge', 'hyperlinkRemoveNoteSafeBridge', 'hyperlinkRemoveTrackedBridge', 'imageAltTitleWriteBridge', 'lineChartShowMarkerWriteBridge', 'lineEndsWriteBridge', 'listScopeBridge', 'notesNumberingReadBridge', 'notesNumberingWriteBridge', 'numberingRemoveBridge', 'pageNumberingWriteBridge', 'revisionAcceptBridge', 'runtime', 'sectionColumnsClearStaleWriteBridge', 'sectionVariant', 'styleNextLinkBridge', 'styleNextLinkClearBridge', 'tableExactHeightWriteBridge', 'tableGridSyncBridge', 'tableRowCantSplitWriteBridge', 'textboxAutofitWriteBridge']);
  assert.equal(ok.revisionAcceptBridge, false, 'word /5 does not carry the GH #470 capability -- that is /8 only');
  assert.deepEqual([ok.numberingRemoveBridge, ok.sectionVariant, ok.styleNextLinkBridge, ok.listScopeBridge], [true, true, true, true], 'word /5 carries every /5-era Bridge capability');
  assert.equal(ok.hyperlinkRemoveBridge, false, 'word /5 does not carry the GH #378 U2b-2 capability -- that is /6 only');
  assert.equal(ok.documentProtectionBridge, false, 'word /5 does not carry the GH #428 capability -- that is /7 only');
  const ok6 = driverModule.internalGateOf(driverModule.GH378_BRIDGE_RUNTIMES[0]);
  assert.deepEqual([ok6.numberingRemoveBridge, ok6.sectionVariant, ok6.styleNextLinkBridge, ok6.listScopeBridge, ok6.hyperlinkRemoveBridge], [true, true, true, true, true], 'word /6 carries every /5-era capability too, plus its own');
  assert.equal(ok6.documentProtectionBridge, false, 'word /6 does not carry the GH #428 capability -- that is /7 only');
  const ok7 = driverModule.internalGateOf(driverModule.DOCUMENT_PROTECTION_BRIDGE_RUNTIMES[0]);
  assert.deepEqual([ok7.numberingRemoveBridge, ok7.sectionVariant, ok7.styleNextLinkBridge, ok7.listScopeBridge, ok7.hyperlinkRemoveBridge, ok7.documentProtectionBridge], [true, true, true, true, true, true], 'word /7 carries every /6-era capability too, plus its own');
  assert.equal(ok7.revisionAcceptBridge, false, 'word /7 does not carry the GH #470 capability -- that is /8 only');
  // GH #470: word /8 carries every /7-era capability too (the six pre-existing lists widened),
  // plus its own new one.
  const ok8 = driverModule.internalGateOf(WORD8);
  assert.deepEqual([ok8.numberingRemoveBridge, ok8.sectionVariant, ok8.styleNextLinkBridge, ok8.listScopeBridge, ok8.hyperlinkRemoveBridge, ok8.documentProtectionBridge, ok8.revisionAcceptBridge], [true, true, true, true, true, true, true], 'word /8 carries every /7-era capability too, plus its own');
  // GH #486 U2a: word /9 carries every /8-era capability too (the six pre-existing lists widened
  // again) -- no NEW gate key, since U2a extends docx.hyperlink.remove.write/v1's own handler
  // rather than adding a brand-new capability.
  const ok9 = driverModule.internalGateOf(WORD9);
  assert.deepEqual([ok9.numberingRemoveBridge, ok9.sectionVariant, ok9.styleNextLinkBridge, ok9.listScopeBridge, ok9.hyperlinkRemoveBridge, ok9.documentProtectionBridge, ok9.revisionAcceptBridge], [true, true, true, true, true, true, true], 'word /9 carries every /8-era capability too');
  assert.equal(ok9.groupChildImageResizeBridge, false, 'word /9 does not carry the GH #485 U3 Unit C capability -- that is /10 only');
  assert.equal(ok9.groupChildImageReplaceBridge, false, 'word /9 does not carry the GH #485 U3 Unit C follow-up capability -- that is /10 only');
  assert.equal(ok9.hyperlinkRemoveTrackedBridge, false, 'word /9 does not carry the GH #479 U11.2c-B tracked link removal -- that is /10 only');
  assert.equal(ok9.hyperlinkAddTrackedBridge, false, 'word /9 does not carry the GH #479 U11.2c-A tracked link add -- that is /10 only');
  // GH #485 U3 Unit C (+ its own follow-up): word /10 carries every /9-era capability too (the six
  // pre-existing lists widened again), plus its own two new ones.
  const ok10 = driverModule.internalGateOf(WORD10);
  assert.deepEqual([ok10.numberingRemoveBridge, ok10.sectionVariant, ok10.styleNextLinkBridge, ok10.listScopeBridge, ok10.hyperlinkRemoveBridge, ok10.documentProtectionBridge, ok10.revisionAcceptBridge, ok10.groupChildImageResizeBridge, ok10.groupChildImageReplaceBridge], [true, true, true, true, true, true, true, true, true], 'word /10 carries every /9-era capability too, plus its own two');
  // GH #481 U2c: notesNumberingWriteBridge AND notesNumberingReadBridge are now /10-only, flipped
  // true on this exact runtime id by the the production host rev10c LIVE round -- not /5..#9 (checked below).
  assert.equal(ok10.notesNumberingWriteBridge, true, 'word /10 carries the GH #481 U2 capability, confirmed LIVE on rev10c');
  assert.equal(ok10.notesNumberingReadBridge, true, 'word /10 carries the GH #481 U2b companion read, confirmed LIVE on rev10c');
  assert.equal(ok9.notesNumberingWriteBridge, false, 'word /9 does not carry the GH #481 U2 capability -- that is /10 only');
  assert.equal(ok9.notesNumberingReadBridge, false, 'word /9 does not carry the GH #481 U2b companion read -- that is /10 only');
  assert.equal(ok.notesNumberingWriteBridge, false, 'word /5 does not carry the GH #481 U2 capability -- that is /10 only');
  assert.equal(ok.notesNumberingReadBridge, false, 'word /5 does not carry the GH #481 U2b companion read -- that is /10 only');
  for (const old of [OLD3, OLD4]) {
    const g = driverModule.internalGateOf(old);
    assert.deepEqual([g.numberingRemoveBridge, g.sectionVariant, g.styleNextLinkBridge, g.listScopeBridge], [false, false, false, false], `D-state: the retired ${old} carries none`);
  }
  assert.deepEqual([...driverModule.S4_BRIDGE_WRITE_RUNTIMES], [VERIFIED, WORD6, WORD7, WORD8, WORD9, WORD10, WORD11, WORD12, WORD13, WORD14, WORD15, WORD16, WORD17, WORD18, WORD19]);
  assert.deepEqual([...driverModule.L7_BRIDGE_RUNTIMES], [VERIFIED, WORD6, WORD7, WORD8, WORD9, WORD10, WORD11, WORD12, WORD13, WORD14, WORD15, WORD16, WORD17, WORD18, WORD19]);
  assert.equal(driverModule.internalGateOf(UNKNOWN).numberingRemoveBridge, false);
  assert.deepEqual([...driverModule.B21_BRIDGE_READ_RUNTIMES], [VERIFIED, WORD6, WORD7, WORD8, WORD9, WORD10, WORD11, WORD12, WORD13, WORD14, WORD15, WORD16, WORD17, WORD18, WORD19]);
  assert.ok(Object.isFrozen(driverModule.B21_BRIDGE_READ_RUNTIMES));
  assert.equal(ok.sectionVariant, true, 'the accepted 9.3.5.0/3 runtime carries the B21 Bridge READ');
  assert.equal(driverModule.internalGateOf(VERIFIED_V1).sectionVariant, false, 'retired word /1');
  assert.equal(driverModule.internalGateOf(VERIFIED_V2).sectionVariant, false, 'retired word /2: no B21 Bridge READ either');
  assert.equal(driverModule.internalGateOf(VERIFIED_V3).sectionVariant, false, 'retired word /3: no longer accepted at all');
  assert.equal(driverModule.internalGateOf(UNKNOWN).sectionVariant, false);
  assert.equal(driverModule.applyInternalGate, undefined, 'M11.5d.4: the RemoveNumPr presence read and its gate are gone');
});

test('driver gate: propertyQuery() gates the Word bridge reads on the stable Word runtime (no cache key), and the two removed internal reads are gone from it', () => {
  const { BRIDGE_CAPABILITIES } = require('../../src/drivers/eurooffice/ds-bridge.cjs');
  const { ACCEPTED_RUNTIMES } = require('../../src/core/runtime-identity.cjs');
  assert.equal(driverModule.PROPERTY_QUERY, driverModule.propertyQuery());
  assert.ok(driverModule.PROPERTY_QUERY.includes(JSON.stringify(ACCEPTED_RUNTIMES.docx)), 'the accepted Word runtime(s) are threaded into __eoBridgeRead');
  assert.equal(/9\.3\.4-[0-9a-f]{8,}/.test(driverModule.PROPERTY_QUERY), false, 'no cache key in the query');
  assert.doesNotMatch(driverModule.PROPERTY_QUERY, /\.GetLvl\(/);
  assert.doesNotMatch(driverModule.PROPERTY_QUERY, /GetFormat/);
  assert.doesNotMatch(driverModule.PROPERTY_QUERY, /TableGridCalc/);
  // NEGATIVE CONTROL: the GONE-regexes above must be able to match something, or they would pass vacuously.
  assert.match('inner.GetLvl(lk).GetFormat()', /\.GetLvl\(/);
  assert.match('inner.GetLvl(lk).GetFormat()', /GetFormat/);
  assert.match('t.Table.TableGridCalc', /TableGridCalc/);
  // M11.5d.4: the B18 presence read (el.Paragraph.RemoveNumPr typeof) is GONE from the read query (NEGATIVE CONTROL: the regex matches it)
  assert.doesNotMatch(driverModule.PROPERTY_QUERY, /RemoveNumPr/);
  assert.match('typeof el.Paragraph.RemoveNumPr', /RemoveNumPr/);
  assert.ok(driverModule.PROPERTY_QUERY.includes(BRIDGE_CAPABILITIES.DOCX_LIST_LEVEL_FORMAT_READ.id));
  assert.ok(driverModule.PROPERTY_QUERY.includes(BRIDGE_CAPABILITIES.DOCX_TABLE_GRID_READ.id));
  // M11.5e.4: the B21 direct internal getters are GONE from the read query; the Bridge READ capability id IS there
  assert.doesNotMatch(driverModule.PROPERTY_QUERY, /Get_TitlePage|IsEvenAndOdd/);
  assert.match('sec.Section.Get_TitlePage(); sec.Section.IsEvenAndOdd();', /Get_TitlePage|IsEvenAndOdd/);
  assert.ok(driverModule.PROPERTY_QUERY.includes(BRIDGE_CAPABILITIES.DOCX_SECTION_VARIANT_STATE_READ.id));
  assert.equal(driverModule.propertyQuery({ sectionVariantState: false }).includes(BRIDGE_CAPABILITIES.DOCX_SECTION_VARIANT_STATE_READ.id), false, 'opt-out/unverified: the capability id is not even named');
});
