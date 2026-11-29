'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const driverModule = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { DOCX_RUNTIME_7, DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS, DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS, runtimeIdOf } = require('../../src/core/runtime-identity.cjs');

/**
 * GH #485 G0 review finding (parent GH #467): a LIVE run through the REAL,
 * registered `docx_execute_task` handler found that `set_image_size`/`replace_image` with
 * `selector.groupChildIndex` was refused UNKNOWN_FIELD by the PUBLIC JSON schema
 * (docx-write-tools.cjs's IMAGE_TARGET) -- the field reached neither the adapter (image.cjs) nor
 * the runtime gate at all. The static U3C tests (docx-gh485-u3c-group-child-image-{resize,
 * replace}.test.cjs) called `planOperations()` directly, bypassing this schema, which is exactly
 * why the gap was invisible before the LIVE run.
 *
 * THREE fixes, all covered here:
 *   (1) SCHEMA: `groupChildIndex` added to IMAGE_TARGET (docx-write-tools.cjs) -- the adapter's own
 *       plan()/planGroupChildSelector() stays the authority for the XOR-with-index/ordinal rule
 *       and the per-intent refusal (delete_image/set_image_wrap unsupported), unchanged.
 *   (2) ADAPTER-LEVEL RUNTIME GATE (the ACTUALLY effective one -- see the measured correction
 *       below): image.cjs's `classifyGroupChild()` now checks
 *       `primary.internalGate.groupChildImageResizeBridge`/`groupChildImageReplaceBridge` FIRST,
 *       the SAME order hyperlink-remove.cjs's own classify() already uses, and FAILs CLOSED named
 *       (e.g. `group-child-image-resize-bridge-write-runtime-not-proven`) BEFORE the op is ever
 *       queued for dispatch. This is what actually produces OPERATION_STATUS.FAILED with 0
 *       dispatch calls through the FULL pipeline -- MEASURED directly (see the correction below),
 *       not assumed from the driver-level mechanism's own name.
 *   (2b) inventory.cjs's own `internalGateOf()` whitelist copy -- widened to include
 *       `groupChildImageResizeBridge`/`groupChildImageReplaceBridge` (ONLY these two; see the
 *       out-of-scope note below). WITHOUT this, (2)'s own `primary.internalGate.<key>` read would
 *       always see `undefined`, on every runtime including the already-LIVE-proven /10 -- which
 *       would have REGRESSED the already-shipped C-resize/replace capability, not just failed to
 *       fix the refusal shape. MEASURED, not assumed (see below).
 *   (3) `internalWriteRefusal()` in docx-driver.cjs (bridgeGroupChildImageResize/Replace) -- the
 *       SAME driver-level "second line" shape B18/S4/L7/GH378 already carry. Kept as defense in
 *       depth, exercised here only as a direct unit test (mirroring m8-docx-build-gate.test.cjs's
 *       own "driver second line" test) -- NOT as the mechanism that produces the clean FAILED
 *       status through the full pipeline (see the correction).
 *
 * *** MEASURED CORRECTION, found while writing this file's own full-pipeline tests: the
 * driver-level `internalWriteRefusal()` (3) CANNOT by itself prevent DISPATCHED_OUTCOME_UNKNOWN
 * through the real executor path. `core/session/handle.cjs`'s `dispatch()` wrapper calls
 * `bumpGeneration(handle)` UNCONDITIONALLY, BEFORE `driverOf(handle).dispatch()` is ever invoked --
 * so by the time the driver's own `internalWriteRefusal` check runs, the session generation has
 * already advanced, and `classifyDispatchAttempt()`'s `dispatched = generationAfter >
 * generationBefore` is already `true` regardless of what the driver decides. A first attempt at
 * this fix, using ONLY the driver-level mechanism, was run through this file's own full-pipeline
 * test and produced DISPATCHED_OUTCOME_UNKNOWN, not FAILED -- disproving the premise before it was
 * delivered. The B18 precedent test's own comment already said as much ("the adapter refused
 * first; the driver second line was not even reached") for its negative cases -- this file is the
 * first time that "second line" was actually exercised ALONE through the full pipeline, and it
 * does not produce a clean pre-dispatch refusal that way. ***
 *
 * NOT fixed here, and deliberately not attempted (separate, pre-existing, out-of-scope defect,
 * reported to the card owner): inventory.cjs's whitelist was ALSO never widened for GH #486
 * U2a/U2b's two keys (`hyperlinkRemoveNoteSafeBridge`/`hyperlinkRemoveFieldBridge`) -- the SAME
 * gap, on a capability that is not this unit's. If that diagnosis is correct, GH486 U2a/U2b's
 * field-removal/note-safe-unwrap branches are likely unreachable in production on ANY runtime
 * today (primary.internalGate.hyperlinkRemoveFieldBridge/hyperlinkRemoveNoteSafeBridge always
 * read `undefined`) -- NOT independently confirmed end-to-end here (no fake-driver fixture
 * support for hyperlink FIELDS exists today either), reported as a named suspicion, not a
 * measured fact about that feature.
 */

const WORD10_RESIZE = DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS[0];
const WORD10_REPLACE = DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS[0];
const WORD7 = runtimeIdOf(DOCX_RUNTIME_7);
const ANCHOR = 'G0C group anchor';

const groupRow = (i, over = {}) => ({ part: 'body', paragraphIndex: 1, paragraph: ANCHOR, groupChildIndex: i, descr: null, title: null, cx: 914400, cy: 914400, drawingType: null, wrapType: null, json: null, ...over });
const paragraphs = () => [{ text: 'Body heading', level: 1, props: {} }, { text: ANCHOR, props: {} }];
const store = (over = {}) => createStore(paragraphs(), { doc: { images: [], groupShapeImages: [groupRow(0), groupRow(1)], ...over } });
const resizeOp = (over = {}) => ({ intent: 'set_image_size', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, widthEmu: 1000, heightEmu: 2000, ...over });
const replaceOp = (over = {}) => ({ intent: 'replace_image', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, source: 'data:image/png;base64,QQ==', ...over });

async function run(s, task, script = {}) {
  let t = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(task));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'gh485g0c', steps });
const status = (x, i = 0) => x.appliedOperations[i].status;
const evidence = (x, i = 0) => x.appliedOperations[i].evidence;

// ---- (1) SCHEMA: groupChildIndex is no longer UNKNOWN_FIELD ------------------------------------

test('SCHEMA GREEN: set_image_size with selector.groupChildIndex reaches the RUNTIME stage, like set_image_size by index -- no more UNKNOWN_FIELD', async () => {
  const tool = createDocxWriteTool({ createDriver: () => { throw new Error('must not be needed: the runtime stage stops first in this environment'); } });
  const ref = await tool.handler({ fileId: '1', task: { steps: [{ intent: 'set_image_size', selector: { index: 0 }, widthEmu: 1, heightEmu: 2 }] } });
  assert.equal(ref.stage, 'RUNTIME', JSON.stringify(ref));
  const r = await tool.handler({ fileId: '1', task: { steps: [resizeOp()] } });
  assert.notEqual(r.code, 'UNKNOWN_FIELD', JSON.stringify(r));
  assert.equal(r.stage, ref.stage, 'past validation, same stage as the by-index reference');
  assert.equal(r.code, ref.code);
});

test('SCHEMA GREEN: replace_image with selector.groupChildIndex reaches the RUNTIME stage -- no more UNKNOWN_FIELD', async () => {
  const tool = createDocxWriteTool({ createDriver: () => { throw new Error('must not be needed'); } });
  const ref = await tool.handler({ fileId: '1', task: { steps: [{ intent: 'set_image_size', selector: { index: 0 }, widthEmu: 1, heightEmu: 2 }] } });
  const r = await tool.handler({ fileId: '1', task: { steps: [replaceOp()] } });
  assert.notEqual(r.code, 'UNKNOWN_FIELD', JSON.stringify(r));
  assert.equal(r.stage, ref.stage);
  assert.equal(r.code, ref.code);
});

test('SCHEMA: groupChildIndex together with index still refuses -- NAMED, at the adapter (image.cjs), not UNKNOWN_FIELD at the schema (the XOR stays the family\'s own job)', () => {
  const p = planOperations(task(resizeOp({ selector: { paragraph: ANCHOR, groupChildIndex: 0, index: 0 } })));
  assert.equal(p.ok, false);
  assert.match(p.detail, /cannot name both index and groupChildIndex/);
});

test('SCHEMA: groupChildIndex on delete_image / set_image_wrap still refuses NAMED (unchanged -- this unit only widens the schema, not the per-intent support list)', () => {
  const del = planOperations(task({ intent: 'delete_image', selector: { paragraph: ANCHOR, groupChildIndex: 0 } }));
  assert.equal(del.ok, false);
  assert.match(del.detail, /group-child-delete-unsupported/);
  const wrap = planOperations(task({ intent: 'set_image_wrap', selector: { paragraph: ANCHOR, groupChildIndex: 0 }, wrap: 'square' }));
  assert.equal(wrap.ok, false);
  assert.match(wrap.detail, /group-child-wrap-unsupported/);
});

// ---- (2) RUNTIME GATE: pre-dispatch NAMED refusal, never DISPATCHED_OUTCOME_UNKNOWN -----------

test('driver second line: internalWriteRefusal refuses bridgeGroupChildImageResize off the word /10 list, named, dispatched:false', () => {
  for (const rt of [WORD7, 'unknown-runtime', null]) {
    const r = driverModule.internalWriteRefusal({ meta: { bridgeGroupChildImageResize: true } }, rt);
    assert.deepEqual([r.ok, r.dispatched, r.outcome], [false, false, 'gh485u3-group-child-image-resize-runtime-not-proven'], String(rt));
  }
  assert.equal(driverModule.internalWriteRefusal({ meta: { bridgeGroupChildImageResize: true } }, WORD10_RESIZE), null, 'the proven word /10 runtime: let through');
  assert.equal(driverModule.internalWriteRefusal({ meta: {} }, WORD7), null, 'a non-group-child command is not touched');
});

test('driver second line: internalWriteRefusal refuses bridgeGroupChildImageReplace off the word /10 list, named, dispatched:false', () => {
  for (const rt of [WORD7, 'unknown-runtime', null]) {
    const r = driverModule.internalWriteRefusal({ meta: { bridgeGroupChildImageReplace: true } }, rt);
    assert.deepEqual([r.ok, r.dispatched, r.outcome], [false, false, 'gh485u3-group-child-image-replace-runtime-not-proven'], String(rt));
  }
  assert.equal(driverModule.internalWriteRefusal({ meta: { bridgeGroupChildImageReplace: true } }, WORD10_REPLACE), null, 'the proven word /10 runtime: let through');
});

test('driver dispatch(): a resize command reaching dispatch off word /7 is refused BEFORE anything is sent', async () => {
  const d = driverModule.createEuroOfficeDocxDriver({ url: 'http://unused.invalid', user: 'u', pass: 'p', loadPlaywright: () => ({ ok: false }) });
  const r = await d.dispatch(null, { kind: 'callCommand', body: 'return 1;', meta: { family: 'image', action: 'imageSetSizeGroupChild', bridgeGroupChildImageResize: true } });
  assert.deepEqual([r.ok, r.dispatched, r.outcome], [false, false, 'gh485u3-group-child-image-resize-runtime-not-proven']);
});

test('driver dispatch(): a replace command reaching dispatch off word /7 is refused BEFORE anything is sent', async () => {
  const d = driverModule.createEuroOfficeDocxDriver({ url: 'http://unused.invalid', user: 'u', pass: 'p', loadPlaywright: () => ({ ok: false }) });
  const r = await d.dispatch(null, { kind: 'callCommand', body: 'return 1;', meta: { family: 'image', action: 'imageReplaceGroupChild', bridgeGroupChildImageReplace: true } });
  assert.deepEqual([r.ok, r.dispatched, r.outcome], [false, false, 'gh485u3-group-child-image-replace-runtime-not-proven']);
});

// ---- (2b) FULL PIPELINE (fake driver), word /7: FAILED (not DISPATCHED_OUTCOME_UNKNOWN), 0 writes
//
// The evidence shape below ({stage:'classification', state:'FAIL_CLOSED', evidence:{reason}}) is
// MEASURED directly (a throwaway run against this exact fixture/runtime, printed and read back --
// not guessed from the family's own code or from the driver-level mechanism's naming).

test('NEG (full pipeline, word /7): set_image_size groupChildIndex:0 -- FAILED at the classification stage (never DISPATCHED_OUTCOME_UNKNOWN), named reason, 0 dispatch/writes/commands, stored doc unchanged', async () => {
  const s = store();
  const snapshotBefore = JSON.stringify(s.durable);
  const { x, m, driver } = await run(s, task(resizeOp()), { runtime: WORD7 });
  assert.equal(status(x), OPERATION_STATUS.FAILED, JSON.stringify(x.appliedOperations));
  assert.equal(evidence(x).stage, 'classification');
  assert.equal(evidence(x).evidence.reason, 'group-child-image-resize-bridge-write-runtime-not-proven');
  assert.deepEqual([m.writes, m.commands], [0, 0]);
  assert.equal(driver.calls.dispatch, 0, 'never even reached dispatch -- the adapter refused before dispatchQueue ran');
  assert.equal(driver.calls.refusedInternal || 0, 0, 'the driver-level second line was not reached either -- the adapter gate fired first');
  assert.equal(JSON.stringify(s.durable), snapshotBefore, 'nothing written');
});

test('NEG (full pipeline, word /7): replace_image groupChildIndex:0 -- FAILED at the classification stage (never DISPATCHED_OUTCOME_UNKNOWN), named reason, 0 dispatch/writes/commands, stored doc unchanged', async () => {
  const s = store();
  const snapshotBefore = JSON.stringify(s.durable);
  const { x, m, driver } = await run(s, task(replaceOp()), { runtime: WORD7 });
  assert.equal(status(x), OPERATION_STATUS.FAILED, JSON.stringify(x.appliedOperations));
  assert.equal(evidence(x).stage, 'classification');
  assert.equal(evidence(x).evidence.reason, 'group-child-image-replace-bridge-write-runtime-not-proven');
  assert.deepEqual([m.writes, m.commands], [0, 0]);
  assert.equal(driver.calls.dispatch, 0, 'never even reached dispatch -- the adapter refused before dispatchQueue ran');
  assert.equal(driver.calls.refusedInternal || 0, 0, 'the driver-level second line was not reached either -- the adapter gate fired first');
  assert.equal(JSON.stringify(s.durable), snapshotBefore, 'nothing written');
});

// ---- (2c) FULL PIPELINE (fake driver), word /10: NOT refused pre-dispatch (reaches dispatch) ---
//
// NEM-MERT, nevesitve: the fake driver (test/fakes/fake-docx-driver.cjs) has no mutation support
// for the 'imageSetSizeGroupChild'/'imageReplaceGroupChild' actions (grep confirms zero matches) --
// a positive case on this fake therefore cannot be asserted all the way to APPLIED/a changed
// groupShapeImages row. What CAN be asserted, and is the exact boundary of this unit's own fix:
// the runtime gate (internalWriteRefusal) does NOT refuse on the proven runtime, so the command
// reaches the driver's dispatch() past the pre-dispatch check (refusedInternal stays 0, the
// generic fake fallback `{ok:true, dispatched:true}` is reached and the generation bumps).

test('POS (full pipeline, word /10): set_image_size groupChildIndex:0 is NOT refused pre-dispatch on the proven runtime -- reaches dispatch (MEASURED: DISPATCHED_OUTCOME_UNKNOWN, since the fake has no mutation support for this action -- the L1 re-read finds cx/cy unchanged; this is the fake fixture\'s own limit, not a FAILED/refusal)', async () => {
  const s = store();
  const { driver, x } = await run(s, task(resizeOp()), { runtime: WORD10_RESIZE });
  assert.equal(driver.calls.refusedInternal || 0, 0, JSON.stringify(x.appliedOperations));
  assert.equal(driver.calls.dispatch, 1);
  assert.equal(status(x), OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN, JSON.stringify(x.appliedOperations));
});

test('POS (full pipeline, word /10): replace_image groupChildIndex:0 is NOT refused pre-dispatch on the proven runtime -- reaches dispatch and APPLIES (replace_image\'s own classify() never requires SATISFIED, the SAME idempotent-always-APPLY semantics the non-group replace_image already has)', async () => {
  const s = store();
  const { driver, x } = await run(s, task(replaceOp()), { runtime: WORD10_REPLACE });
  assert.equal(driver.calls.refusedInternal || 0, 0, JSON.stringify(x.appliedOperations));
  assert.equal(driver.calls.dispatch, 1);
  assert.equal(status(x), OPERATION_STATUS.APPLIED, JSON.stringify(x.appliedOperations));
});
