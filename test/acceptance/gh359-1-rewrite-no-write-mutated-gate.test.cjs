'use strict';

const { HANDSHAKE_BODY } = require('../../src/core/runtime-identity.cjs');
const test = require('node:test');
const { after } = test;
const assert = require('node:assert/strict');

const drv = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #359 (1) 1/2: a `rewrite_paragraph` dispatch that never wrote (`commandBody`'s named no-write
 * reasons, docx-driver-rewrite-named-reason-vm.test.cjs) must not demand a save-ack at close() --
 * the MULTIRUN shape, measured live on a production Document Server, had the write-free dispatch
 * marked `state.mutated = true` unconditionally, so close() reported `mutated-without-observed-
 * save` and the cleanup FAILED even though nothing was ever written.
 *
 * This harness is `test/acceptance/m7-docx-save-ack-driver.test.cjs`'s own fake Playwright
 * environment, DUPLICATED here (that file's own header explains why: a module-local env is not
 * importable across a separate unit's test file) with ONE addition: the command branch of the fake
 * frame's `evaluate()` returns a scripted `result` instead of a hardcoded `null`, so a test can
 * choose what `commandBody` is claimed to have returned without running any real JS. m7's own write()
 * helper and its existing tests are untouched (they still dispatch with no `meta` at all, so
 * `rewroteNothing` in docx-driver.cjs's dispatch() is unreachable for them and `state.mutated` is set
 * exactly as before -- this file's first test is the explicit proof of that).
 */

const frame = msg => '42' + JSON.stringify(['message', msg]);
const auth = () => frame({ type: 'auth', result: 1 });
const isSaveLock = sync => frame({ type: 'isSaveLock', syncChangesIndex: sync });
const saveLock = granted => frame({ type: 'saveLock', saveLock: !granted });
const saveChanges = (start, end) => frame({ type: 'saveChanges', changes: '[]', startSaveChanges: start, endSaveChanges: end });

const DS_URL = 'wss://ds.example/9.3.4-x/doc/42/c/?shardkey=KEY1&EIO=4&transport=websocket';
const CONFIG = { documentServerUrl: 'https://ds.example/', document: { key: 'KEY1', url: 'https://ds.example/doc.docx' } };

function fakeWs(url) {
  return { url: () => url, handlers: {}, on(ev, cb) { this.handlers[ev] = cb; }, emit(ev, payload) { this.handlers[ev] && this.handlers[ev]({ payload }); } };
}

function fakeDriverEnv({ canSave = false } = {}) {
  const log = [];
  const ctl = { canSave, log, wsHandler: null, nextResult: null };
  const frameObj = {
    url: () => 'https://ds.example/9.3.4-x/web-apps/apps/documenteditor/main/index.html',
    evaluate: async (fn, arg) => {
      if (arg && arg.body === HANDSHAKE_BODY) { log.push('handshake'); return { ok: true, outcome: 'command-completed', result: null }; }
      // the ONLY change from m7-docx-save-ack-driver.test.cjs's own copy of this fake: a
      // test-scripted result (ctl.nextResult) instead of a hardcoded null, so the dispatch()
      // mutated-gate (keyed on command.meta.family/action and this exact string) can be driven.
      if (arg && arg.body) { log.push('command'); return { ok: true, outcome: 'command-completed', result: ctl.nextResult }; }
      const src = String(fn);
      if (src.includes('asc_isDocumentCanSave')) { log.push('canSave'); return { ok: true, canSave: ctl.canSave }; }
      return true; // the open condition: a non-empty live projection
    },
  };
  const page = {
    on(ev, cb) { if (ev === 'websocket') ctl.wsHandler = cb; },
    goto: async () => {}, waitForFunction: async () => {}, waitForTimeout: async () => {},
    frames: () => [frameObj],
    evaluate: async fn => {
      if (String(fn).includes('requestClose')) { log.push('requestClose'); if (ctl.onRequestClose) ctl.onRequestClose(); }
      return { ok: true, detail: 'requestClose-called' };
    },
  };
  const browser = { newPage: async () => page, close: async () => { log.push('browser-close'); if (ctl.ws && ctl.ws.handlers.close) ctl.ws.handlers.close(); } };
  return { ctl, loadPlaywright: () => ({ ok: true, pw: { chromium: { launch: async () => browser } } }) };
}

const opened = [];
after(async () => { for (const d of opened) await d.close().catch(() => {}); });

async function openFakeDriver(env, opts = {}) {
  const realFetch = globalThis.fetch;
  globalThis.fetch = async () => ({ ok: true, json: async () => ({ ocs: { data: CONFIG } }) });
  try {
    const d = drv.createEuroOfficeDocxDriver({ url: 'https://nc.example', user: 'u', pass: 'p', loadPlaywright: env.loadPlaywright, pollMs: 5,
      closeAckTimeoutMs: 200, forceSaveAckTimeoutMs: 300, forceSaveConfirmTimeoutMs: 200, ...opts });
    opened.push(d);
    const r = await d.open({ fileId: '1' });
    assert.equal(r.ok, true, r.detail);
    if (env.ctl.wsHandler) { env.ctl.ws = fakeWs(DS_URL); env.ctl.wsHandler(env.ctl.ws); env.ctl.ws.emit('framereceived', auth()); }
    return d;
  } finally { globalThis.fetch = realFetch; }
}

/** A dispatch the m7 harness's own `write()` makes -- no `meta` at all. Kept byte-identical to m7's
 * helper (not imported, same reason m7 itself does not import from a sibling file) as the negative
 * control: this path must be UNCHANGED by the GH #359 fix. */
const writeNoMeta = d => d.dispatch(null, { kind: 'callCommand', body: 'return 1;' });

/** A rewrite_paragraph-shaped dispatch, with the family/action meta the real adapter's `lower()`
 * attaches (text.cjs:229-233) -- the only shape the new gate inspects. */
const writeRewrite = (d, env, result) => { env.ctl.nextResult = result; return d.dispatch(null, { kind: 'callCommand', body: 'commandBody-source-elided-in-this-fake', meta: { family: 'text', action: 'rewrite', oldText: 'x', newText: 'y' } }); };

// --- negative control: the pre-existing, meta-less write path is byte-for-byte unchanged ---------

test('unchanged control: a dispatch with no meta at all still unconditionally mutates (m7\'s own write()) -- close() still demands a save-ack', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  await writeNoMeta(d);
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

// --- the fix: a rewrite_paragraph dispatch that reports a NAMED no-write reason does not mutate ---

test('GH #359 (1) FIX: a rewrite_paragraph dispatch whose commandBody reports a named no-write reason (the MULTIRUN shape) does NOT demand a save-ack -- close() succeeds with no observed save', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  const dispatchResult = await writeRewrite(d, env, 'rewrite-live-range-text-mismatch');
  assert.equal(dispatchResult.ok, true, 'the body ran to completion (command-completed); this is a REPORTED outcome, not a transport failure');
  // review #ref, point 1: the REAL driver's dispatch() return must carry the named reason itself
  // (not just suppress the mutated gate) -- a LIVE run needs this to know WHICH guard fired.
  assert.equal(dispatchResult.reason, 'rewrite-live-range-text-mismatch');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.state, r.saveAck.reason], [true, 'verified', 'no-save-traffic']);
});

test('every one of REWRITE_NO_WRITE_REASONS suppresses the mutated gate, not just the MULTIRUN one', async () => {
  const { REWRITE_NO_WRITE_REASONS } = require('../../src/adapters/docx/families/text.cjs');
  for (const reason of REWRITE_NO_WRITE_REASONS) {
    const env = fakeDriverEnv();
    const d = await openFakeDriver(env);
    await writeRewrite(d, env, reason);
    const r = await d.close();
    assert.deepEqual([r.ok, r.saveAck.reason], [true, 'no-save-traffic'], `reason ${reason} should not have required a save-ack`);
  }
});

// --- core mutationCertainty (an owner-authorized core decision): the SAME gate, generalized to a
// SECOND family -- set_content_control_value's own commandBody, the real meta lower() attaches
// (content-control-value.cjs:228). Proves NO_WRITE_REASON_FAMILIES is a real registry, not a
// rename of the text-only check: this family was NEVER covered before this round. ---

const writeContentControlValue = (d, env, result) => { env.ctl.nextResult = result; return d.dispatch(null, { kind: 'callCommand', body: 'commandBody-source-elided-in-this-fake', meta: { family: 'contentControlValue', action: 'setContentControlValue', tag: 'T', controlType: 'richText', value: 'x' } }); };

test('core mutationCertainty FIX: a set_content_control_value dispatch whose commandBody reports a named no-write reason does NOT demand a save-ack, and the reason reaches dispatchResult.reason', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  const dispatchResult = await writeContentControlValue(d, env, 'content-control-value-live-tag-not-unique');
  assert.equal(dispatchResult.ok, true);
  assert.equal(dispatchResult.reason, 'content-control-value-live-tag-not-unique');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.state, r.saveAck.reason], [true, 'verified', 'no-save-traffic']);
});

test('every one of CONTENT_CONTROL_VALUE_NO_WRITE_REASONS suppresses the mutated gate', async () => {
  const { CONTENT_CONTROL_VALUE_NO_WRITE_REASONS } = require('../../src/adapters/docx/families/content-control-value.cjs');
  for (const reason of CONTENT_CONTROL_VALUE_NO_WRITE_REASONS) {
    const env = fakeDriverEnv();
    const d = await openFakeDriver(env);
    await writeContentControlValue(d, env, reason);
    const r = await d.close();
    assert.deepEqual([r.ok, r.saveAck.reason], [true, 'no-save-traffic'], `reason ${reason} should not have required a save-ack`);
  }
});

test("NEGATIVE CONTROL: a set_content_control_value dispatch that reports 'ok' (a real write happened) still mutates -- the lifted reason ('ok' itself, the SAME behaviour the text:rewrite family already has and was never asserted before) never suppresses the gate, only membership in the family's own no-write list does", async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  const dispatchResult = await writeContentControlValue(d, env, 'ok');
  assert.equal(dispatchResult.reason, 'ok');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

test('NEGATIVE CONTROL: an UNLISTED family/action (not in NO_WRITE_REASON_FAMILIES) still unconditionally mutates, even when its own result string happens to equal a DIFFERENT family\'s named reason', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  env.ctl.nextResult = 'rewrite-live-range-text-mismatch'; // text's own reason, wrong family here
  await d.dispatch(null, { kind: 'callCommand', body: 'elided', meta: { family: 'something-else', action: 'unrelated' } });
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

// --- negative controls on the fix itself: a genuine write, or a post-write rollback failure, must still mutate ---

test("NEGATIVE CONTROL: a rewrite_paragraph dispatch that reports 'ok' (a real write happened) still mutates -- close() still demands a save-ack", async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  await writeRewrite(d, env, 'ok');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

test("NEGATIVE CONTROL (review #ref point 2): a rewrite_paragraph dispatch that reports 'rewrite-live-addtext-failed' still mutates -- AddText IS the mutating call, a `!== true` return is not proof nothing was inserted", async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  await writeRewrite(d, env, 'rewrite-live-addtext-failed');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

test('NEGATIVE CONTROL: a rewrite_paragraph dispatch that reports a post-AddText rollback reason (text.cjs:273) still mutates -- a best-effort in-editor rollback is not proof nothing was ever written', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  await writeRewrite(d, env, 'rewrite-live-rollback-inserted-text-mismatch');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

test('NEGATIVE CONTROL: the no-write gate is scoped to family:text/action:rewrite -- the SAME result string on a different family/action still mutates', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  env.ctl.nextResult = 'rewrite-live-range-text-mismatch';
  await d.dispatch(null, { kind: 'callCommand', body: 'x', meta: { family: 'table', action: 'cell' } });
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

test('NEGATIVE CONTROL: an unrecognised result string on a rewrite_paragraph dispatch still mutates -- the gate is an allowlist, not "anything non-ok"', async () => {
  const env = fakeDriverEnv();
  const d = await openFakeDriver(env);
  await writeRewrite(d, env, 'some-future-guard-not-yet-catalogued');
  const r = await d.close();
  assert.deepEqual([r.ok, r.saveAck.reason], [false, 'mutated-without-observed-save']);
});

// --- review #ref, point 1: the named reason must reach appliedOperations[0].uncertainty.dispatch-
//     Evidence.reason through the REAL executor pipeline (classifyDispatchAttempt/validateUncertainty),
//     not just the driver in isolation. The driver tested above has no commandBody string to run, so
//     this uses the FAKE adapter-level driver (test/fakes/fake-docx-driver.cjs), whose dispatch() now
//     scripts the same `reason` field the real driver's generic dispatch() branch adds (docx-driver.cjs,
//     this unit's own fix) -- the wiring under test is core/execution/{executor,uncertainty,result}.cjs,
//     identical for either driver, since handle.dispatch() (core/session/handle.cjs:46) is a raw
//     passthrough to whatever the driver returns. ------------------------------------------------------

{
  const { withSession } = require('../../src/core/session/lifecycle.cjs');
  const { createExecutor } = require('../../src/core/execution/executor.cjs');
  const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
  const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const { createStore, createFakeDocxDriver, htmlOf } = require('../fakes/fake-docx-driver.cjs');

  const PROPS = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 11, language: 'hu-HU' };
  const OLD_TEXT = 'GH359-1 reason-propagation target';
  const paragraphs = () => [{ text: 'Intro.', props: PROPS }, { text: OLD_TEXT, props: PROPS }, { text: 'Closing.', props: PROPS }];
  const selectorFor = ps => {
    const primary = normalizeInventory({ html: htmlOf(ps), paragraphs: ps });
    const b = primary.blocks.find(x => x.text === OLD_TEXT);
    return { text: OLD_TEXT, kind: b.kind, before: b.locator.context.before, after: b.locator.context.after };
  };

  async function runRewrite(reason) {
    let t = 0;
    const ps = paragraphs();
    const driver = createFakeDocxDriver(createStore(ps), { fault: 'ignore', rewriteDispatchReason: reason });
    const task = { id: 'gh359-1-reason', steps: [{ intent: 'rewrite_paragraph', selector: selectorFor(ps), text: 'replacement' }] };
    const options = { driver, fileId: 'disposable', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
    return withSession(options, docxAdapter, createExecutor(task));
  }

  // GH #359 (1) review #ref point 1 established that the reason reaches
  // appliedOperations[0] end-to-end; core mutationCertainty (an owner-authorized core decision)
  // supersedes the STATUS this scenario produces -- `fault: 'ignore'` means applyRewrite() never
  // touches the store, so the fresh L1 verify-read genuinely proves `unchanged: true` alongside the
  // listed reason. Both of NAMED-NO-WRITE CERTAINTY's two conditions hold, so this is now FAILED/
  // CERTAIN_NONE (e.uncertainty is null for that status; the reason moves to e.evidence.reason,
  // uncertainty.cjs/executor.cjs's own merge of orchestrate.cjs's L1 evidence with the reason).
  test('core mutationCertainty: a no-write reason on dispatch, with verify proving the target unchanged, reaches appliedOperations[0] as FAILED/CERTAIN_NONE with the reason on evidence.reason', async () => {
    const result = await runRewrite('rewrite-live-range-text-mismatch');
    const e = result.execution.appliedOperations[0];
    assert.equal(e.status, OPERATION_STATUS.FAILED);
    assert.equal(e.uncertainty, null);
    assert.equal(e.evidence.reason, 'rewrite-live-range-text-mismatch');
  });

  test('NEGATIVE CONTROL: a different named reason propagates as itself, not a fixed string -- the field carries the actual value, not a boolean flag', async () => {
    const result = await runRewrite('rewrite-live-paragraph-text-not-unique');
    const e = result.execution.appliedOperations[0];
    assert.equal(e.status, OPERATION_STATUS.FAILED);
    assert.equal(e.evidence.reason, 'rewrite-live-paragraph-text-not-unique');
  });

  test('NEGATIVE CONTROL: no scripted reason at all (the pre-fix shape) still reaches dispatchEvidence as undefined/absent, not a stale leftover value', async () => {
    let t = 0;
    const ps = paragraphs();
    const driver = createFakeDocxDriver(createStore(ps), { fault: 'ignore' });
    const task = { id: 'gh359-1-no-reason', steps: [{ intent: 'rewrite_paragraph', selector: selectorFor(ps), text: 'replacement' }] };
    const options = { driver, fileId: 'disposable', now: () => (t += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
    const result = await withSession(options, docxAdapter, createExecutor(task));
    const e = result.execution.appliedOperations[0];
    assert.equal(e.status, OPERATION_STATUS.DISPATCHED_OUTCOME_UNKNOWN);
    assert.equal(e.uncertainty.dispatchEvidence.reason, undefined);
  });

  // RED CONTROL (review, pre-LIVE, on internal tracker comment #ref): a TWIN occurrence of oldText
  // elsewhere in the document, left untouched, keeps an after-only "oldCount>=1, newCount===0"
  // read satisfied even while the ACTUAL target was corrupted into a third, unrelated text.
  // `unchanged` must compare the BEFORE and AFTER occurrence counts, not read AFTER alone.
  //
  // This is a DIRECT unit test of text.cjs's exported `verifyPrimitive`, not a full
  // withSession+executor run: a genuine exact-text twin ALSO trips a separate, pre-existing,
  // unrelated guard at classify() time (classifyResolvedTarget's attachTo()-uniqueness check,
  // `field-state-unobservable` -- inventory.cjs's live-node-to-parsed-node text match is
  // non-unique for either twin, so BOTH get `inline: null` and classify() refuses before any
  // dispatch). That guard is correct and untouched by this review; it simply makes the twin-text
  // shape unreachable through the FULL pipeline, so the regression under review (in verifyPrimitive
  // itself) is tested at the layer it actually lives in, exactly as this file's other
  // content-control-branch RED controls already do.
  test('RED CONTROL (review #ref), direct verifyPrimitive: a twin occurrence of oldText elsewhere must not mask the targeted paragraph actually changing -- unchanged:false', () => {
    const { verifyPrimitive } = require('../../src/adapters/docx/families/text.cjs');
    const TARGET_TEXT = 'TWIN-REVIEW target paragraph text';
    const blockWith = text => ({ kind: 'paragraph', text, locator: { context: { before: '', after: '' } } });
    const before = { primary: { blocks: [
      blockWith('Intro.'),
      { ...blockWith(TARGET_TEXT), locator: { context: { before: 'Intro.', after: 'Middle.' } } }, // dispatch target
      blockWith('Middle.'),
      { ...blockWith(TARGET_TEXT), locator: { context: { before: 'Middle.', after: 'Closing.' } } }, // untouched twin
      blockWith('Closing.'),
    ] } };
    // the write did not land as requested, but it DID touch the live document -- a real failure
    // mode (e.g. a run-boundary miscalculation), not a true no-op. The untouched twin keeps an
    // after-only count read fooled (oldCount(after) stays >=1, newCount(after) stays 0).
    const after = { primary: { blocks: [
      blockWith('Intro.'),
      blockWith('CORRUPTED BY A FAILED WRITE'),
      blockWith('Middle.'),
      blockWith(TARGET_TEXT),
      blockWith('Closing.'),
    ] } };
    const op = { selector: { text: TARGET_TEXT, kind: 'paragraph', before: 'Intro.', after: 'Middle.' }, text: 'REPLACEMENT TEXT' };
    const r = verifyPrimitive(op, before, after);
    assert.equal(r.evidence.unchanged, false, JSON.stringify(r.evidence));
  });
}
