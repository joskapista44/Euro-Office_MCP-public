'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

/**
 * GH #428 B3 (review decision on this card, point 1, v2): `adapter.cjs`'s `adapterProtectionGate`
 * is decisive for EVERY DOCX write operation -- including a family that does NOT import
 * EXACT_PARAGRAPH_LOOKUP at all (`insert_table`, which has no protection awareness of its own) --
 * through the REAL product endpoint (docx_execute_task, fake driver, no DS session), the SAME
 * reason docx-gh418-preflight-decisive.test.cjs gives for testing end-to-end rather than the
 * adapter directly: the adapter-only path cannot prove the SERVER-level preflight loop actually
 * calls the hook and stops ALL dispatch before any step runs.
 *
 * THE CASE THE REVIEW NAMED (point 1): a REAL document object whose OWN `protection` field is the
 * whole-value `'UNOBSERVABLE:<reason>'` string -- a CONFIRMED failure of specifically the
 * protection read, document read otherwise intact. This is DIFFERENT from `document === null` (a
 * totally failed document read, which docx-gh418-preflight-decisive.test.cjs's own sibling tests
 * already cover at the end-to-end level for `revision-state-unobservable`, and which this card's
 * own `protectionRefusal` deliberately does NOT fire on -- see its header comment). Without this
 * gate, `insert_table` (no protection awareness) would classify APPLY and, on prod, dispatch for
 * real on a document whose protection state could not be confirmed -- the owner's own 4th
 * requirement: "unknown or unprovable protection state stays fail-closed."
 */

const FILE = '1428640';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const TARGET = 'GH428B3 rewrite target';
const paragraphs = () => [{ text: 'GH428B3 image paragraph', props: PLAIN }, { text: TARGET, props: PLAIN }];
const image = (over = {}) => ({ index: 1, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: 'GH428B3 image paragraph', ...over });

const TASK = {
  steps: [
    { intent: 'set_image_size', selector: { index: 1 }, widthEmu: 1000, heightEmu: 2000 },
    { intent: 'rewrite_paragraph', selector: { text: TARGET }, text: 'GH428B3 rewrite target CHANGED' },
  ],
};

const PROTECTED = { present: true, edit: 'readOnly', enforcement: true, rawEdit: 3 };
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const UNOBSERVABLE = 'UNOBSERVABLE:protection: boom';

function productRaw(script) {
  const store = createStore(paragraphs(), { doc: { images: [image()] } });
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true, ...script }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });
  return { store, tool, writes: () => store.saves, opens: () => drivers.reduce((n, d) => n + d.calls.open, 0), dispatches: () => drivers.reduce((n, d) => n + d.calls.dispatch, 0) };
}
function product(protection) { return productRaw({ protection }); }

// THE CASE THE REVIEW NAMED, SINGLE STEP, NO PROTECTION AWARENESS OF ITS OWN (insert_table, same
// un-gated-family convention docx-gh418-preflight-decisive.test.cjs's own v4 tests use).
for (const [label, protection] of [['document-protected', PROTECTED], ['protection-state-unobservable', UNOBSERVABLE]]) {
  test(`GH #428 B3: a SINGLE insert_table step on a document whose protection is ${label} is refused with that exact reason, 0 dispatch`, async () => {
    const p = product(protection);
    const task = { steps: [{ intent: 'insert_table', selector: { afterParagraph: 'GH428B3 image paragraph' }, rows: 1, cols: 1 }] };
    const r = await p.tool.handler({ fileId: FILE, task });
    assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
    assert.equal(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
    assert.match(r.reason, new RegExp(`${label}$`));
    assert.equal(p.dispatches(), 0);
    assert.equal(p.writes(), 0);
    assert.equal(r.operations[0].status, 'FAILED', JSON.stringify(r.operations[0]));
    assert.equal(r.operations[0].failure.reason, label);
    // GH #428 B4 v2 (the review decision's own LIVE check, point 1): editType must reach the
    // per-operation failure -- before this card's own write-tools.cjs whitelist fix, it was
    // computed (paragraph-lookup.cjs's protectionRefusal) but never left the server at all.
    if (label === 'document-protected') assert.equal(r.operations[0].failure.editType, protection.edit);
    else assert.equal(r.operations[0].failure.editType, undefined, 'the unobservable case carries no editType -- the field was never read, not misread');
  });
}

// the TWO-STEP task (set_image_size, un-gated + rewrite_paragraph, gated): proves the protection
// gate fires BEFORE any step is classified, the SAME before-any-family's-own-classify() shape the
// GH #418 adapter-level gate already proves on its own sibling reasons.
test('GH #428 B3: [set_image_size, rewrite_paragraph] task refused WHOLE at step 0 (the un-gated step), 0 dispatch -- document-protected is decisive', async () => {
  const p = product(PROTECTED);
  const r = await p.tool.handler({ fileId: FILE, task: TASK });
  assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
  assert.equal(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
  assert.match(r.reason, /document-protected$/);
  assert.ok(p.opens() >= 1, 'the planning observation itself needs one session open');
  assert.equal(p.dispatches(), 0);
  assert.equal(p.writes(), 0);
  assert.equal(r.operations[0].status, 'FAILED', JSON.stringify(r.operations[0]));
  assert.equal(r.operations[0].failure.reason, 'document-protected');
  assert.equal(r.operations[1].status, 'SKIPPED_DUE_TO_PRIOR_FAILURE', JSON.stringify(r.operations[1]));
});

// POSITIVE CONTROL / NEG. KONTROLL: the SAME task, on a confirmed-UNPROTECTED document, is NOT
// preflight-refused -- proves the refusal above is the protection state doing something, not the
// task shape itself being unrunnable in preflight.
test('GH #428 B3 NEG. KONTROLL: the SAME task on a confirmed-UNPROTECTED document is NOT preflight-refused', async () => {
  const p = product(UNPROTECTED);
  const r = await p.tool.handler({ fileId: FILE, task: TASK });
  assert.notEqual(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
  assert.ok(p.opens() > 0, 'a confirmed-unprotected document must actually open a session and dispatch, past the preflight stage');
});

// a document whose protection was never requested at all (the SAME absent-field shape every
// pre-existing test, before this card, already exercised) must not become preflight-decisive
// either -- paragraph-lookup.cjs's own `protectionRefusal` already proves this at the unit level
// (docx-gh428-protection-write-gate.test.cjs); this is the end-to-end confirmation.
test('GH #428 B3: protection never requested at all -- the task is NOT preflight-refused (backward compatibility)', async () => {
  const p = product(undefined);
  const r = await p.tool.handler({ fileId: FILE, task: TASK });
  assert.notEqual(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
  assert.ok(p.opens() > 0);
});

// ---- GH #428 B3 v3 (review decision on this card, point 1b): the document-read-failed fallback ----

// a document whose OWN READ failed entirely (document === null) on a family with NO protection
// awareness of its own -- WITHOUT the v3 fallback this would classify APPLY and dispatch for real
// on a document whose protection state could not be confirmed at all. This is the exact case the
// review named.
//
// GH #479 U11.3c-2 (a LATER card, not this one): `insert_table` (table-insert.cjs) no longer
// exercises the v3 fallback for THIS specific input. Its own classify() now carries the SAME
// trackChangesRefusal-wrapping copy the 8 EXACT_PARAGRAPH_LOOKUP-based families already had (the
// fix for a DIFFERENT, narrower gap: a non-boolean trackModeOn while `document` itself is a valid
// object) -- and that copy's own `trackChangesRefusal` call ALSO fires on `document === null`
// (paragraph-lookup.cjs's own header comment: a totally failed read is refused the SAME way as a
// malformed trackChanges field, by design, matching every one of the 8 sibling families).
// `insert_table` therefore now reaches FAIL_CLOSED (`revision-state-unobservable`) on its OWN,
// inside classify() -- exactly the SAME shape `remove_bookmark` already shows in the NEG. KONTROLL
// right below (bookmarks-unreadable) -- so it no longer reaches this test's own v3 fallback at all
// (the fallback only runs when the family's own result was NOT already FAIL_CLOSED). The outcome
// (preflight-fail-closed, 0 dispatch) is unchanged -- only the NAME changed, from a reason this
// gate's own fallback supplied to a reason the family's own classify() now supplies directly.
// `revision-state-unobservable` is decisive too (preflightDecisive already names it, alongside
// `protection-state-unobservable`), so the whole-task refusal shape this test proves is unchanged.
test('GH #428 B3 v3: document === null (a totally failed read) + a SINGLE insert_table step now refuses revision-state-unobservable (its own classify(), not the v3 fallback), 0 dispatch', async () => {
  const p = productRaw({ docUnreadable: true });
  const task = { steps: [{ intent: 'insert_table', selector: { afterParagraph: 'GH428B3 image paragraph' }, rows: 1, cols: 1 }] };
  const r = await p.tool.handler({ fileId: FILE, task });
  assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
  assert.equal(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
  assert.match(r.reason, /revision-state-unobservable$/);
  assert.equal(p.dispatches(), 0);
  assert.equal(p.writes(), 0);
  assert.equal(r.operations[0].status, 'FAILED', JSON.stringify(r.operations[0]));
  assert.equal(r.operations[0].failure.reason, 'revision-state-unobservable');
});

// the SAME document === null, but on a family that DOES check the document itself and already
// fails for ITS OWN, more specific reason (rich.cjs's remove_bookmark, bookmarksNamed()) -- the
// v3 fallback must NOT mask it: the family's own name wins, unchanged, because the fallback only
// runs AFTER the family's own classify() and only when that result was not already FAIL_CLOSED.
test('GH #428 B3 v3 NEG. KONTROLL: document === null on a family that already refuses for its OWN reason (bookmarks-unreadable) keeps that name, NOT protection-state-unobservable', async () => {
  const p = productRaw({ docUnreadable: true });
  const task = { steps: [{ intent: 'remove_bookmark', name: 'bm1' }] };
  const r = await p.tool.handler({ fileId: FILE, task });
  // bookmarks-unreadable is a per-operation FAIL_CLOSED, not a preflightDecisive reason (it never
  // was, before this card either) -- for a single-step task that still means 0 dispatch and a
  // refused result, just under the executor's own 'operation-fail-closed' label rather than
  // 'preflight-fail-closed'. The claim this test makes is narrower and more important: the NAME
  // stays bookmarks-unreadable, never overwritten by the v3 fallback.
  assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
  assert.match(r.reason, /bookmarks-unreadable$/);
  assert.equal(p.dispatches(), 0);
  assert.equal(r.operations[0].failure.reason, 'bookmarks-unreadable');
});
