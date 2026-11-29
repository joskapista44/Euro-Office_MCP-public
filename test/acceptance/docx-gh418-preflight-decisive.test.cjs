'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

/**
 * GH #418 (P1): `adapter.cjs`'s `preflightDecisive` hook treats the three document-wide
 * tracked-changes refusal reasons (`document-track-changes-on-unsupported` /
 * `document-has-pending-revisions` / `revision-state-unobservable`) as DECISIVE, the SAME way
 * `list-continuation-*` already was (GH #392). Through the REAL product endpoint
 * (docx_execute_task, fake driver, no DS session) -- never the adapter directly, for the same
 * reason the #392 card gave: the adapter-only path cannot prove the SERVER-level preflight loop
 * (core/execution/executor.cjs) actually calls the hook and stops ALL dispatch before any step
 * runs.
 *
 * THE RISK THIS CLOSES: `families/image.cjs` (set_image_size / set_image_wrap / resize_shape /
 * resize_chart's siblings, plus delete_image/replace_image) does NOT import
 * EXACT_PARAGRAPH_LOOKUP and is not covered by `trackChangesRefusal` at all -- on its own it
 * would classify APPLY on a document whose track-changes state is a problem (set_image_size is
 * used here specifically because it IS simulated by the fake driver, unlike the two families
 * that import EXACT_PARAGRAPH_LOOKUP-adjacent conventions only in comments, table-insert.cjs/
 * image-insert.cjs -- neither has a fake-driver `apply*` counterpart to dispatch against, so
 * they cannot be used for an end-to-end test here; the UNGATED-ness is what matters, and
 * image.cjs is equally ungated). Paired with a SECOND step this card's write-gate DOES cover
 * (`rewrite_paragraph`), in ONE task.
 *
 * GH #418 v4 (a real LIVE finding on U3 R5, not a theoretical one): v3's shape was family-level
 * (`trackChangesRefusal` wrapped inside each of 8 families' own `classify()`) -- on prod, a
 * revision-pending document's write-side selector lookup fails for its OWN, UNRELATED reason
 * (`rewrite-terminal-identity-insufficient-selector`, since `GetText()` still includes
 * tracked-deleted text while `read_text`'s selector no longer does), which v3's per-family
 * wrapper never overrides (it only replaces a result that was NOT already FAIL_CLOSED, so a
 * more-specific pre-existing refusal is never masked -- the v2 fix) -- so that step's own
 * evidence.reason never became one `preflightDecisive` recognized, and an EARLIER, un-gated
 * step (table-insert, no wrapper at all) dispatched for real before the gated step's refusal
 * was ever reached. v4 (`adapter.cjs`'s `adapterTrackChangesGate`) moves the two reasons that
 * are a fact about the document itself up to `classifyOperation`, checked for EVERY operation
 * -- including the first, un-gated one -- BEFORE any family's own `classify()` runs: see
 * adapter.cjs's own doc comment for the full two-gap analysis and the named residual boundary
 * (`revision-state-unobservable` deliberately stays family-level).
 *
 * BEFORE v3: the preflight loop reached step 1 (add_footnote), saw it was not FAIL_CLOSED,
 * moved on; reached step 2 (rewrite_paragraph), saw FAIL_CLOSED, but treated it as non-decisive
 * -- so the preflight loop finished WITHOUT refusing the task, and the group-execution loop
 * below it would have dispatched step 1 for real.
 * AFTER v4: for `document-has-pending-revisions` / `document-track-changes-on-unsupported`,
 * step 1 (add_footnote) ITSELF is now FAIL_CLOSED with that reason -- the preflight loop
 * refuses the WHOLE task the moment it sees step 1, before step 2 is even classified.
 */

const FILE = '1418630';
const PLAIN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'hu-HU' };
const TARGET = 'GH418V3 rewrite target';
const paragraphs = () => [{ text: 'GH418V3 image paragraph', props: PLAIN }, { text: TARGET, props: PLAIN }];
const image = (over = {}) => ({ index: 1, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: 'GH418V3 image paragraph', ...over });

// GH #479 U10.3 / U10.5: set_image_size (and, later, the image delete / replace intents) are now exempt from
// `document-has-pending-revisions`, opened together with their L3 revision re-proof, so none of them exercises the
// adapter-level gate on its own any more. add_footnote -- a footnote ADD, still closed on a revised document (U10.11 opened add_footnote / edit_footer
// / update_table_of_contents), with a fake-driver counterpart -- keeps this test's original purpose.
// the un-gated first step: add_footnote for the two adapter-level reasons; for `revision-state-unobservable` (which stays FAMILY-level and is not part of the U10.11
// opening, that exemption covers `document-has-pending-revisions` only) edit_header -- the family with no trackChanges awareness of its own -- is still the un-gated step
// GH #479 U10.10 opened add_footnote too (for `document-has-pending-revisions` only), so no plannable intent is left that the adapter-level gate alone refuses for that reason: the
// pending-revisions label uses delete_paragraph (deferred to its family, which refuses with the same reason); add_footnote still exercises the adapter-level gate for track ON.
const ADD_STEP = label => (label === 'document-has-pending-revisions'
  ? { intent: 'format_text', selector: { text: 'GH418V3 image paragraph' }, format: { bold: true } }
  : label === 'document-track-changes-on-unsupported'
    // GH #479 U11.3f opened add_footnote under track mode ON (its family decides); add_endnote (same family, unmeasured) stays under the adapter-level blanket refusal and keeps this test's purpose (add_bookmark must be the only step of a task, so it cannot be a first step here).
    ? { intent: 'add_endnote', selector: { text: 'GH418V3 image paragraph' }, text: 'GH418V3 note' }
    : { intent: 'add_footnote', selector: { text: 'GH418V3 image paragraph' }, text: 'GH418V3 note' });
const FIRST_STEP = label => (label === 'revision-state-unobservable'
  ? { intent: 'edit_header', section: { index: 0, of: 1 }, text: 'GH418V3 header' }
  : ADD_STEP(label));
const taskFor = label => ({
  steps: [
    FIRST_STEP(label),
    { intent: 'rewrite_paragraph', selector: { text: TARGET }, text: 'GH418V3 rewrite target CHANGED' },
  ],
});
const TASK = taskFor('document-has-pending-revisions');

const PENDING = { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'ReviewerA', text: 'x' }] } };
const TRACK_ON = { trackModeOn: true, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
const UNOBSERVABLE = 'UNOBSERVABLE:trackChanges: boom';
const CLEAN = { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };

function product(trackChanges) {
  const store = createStore(paragraphs(), { doc: { images: [image()], sections: [{}] } });
  const drivers = [];
  const createDriver = () => { const d = createFakeDocxDriver(store, { saveObserver: true, trackChanges }); drivers.push(d); return d; };
  const runtime = { check: () => ({ ok: true }), load: () => ({ ok: false, detail: 'unused' }) };
  const configSource = { kind: 'BROKER', async getEditorConfig() { return { document: { key: 'KEY-1' } }; } };
  const tool = D.createDocxWriteTool({ configSource, gate: createSessionGate(), runtime, createDriver });
  return { store, tool, writes: () => store.saves, opens: () => drivers.reduce((n, d) => n + d.calls.open, 0), dispatches: () => drivers.reduce((n, d) => n + d.calls.dispatch, 0) };
}

// GH #418 v4: `document-has-pending-revisions` / `document-track-changes-on-unsupported` are now
// caught at the ADAPTER level (adapter.cjs's `adapterTrackChangesGate`), for EVERY operation --
// including the FIRST, un-gated one -- so s0 (add_footnote) itself is the FAILED/blocking
// operation now, not s1. `revision-state-unobservable` deliberately stays family-level (see
// adapter.cjs's own doc comment: lifting it too would reintroduce the v1 masking bug for the 6
// pre-existing docUnreadable-style tests), so for THAT one reason s0 still classifies APPLY on
// its own (image.cjs has no trackChanges awareness at all) and is only SKIPPED once s1 (the
// gated rewrite_paragraph) is reached and found FAIL_CLOSED -- unchanged from v3.
const ADAPTER_LEVEL_REASONS = ['document-has-pending-revisions', 'document-track-changes-on-unsupported'];

for (const [label, tc] of [['document-has-pending-revisions', PENDING], ['document-track-changes-on-unsupported', TRACK_ON], ['revision-state-unobservable', UNOBSERVABLE]]) {
  const adapterLevel = ADAPTER_LEVEL_REASONS.includes(label);
  test(`GH #418 v4: [first step, rewrite_paragraph] task refused WHOLE, 0 dispatch -- ${label} is decisive`, async () => {
    const p = product(tc);
    const r = await p.tool.handler({ fileId: FILE, task: taskFor(label) });
    assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
    assert.equal(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
    assert.match(r.reason, new RegExp(`${label}$`));
    // the preflight-fail-closed path records EVERY operation terminal (one FAILED/blocking, the
    // rest SKIPPED_DUE_TO_PRIOR_FAILURE) -- 0 DISPATCH/WRITE proves add_footnote (the un-gated
    // step) never ran, not just that the task's overall status is false. A session DOES open
    // once (the planning observation itself needs a fresh read), so that is NOT part of the claim.
    assert.ok(p.opens() >= 1, 'the planning observation itself needs one session open');
    assert.equal(p.dispatches(), 0);
    assert.equal(p.writes(), 0);
    assert.ok(r.operations.every(o => o.status !== 'APPLIED' && o.status !== 'DISPATCHED_OUTCOME_UNKNOWN'), JSON.stringify(r.operations.map(o => o.status)));
    // this is the exact fail-open this card closes: before the fix, the adapter-level-caught
    // reasons would NOT have been seen on s0 at all, and s0 (add_footnote) would have reached
    // APPLIED, since image.cjs's own classify() never checks trackChanges at all.
    const [failedIdx, skippedIdx] = adapterLevel ? [0, 1] : [1, 0];
    assert.equal(r.operations[failedIdx].status, 'FAILED', JSON.stringify(r.operations[failedIdx]));
    assert.equal(r.operations[failedIdx].failure.reason, label, JSON.stringify(r.operations[failedIdx]));
    assert.equal(r.operations[skippedIdx].status, 'SKIPPED_DUE_TO_PRIOR_FAILURE', JSON.stringify(r.operations[skippedIdx]));
    assert.equal(r.operations[skippedIdx].failure.reason, 'skipped-due-to-prior-failure');
  });
}

// POSITIVE CONTROL / NEG. KONTROLL: the SAME task, on a confirmed-clean document, is NOT
// preflight-refused -- proves the refusal above is the trackChanges state doing something, not
// the task shape itself being unrunnable in preflight.
test('GH #418 v3 NEG. KONTROLL: the SAME [add_footnote, rewrite_paragraph] task on a clean document is NOT preflight-refused', async () => {
  const p = product(CLEAN);
  const r = await p.tool.handler({ fileId: FILE, task: TASK });
  assert.notEqual(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
  assert.ok(p.opens() > 0, 'a clean document must actually open a session and dispatch, past the preflight stage');
});

// a document whose trackChanges was never requested at all (the SAME absent-field shape every
// pre-existing test, before this card, already exercised) must not become preflight-decisive
// either -- paragraph-lookup.cjs's own `trackChangesRefusal` already proves this at the unit
// level (docx-gh418-track-changes-gate.test.cjs); this is the end-to-end confirmation.
test('GH #418 v3: trackChanges never requested at all -- the task is NOT preflight-refused (backward compatibility)', async () => {
  const p = product(undefined);
  const r = await p.tool.handler({ fileId: FILE, task: TASK });
  assert.notEqual(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
  assert.ok(p.opens() > 0);
});

// ---- GH #418 v4: the two tests missing from v3 (a maintainer's own review, #ref) --------------------

// GH #479 U10.4 / U10.5: insert_table and the image / object edits are now exempt from `document-has-pending-revisions`
// (opened together with their L3 revision re-proof), so the tests below use add_footnote -- the un-gated footnote
// family, NOT opened, with a fake-driver counterpart -- to keep exercising the adapter-level gate on an un-gated family. The historical comments that name
// insert_table describe the original U3 R5 v1 finding and are left as they were.
// item 1: a SINGLE step, on a family `table-insert.cjs` does NOT import EXACT_PARAGRAPH_LOOKUP at
// all (it has no fake-driver `apply*` either -- see the file's own top comment), on a document
// with pending revisions -- the correct, document-wide reason, not a family-specific one (there
// is no family-specific one: table-insert.cjs never looks at trackChanges, so WITHOUT the v4
// adapter-level gate this would classify APPLY and, on prod, actually dispatch).
for (const [label, tc] of [['document-has-pending-revisions', PENDING], ['document-track-changes-on-unsupported', TRACK_ON]]) {
  test(`GH #418 v4: a SINGLE first step on a document with ${label} is refused with that exact reason, 0 dispatch`, async () => {
    const p = product(tc);
    const task = { steps: [ADD_STEP(label)] };
    const r = await p.tool.handler({ fileId: FILE, task });
    assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
    assert.equal(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
    assert.match(r.reason, new RegExp(`${label}$`));
    assert.equal(p.dispatches(), 0);
    assert.equal(p.writes(), 0);
    assert.equal(r.operations[0].status, 'FAILED', JSON.stringify(r.operations[0]));
    assert.equal(r.operations[0].failure.reason, label);
  });
}

// item 2: THE test v3 was missing, and the exact shape of the real LIVE finding (U3 R5, v1,
// internal tracker) -- a gated step (rewrite_paragraph) whose OWN selector is the shape a real
// write actually uses after this card's read-fix (a bare `{ text }`, no anchors -- see
// text.cjs's `classifyInner`: `anchors.length === 0` -> `rewrite-terminal-identity-insufficient-
// selector`, a REAL but UNRELATED reason, independent of trackChanges). v3's acceptance test
// picked a selector that resolved cleanly inside classifyInner, so the family-level wrapper's
// own trackGate override ran and nothing was missed OFFLINE -- hiding exactly the gap that let
// `insert_table` dispatch for real on prod. Here the rewrite's target text does not exist in the
// fixture at all, reproducing that same internal, unrelated FAIL_CLOSED -- and confirms v4 still
// refuses the WHOLE task (via the adapter-level gate on step 1, `insert_table`, which v3 could
// not touch at all, gated or not) regardless of what step 2's own classify would have said.
for (const [label, tc] of [['document-has-pending-revisions', PENDING], ['document-track-changes-on-unsupported', TRACK_ON]]) {
  test(`GH #418 v4: [first step, rewrite_paragraph(bare-text-selector)] on a document with ${label} is refused WHOLE even though step 2's OWN classify fails for an unrelated reason -- the exact U3 R5 v1 LIVE finding`, async () => {
    const p = product(tc);
    const task = {
      steps: [
        ADD_STEP(label),
        { intent: 'rewrite_paragraph', selector: { text: 'GH418V4 text that does not exist anywhere in this fixture' }, text: 'should never apply' },
      ],
    };
    const r = await p.tool.handler({ fileId: FILE, task });
    assert.equal(r.ok, false, JSON.stringify(r).slice(0, 400));
    assert.equal(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
    // step 1 (add_footnote) is the one that is decisive here -- the adapter-level gate catches it
    // BEFORE table-insert.cjs's own classify ever runs, regardless of step 2's own, unrelated name.
    assert.match(r.reason, new RegExp(`${label}$`));
    assert.equal(r.operations[0].status, 'FAILED', JSON.stringify(r.operations[0]));
    assert.equal(r.operations[0].failure.reason, label);
    assert.equal(r.operations[1].status, 'SKIPPED_DUE_TO_PRIOR_FAILURE', JSON.stringify(r.operations[1]));
    assert.equal(p.dispatches(), 0, 'add_footnote (step 1) never reaches dispatch -- this is the exact mutation U3 R5 v1 measured on prod');
    assert.equal(p.writes(), 0);
  });
}

// NEG. KONTROLL for the two tests above: the SAME [insert_table, rewrite_paragraph(bare-text,
// not-found)] task on a CLEAN document is not preflight-refused by the trackChanges gate at all
// -- step 2 still fails on its own (text not found), but NOT decisively, so this proves the
// refusal above is the trackChanges state, not the task shape (an unresolvable rewrite target)
// being unrunnable in preflight on its own.
test('GH #418 v4 NEG. KONTROLL: [add_footnote, rewrite_paragraph(bare-text-selector)] on a CLEAN document is not preflight-refused by the trackChanges gate', async () => {
  const p = product(CLEAN);
  const task = {
    steps: [
      { intent: 'add_footnote', selector: { text: 'GH418V3 image paragraph' }, text: 'GH418V3 note' },
      { intent: 'rewrite_paragraph', selector: { text: 'GH418V4 text that does not exist anywhere in this fixture' }, text: 'should never apply' },
    ],
  };
  const r = await p.tool.handler({ fileId: FILE, task });
  // step 2's own, unrelated reason (text not found) is NOT in preflightDecisive's list, so it is
  // never decisive -- the preflight loop does not refuse the whole task on it.
  assert.notEqual(r.outcome, 'preflight-fail-closed', JSON.stringify(r).slice(0, 400));
});
