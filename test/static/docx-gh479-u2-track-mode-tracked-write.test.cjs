'use strict';

/**
 * GH #479 U2 (Track Changes 10/10 follow-up #2, parent #467): rewrite_paragraph on a document
 * whose global track mode is ON now dispatches as a TRACKED replace (the #476
 * replace_text_tracked primitive, LIVE-proven -- `track-replace.cjs`), never a new write
 * mechanism of this family's own. U1's own rule (a target carrying an EXISTING pending revision
 * stays refused) is reused verbatim; U1's own retry-identity behaviour (classifyInner's own
 * SATISFIED/FAIL_CLOSED paths) is UNCHANGED and runs BEFORE this round's own delegation ever
 * triggers (see docx-gh479-u1-pending-revision-narrowing.test.cjs's own r5/r9 tests for that).
 *
 * Fixture convention (run/para/chg/trackChanges helpers) copied verbatim from
 * docx-gh469-tracked-changes-list.test.cjs / docx-gh476-replace-text-tracked-family.test.cjs, so
 * a resolvable allChanges row is built the SAME way those files' own tests already prove it
 * resolves.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const text = require('../../src/adapters/docx/families/text.cjs');
const trackReplace = require('../../src/adapters/docx/families/track-replace.cjs');

const run = (t, start, end) => ({ text: t, start, end, format: {} });
const para = (t, runs, engineInternalId) => ({ kind: 'paragraph', text: t, runs, engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId, locator: { fingerprint: 'x' } });
const chg = (author, type, value, date, reviewedElement, authorSeq) => ({ author, type, value, date, reviewedElement, authorSeq });
const trackChanges = (allChanges, trackModeOn) => ({
  trackModeOn, pendingRevisionCount: allChanges.length,
  textChanges: {
    TextAdd: allChanges.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })),
    TextRem: allChanges.filter(e => e.type === 'TextRem').map(e => ({ author: e.author, text: e.value })),
  },
  allChanges,
});
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };

const EXISTING_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
const REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const CLEAN_BLOCK = para('A clean paragraph to rewrite', [run('A clean paragraph to rewrite', 0, 29)], 'P2');

function primaryTrackMode(allChanges, trackModeOn) {
  return { blocks: [REVISION_BLOCK, CLEAN_BLOCK], document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED } };
}

// GH #476's own `locateChangeBlock` resolves a change's location by an EXACT, document-wide
// UNIQUE run-text match (trackChangesContextOf's own ctx.runTextCount) -- an AFTER snapshot
// therefore needs an EXTRA run carrying the new text, alongside the UNCHANGED block.text (the
// SAME convention docx-gh476-replace-text-tracked-family.test.cjs's own richBlock uses: the
// block's own `.text` stays the ORIGINAL, pre-write value, matching `op.selector.text`).
function primaryAfterTrackedWrite(allChanges, newText) {
  const afterCleanBlock = para(CLEAN_BLOCK.text, [run(CLEAN_BLOCK.text, 0, CLEAN_BLOCK.text.length), run(newText, 0, newText.length)], 'P2');
  return { blocks: [REVISION_BLOCK, afterCleanBlock], document: { trackChanges: trackChanges(allChanges, true), protection: UNPROTECTED } };
}

// ---- classify (through the adapter, the real dispatch path) -----------------------------------

test('GREEN: track mode ON + a CLEAN target reaches APPLY (dispatched as a tracked replace)', () => {
  const primary = primaryTrackMode([], true);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('RED CONTROL: track mode ON + a target that CARRIES an existing pending revision still refuses, named document-has-pending-revisions -- the U1 rule, reused', () => {
  const primary = primaryTrackMode(EXISTING_CHANGE, true);
  const op = { intent: 'rewrite_paragraph', selector: { text: REVISION_BLOCK.text }, text: 'Something else entirely' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('RED CONTROL: track mode ON + an unresolvable selector refuses the SAME way as track mode OFF -- classifyInner\'s own unresolved-selector refusal runs BEFORE this round\'s own track-mode delegation is ever reached (classify()\'s own `result.state === \'FAIL_CLOSED\'` short-circuit, unchanged by this round)', () => {
  const primary = primaryTrackMode([], true);
  const op = { intent: 'rewrite_paragraph', selector: { text: 'this text does not exist anywhere in the document' }, text: 'x' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-terminal-identity-insufficient-selector');
});

test('RED CONTROL: track mode OFF is UNAFFECTED by this round -- a clean target reaches the SAME untracked APPLY as before, never track-replace\'s own evidence shape', () => {
  const primary = primaryTrackMode([], false);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY');
  assert.equal(typeof r.evidence.from, 'string', 'text.cjs\'s own untracked APPLY evidence shape (evidence.from), never track-replace\'s own (evidence.text)');
});

// ---- classifyUnderTrackMode / direct family calls ----------------------------------------------

test('classify: track mode ON + clean target delegates to track-replace.cjs\'s own classify -- the SAME evidence shape (evidence.text, never a track-replace-specific field name mismatch)', () => {
  const primary = primaryTrackMode([], true);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = text.classify(primary, op);
  const expected = trackReplace.classify(primary, { selector: { text: CLEAN_BLOCK.text }, findText: CLEAN_BLOCK.text, replaceText: 'A rewritten paragraph' });
  assert.deepEqual(r, expected);
});

// ---- classifyUnderTrackMode structural risk (U2 v2, a maintainer's #ref review point 2) -------------
//
// GH #479 U2 v2: a target that is otherwise CLEAN of pending revisions can still carry a
// hyperlink / field-or-drawing / content control / footnote-or-endnote reference -- the tracked
// delete+insert (buildTrackedDelegateOp) is whole-paragraph, and none of these elements are
// proven to survive it. Each fixture below adds EXACTLY ONE structural signal to an otherwise
// plain second block (never CLEAN_BLOCK/REVISION_BLOCK themselves, which stay untouched so the
// existing GREEN/RED tests above keep proving the no-structural-signal case unaffected).

function primaryTrackModeWithTarget(targetBlock, allChanges = []) {
  return { blocks: [REVISION_BLOCK, targetBlock], document: { trackChanges: trackChanges(allChanges, true), protection: UNPROTECTED } };
}

const STRUCT_TEXT = 'A structural paragraph to rewrite';
const structBlock = extra => ({ ...para(STRUCT_TEXT, [run(STRUCT_TEXT, 0, STRUCT_TEXT.length)], 'P3'), ...extra });
const structOp = { intent: 'rewrite_paragraph', selector: { text: STRUCT_TEXT }, text: 'Something else' };

// GATE-ORDERING FINDING (worth stating, not a bug this round introduces): classify()'s own
// classifyInner() ALWAYS runs classifyResolvedTarget (the untracked path, above) FIRST, for
// every op regardless of track mode -- classifyUnderTrackMode is reached ONLY when classifyInner
// already said APPLY. A hyperlink, or a FIELD-shaped inline (pgNum/fldChar/instrText), is
// therefore already refused by the EXISTING, PRE-U2 checks before track mode is ever consulted
// -- trackedRewriteStructuralRisk's own hyperlink/field branches are UNREACHABLE through
// classify() for these two shapes specifically (defense-in-depth only, proven directly below via
// the exported function itself). The REAL, reachable gap this round closes is the shapes the
// untracked path does NOT block: a non-field inline (a drawing), the round-15/16-narrowed
// "control is the whole paragraph" case, and noteRefs (never checked untracked at all) -- all
// three proven below via the full text.classify() pipeline, because they genuinely reach
// classifyUnderTrackMode in practice.

test('RED CONTROL: track mode ON + a target holding a hyperlink is refused by the EXISTING untracked gate (classifyResolvedTarget), reached before track mode is ever consulted -- classifyUnderTrackMode\'s own hyperlink check never fires here', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ hyperlinks: [{ url: 'https://example.test' }] }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-target-holds-hyperlink');
});

test('RED CONTROL: track mode ON + a target holding a field-shaped inline (pgNum) is likewise refused by the EXISTING untracked gate first', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ inline: ['pgNum'] }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-target-holds-field');
});

test('RED CONTROL: track mode ON + a target holding a drawing (inline, non-field type) refuses, named rewrite-tracked-target-holds-structure/field -- the REACHABLE gap: the untracked gate does not block this shape, so this round\'s own check is what fires', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ inline: ['image'] }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.evidence.structure, 'field');
});

test('RED CONTROL: track mode ON + target.inline === null (unobservable, the SAME shape as the untracked path) refuses, named field-state-unobservable', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ inline: null }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'field-state-unobservable');
});

test('RED CONTROL: track mode ON + target.inline including UNREAD refuses, named field-state-unobservable', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ inline: ['UNREAD'] }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'field-state-unobservable');
});

test('RED CONTROL: track mode ON + a target holding a content control refuses, named rewrite-tracked-target-holds-structure/contentControl', () => {
  const primary = primaryTrackModeWithTarget(structBlock({}));
  primary.document.contentControls = [{ paragraph: STRUCT_TEXT, text: STRUCT_TEXT, classType: 'inlineLvlSdt', type: 'richText' }];
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.evidence.structure, 'contentControl');
});

test('RED CONTROL: track mode ON + a target holding a footnote reference refuses, named rewrite-tracked-target-holds-structure/noteRef', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ noteRefs: { footnote: 1, endnote: 0 } }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.evidence.structure, 'noteRef');
});

test('RED CONTROL: track mode ON + an UNOBSERVABLE noteRefs count refuses, named rewrite-tracked-target-note-refs-unobservable', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ noteRefs: 'UNOBSERVABLE:TOJSON' }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'rewrite-tracked-target-note-refs-unobservable');
});

test('GREEN: track mode ON + a target with an all-zero noteRefs object (measured, no refs) is NOT refused -- reaches APPLY via track-replace', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ noteRefs: { footnote: 0, endnote: 0 } }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('GREEN: track mode ON + a target with an empty hyperlinks array and an empty inline array is NOT refused -- reaches APPLY via track-replace', () => {
  const primary = primaryTrackModeWithTarget(structBlock({ hyperlinks: [], inline: [] }));
  const r = text.classify(primary, structOp);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

// ---- trackedRewriteStructuralRisk, direct (proves the function itself, independent of whether
// classify()'s own gate ordering makes a given shape reachable through the full pipeline) --------

test('trackedRewriteStructuralRisk: a hyperlink-bearing target is named hyperlink (unreachable via classify(), proven directly instead)', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, hyperlinks: [{ url: 'https://example.test' }] });
  assert.equal(r.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.structure, 'hyperlink');
});

test('trackedRewriteStructuralRisk: a field-shaped-inline target is named field (unreachable via classify(), proven directly instead)', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, inline: ['fldChar', 'instrText'] });
  assert.equal(r.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.structure, 'field');
  assert.deepEqual(r.inline, ['fldChar', 'instrText']);
});

test('trackedRewriteStructuralRisk: a drawing-shaped-inline target is ALSO named field -- the stated wider-than-untracked decision, at the unit level', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, inline: ['blipFill', 'paraDrawing'] });
  assert.equal(r.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.structure, 'field');
});

test('trackedRewriteStructuralRisk: target.inline === null is unobservable, named field-state-unobservable', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, inline: null });
  assert.equal(r.reason, 'field-state-unobservable');
});

test('trackedRewriteStructuralRisk: a content-control-bearing target is named contentControl', () => {
  const primary = { document: { contentControls: [{ paragraph: STRUCT_TEXT, text: STRUCT_TEXT, classType: 'inlineLvlSdt', type: 'richText' }] } };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT });
  assert.equal(r.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.structure, 'contentControl');
});

test('trackedRewriteStructuralRisk: a noteRef-bearing target is named noteRef', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, noteRefs: { footnote: 0, endnote: 2 } });
  assert.equal(r.reason, 'rewrite-tracked-target-holds-structure');
  assert.equal(r.structure, 'noteRef');
});

test('trackedRewriteStructuralRisk: an UNOBSERVABLE noteRefs string is named rewrite-tracked-target-note-refs-unobservable, never treated as refs-free', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, noteRefs: 'UNOBSERVABLE:TOJSON' });
  assert.equal(r.reason, 'rewrite-tracked-target-note-refs-unobservable');
});

test('trackedRewriteStructuralRisk: a plain target with no structural fields at all (undefined, not null) returns null -- no risk detected', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT });
  assert.equal(r, null);
});

test('trackedRewriteStructuralRisk: an all-measured-clean target (empty hyperlinks/inline, null noteRefs) returns null -- no risk detected', () => {
  const primary = { document: {} };
  const r = text.trackedRewriteStructuralRisk(primary, { text: STRUCT_TEXT, hyperlinks: [], inline: [], noteRefs: null });
  assert.equal(r, null);
});

// ---- classifyResolvedTarget pending-revisions precedence (U2 v3, a maintainer's #ref LIVE finding) --
//
// LIVE on prod (ref + the U2 v2 candidate): a track-mode-ON copy's revision-bearing target
// (GH393DEL) refused named field-state-unobservable instead of document-has-pending-revisions --
// classifyResolvedTarget's own inline-check ran BEFORE the pending-revisions concern was ever
// considered, because classify()'s own orchestration-level pending-revisions check only runs
// AFTER classifyInner (and therefore classifyResolvedTarget) has ALREADY returned. The fix adds
// an EARLIER check inside classifyResolvedTarget itself, scoped to fire only when
// trackChangesRefusal names document-has-pending-revisions or document-track-changes-on-
// unsupported (never revision-state-unobservable, left untouched on purpose).

const UNOBS_TEXT = 'Keep UNOBSERVABLE end';
const unobservableInlineRevisionBlock = engineInternalId => ({ ...para(UNOBS_TEXT, [run('Keep ', 0, 5), run('UNOBSERVABLE', 5, 17), run(' end', 17, 21)], engineInternalId), inline: null });
const UNOBS_CHANGE = [chg('A', 'TextAdd', 'UNOBSERVABLE', '2026-11-11T18:45:26Z', 'rev2', 0)];
const unobsOp = { intent: 'rewrite_paragraph', selector: { text: UNOBS_TEXT }, text: 'Something else entirely' };

test('RED CONTROL (the U1-side, track mode OFF, half of zero\'s LIVE finding): a revision-bearing target whose inline read is unobservable is refused named document-has-pending-revisions, NOT field-state-unobservable', () => {
  const primary = { blocks: [unobservableInlineRevisionBlock('P4')], document: { trackChanges: trackChanges(UNOBS_CHANGE, false), protection: UNPROTECTED } };
  const r = text.classify(primary, unobsOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('RED CONTROL (the U2-side, track mode ON -- zero\'s own LIVE-measured ROUND_E shape): the SAME revision-bearing, unobservable-inline target is refused named document-has-pending-revisions, NOT field-state-unobservable and NOT document-track-changes-on-unsupported', () => {
  const primary = { blocks: [unobservableInlineRevisionBlock('P4')], document: { trackChanges: trackChanges(UNOBS_CHANGE, true), protection: UNPROTECTED } };
  const r = text.classify(primary, unobsOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('GREEN: a target that is CLEAN of pending revisions but has an unobservable inline read is STILL refused named field-state-unobservable -- the reordering only narrows the REFUSAL reason, it never grants an APPLY the structural check would otherwise have blocked', () => {
  const cleanUnobsBlock = { ...para('Another clean paragraph entirely', [run('Another clean paragraph entirely', 0, 33)], 'P5'), inline: null };
  const primary = { blocks: [REVISION_BLOCK, cleanUnobsBlock], document: { trackChanges: trackChanges(EXISTING_CHANGE, true), protection: UNPROTECTED } };
  const op = { intent: 'rewrite_paragraph', selector: { text: cleanUnobsBlock.text }, text: 'A rewritten paragraph' };
  const r = text.classify(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'field-state-unobservable');
});

test('GREEN: on a document with NO track-changes concern at all, the unobservable-inline target is refused named field-state-unobservable exactly as before this round -- the new check is a complete no-op here', () => {
  const plainUnobsBlock = { ...para('A third clean paragraph', [run('A third clean paragraph', 0, 24)], 'P6'), inline: null };
  const primary = { blocks: [plainUnobsBlock], document: { protection: UNPROTECTED } };
  const op = { intent: 'rewrite_paragraph', selector: { text: plainUnobsBlock.text }, text: 'A rewritten paragraph' };
  const r = text.classify(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'field-state-unobservable');
});

test('GREEN: revision-state-unobservable (a malformed trackChanges read) is deliberately LEFT UNTOUCHED -- the structural check still names the refusal, since this reason is unconditional in classify()\'s own orchestration too, never narrowed by a per-target diagnosis there either', () => {
  const unobsBlock = { ...para('A fourth clean paragraph', [run('A fourth clean paragraph', 0, 25)], 'P7'), inline: null };
  const primary = { blocks: [unobsBlock], document: { trackChanges: { trackModeOn: 'not-a-boolean', pendingRevisionCount: 0, allChanges: [] }, protection: UNPROTECTED } };
  const op = { intent: 'rewrite_paragraph', selector: { text: unobsBlock.text }, text: 'A rewritten paragraph' };
  const r = text.classify(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'field-state-unobservable');
});

// ---- resolve --------------------------------------------------------------------------------

test('resolve: track mode ON tags the resolved target __trackedDelegate:true and keeps its own (old, pre-write) text', () => {
  const primary = primaryTrackMode([], true);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = text.resolve(primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedDelegate, true);
  assert.equal(r.target.text, CLEAN_BLOCK.text);
});

test('resolve: track mode OFF never tags the target -- the untracked path, unaffected', () => {
  const primary = primaryTrackMode([], false);
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const r = text.resolve(primary, op.selector, { operation: op });
  assert.equal(r.ok, true);
  assert.equal(r.target.__trackedDelegate, undefined);
});

// ---- preDispatchCheck -------------------------------------------------------------------------

test('preDispatchCheck: a tracked-delegate target with NO readable props still passes -- the tracked path never needs props (ambient formatting inheritance)', () => {
  const target = { __trackedDelegate: true, text: CLEAN_BLOCK.text };
  const r = text.preDispatchCheck({ intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'new' }, target);
  assert.deepEqual(r, { ok: true });
});

test('RED CONTROL: preDispatchCheck, a NON-tracked target with no props still refuses, named -- unaffected by this round', () => {
  const target = { text: CLEAN_BLOCK.text };
  const r = text.preDispatchCheck({ intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'new' }, target);
  assert.equal(r.ok, false);
  assert.equal(r.detail, 'rewrite-property-baseline-unreadable');
});

// ---- lower ----------------------------------------------------------------------------------

test('lower: a tracked-delegate target dispatches via track-replace.cjs\'s own lower() -- the SAME command body/meta shape, findText/replaceText from the delegate op', () => {
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const target = { __trackedDelegate: true, text: CLEAN_BLOCK.text };
  const r = text.lower(op, target);
  const expected = trackReplace.lower({ selector: { text: CLEAN_BLOCK.text }, findText: CLEAN_BLOCK.text, replaceText: 'A rewritten paragraph' });
  assert.deepEqual(r, expected);
  assert.equal(r.meta.family, 'track-replace');
});

// ---- verifyPrimitive / verifyPreservation -- the EXISTING-pending-revisions-survive fix --------

test('verifyPrimitive: track mode ON -- ok when a NEW pending deletion (the old full text) AND a NEW pending insertion (op.text) both appear after', () => {
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const before = { primary: primaryTrackMode([], true) };
  const afterChanges = [
    chg('A', 'TextRem', CLEAN_BLOCK.text, '2026-11-11T18:45:26Z', null, 0),
    chg('A', 'TextAdd', 'A rewritten paragraph', '2026-11-11T18:45:27Z', null, 1),
  ];
  const after = { primary: primaryAfterTrackedWrite(afterChanges, 'A rewritten paragraph') };
  const r = text.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('GREEN (the r9-class fix this round needed): verifyPreservation tolerates the TWO new entries a tracked write creates -- existingPendingRevisionsSurviveTrackedWrite, not the exact-count pendingRevisionPreservationCheck', () => {
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const before = { primary: primaryTrackMode(EXISTING_CHANGE, true) };
  // after: the ORIGINAL existing change survives, PLUS the two new ones this op itself created --
  // pendingRevisionPreservationCheck's own exact-count check would wrongly fail this (1 -> 3).
  const afterChanges = [
    ...EXISTING_CHANGE,
    chg('A', 'TextRem', CLEAN_BLOCK.text, '2026-11-11T18:45:26Z', null, 1),
    chg('A', 'TextAdd', 'A rewritten paragraph', '2026-11-11T18:45:27Z', null, 2),
  ];
  const after = { primary: primaryAfterTrackedWrite(afterChanges, 'A rewritten paragraph') };
  const r = text.verifyPreservation(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r));
});

test('RED CONTROL: verifyPreservation (track mode ON) still fails when an EXISTING revision\'s own signature changed, despite the two new, expected entries', () => {
  const op = { intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const before = { primary: primaryTrackMode(EXISTING_CHANGE, true) };
  const disturbed = [chg('SOMEONE-ELSE', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];
  const afterChanges = [
    ...disturbed,
    chg('A', 'TextRem', CLEAN_BLOCK.text, '2026-11-11T18:45:26Z', null, 1),
    chg('A', 'TextAdd', 'A rewritten paragraph', '2026-11-11T18:45:27Z', null, 2),
  ];
  const after = { primary: primaryAfterTrackedWrite(afterChanges, 'A rewritten paragraph') };
  const r = text.verifyPreservation(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.pendingRevisionPreservation.reason, 'existing-pending-revisions-changed');
});

// ---- wholeTaskChecks --------------------------------------------------------------------------

test('wholeTaskChecks: track mode ON -- ok when the final pending-changes list carries an insertion matching op.text', () => {
  const op = { id: 's0', intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const finalChanges = [chg('A', 'TextAdd', 'A rewritten paragraph', '2026-11-11T18:45:27Z', null, 0)];
  const finalObservation = { primary: primaryTrackMode(finalChanges, true) };
  const checks = text.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true, JSON.stringify(checks));
});

test('RED CONTROL: wholeTaskChecks, track mode ON -- fails named when no matching insertion exists', () => {
  const op = { id: 's0', intent: 'rewrite_paragraph', selector: { text: CLEAN_BLOCK.text }, text: 'A rewritten paragraph' };
  const finalObservation = { primary: primaryTrackMode([], true) };
  const checks = text.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, false);
});
