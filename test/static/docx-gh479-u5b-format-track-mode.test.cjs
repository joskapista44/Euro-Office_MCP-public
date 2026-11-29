'use strict';

/**
 * GH #479 U5b (Track Changes 10/10 follow-up, parent #467, internal tracker, kiosztva zero comment
 * #ref, FAZIS 2 -- product change, after the FAZIS 1 LIVE diagnostic, a maintainer's own ROUND_R/S,
 * already measured the mechanism). Narrows the blanket `document-track-changes-on-unsupported`
 * refusal for format_text, SCOPED to a RANGE-TARGETED op (a `matchText` sub-span inside a
 * paragraph) ONLY -- a whole-paragraph format_text target stays at the unconditional blanket
 * refusal, out of this round's own scope (a maintainer's own kiosztas and every LIVE round it names --
 * ROUND_R/S/T/T2/T3/U -- are all range-targeted, never a bare paragraph target).
 *
 * Reuses the EXACT SAME classifyUnderTrackMode shape paragraph.cjs's own U5a/U5c already
 * established (one gate -- diagnosePendingRevisionGate, the U1 rule, reused verbatim -- then a
 * dispatch), but NEVER delegates to replace_text_tracked/track-insert.cjs/track-delete.cjs: those
 * modules write TEXT content (insertions/deletions), never a property change. formatting.cjs's
 * own trackedRangeCommandBody instead applies the SAME document-global
 * SetTrackRevisions(true)->op->restore bracket GH #474/#475/#476/U5a/U5c already proved LIVE, to
 * THIS family's own existing Builder primitives (range.SetBold etc., byte-identical to
 * rangeCommandBody's own) -- not a new engine mechanism, measured LIVE by a maintainer's own FAZIS 1
 * diagnostic (ROUND_R/S, prod /7): the engine records a NEW `w:rPrChange` on the target run,
 * bound by `reviewedElement`, and the fresh, registered read_formatting shows the new value
 * immediately (before any accept/reject) -- a tracked write is a REAL property change, not merely
 * a pending-change-list entry.
 *
 * Fixture convention (run/para/chg/trackChanges helpers) copied verbatim from
 * docx-gh479-u5a-track-mode-insert-delete.test.cjs / docx-gh479-u3-format-insert-pending-
 * revision-narrowing.test.cjs, so a resolvable allChanges row and a per-run `format` object are
 * built the SAME way those files' own tests already prove they resolve.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const formatting = require('../../src/adapters/docx/families/formatting.cjs');

const run = (t, start, end, format = { bold: false }) => ({ text: t, start, end, format });
const para = (t, runs, engineInternalId, extra = {}) => ({
  kind: 'paragraph', text: t, runs, liveText: t,
  engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId,
  locator: { fingerprint: 'x' }, format: { bold: false },
  ...extra,
});
const chg = (author, type, value, date, reviewedElement, authorSeq) => ({ author, type, value, date, reviewedElement, authorSeq });
const trackChanges = (allChanges, trackModeOn = false) => ({
  trackModeOn, pendingRevisionCount: allChanges.length,
  textChanges: {
    TextAdd: allChanges.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })),
    TextRem: allChanges.filter(e => e.type === 'TextRem').map(e => ({ author: e.author, text: e.value })),
  },
  allChanges,
});
const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };

function primaryWith(blocks, allChanges, trackModeOn = false) {
  return { blocks, document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } };
}

// 'GH393OUTSIDE marker' -- the SAME ROUND_F_MATCH_TEXT ('marker') the LIVE harness already
// reuses for every word-level formatting probe in this card's own family.
const CLEAN = para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19)], 'P2');
const REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const BLOCKS = [REVISION_BLOCK, CLEAN];

// GH #479 U5b v2: a RICHER clean fixture, every property these new tests request already
// OBSERVABLE (present, but not yet matching the requested value) on BOTH the paragraph level
// (block.format: alignment/style) and the run level (italic/color) -- needed because classify()'s
// own classifyInner() runs BEFORE this round's own track-mode branch, and an UNOBSERVABLE
// property there (the plain CLEAN fixture's own minimal `format: { bold: false }`) would refuse
// for THAT reason first, never reaching the branch these tests exist to prove.
const RICH_CLEAN = para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: false, italic: false, color: '#000000' })], 'P2', { format: { bold: false, alignment: 'left', style: 'Normal' } });
const RICH_BLOCKS = [REVISION_BLOCK, RICH_CLEAN];
function primaryWithStyles(blocks, allChanges, trackModeOn, styles) {
  return { blocks, document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }], styles } };
}
const ONE_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];

// ============================= classify, through the adapter (the real dispatch path) ===========

test('format_text GREEN (GH #479 U5b): track mode ON + a RANGE-targeted, CLEAN target reaches APPLY (dispatched via trackedRangeCommandBody)', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('format_text RED CONTROL (GH #479 U5b): track mode ON + a RANGE target whose PARENT PARAGRAPH carries an existing pending revision still refuses, named document-has-pending-revisions -- the U1 rule, reused verbatim under track mode, the SAME shape insert/delete already prove', () => {
  const primary = primaryWith(BLOCKS, ONE_CHANGE, true);
  const op = { intent: 'format_text', selector: { text: REVISION_BLOCK.text }, matchText: 'INSERTED', format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

test('format_text RED (GH #479 U5b, surviving boundary -- ROUND_U\'s own shape): a WHOLE-PARAGRAPH (no matchText) target under track mode ON stays the unconditional blanket refusal -- out of this round\'s own scope, checked directly by classify() via isRange(op) BEFORE classifyUnderTrackMode is ever called, so the reason is the blanket one, never document-has-pending-revisions', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('format_text RED (GH #479 U5b v2, a LIVE review finding): a RANGE-targeted (matchText) op that ALSO carries a PARAGRAPH-level key (alignment) under track mode ON stays refused, named document-track-changes-on-unsupported, with evidence.unsupportedUnderTrackMode naming the key -- 0 dispatch, never reaches lower(), the document is never touched', () => {
  const primary = primaryWith(RICH_BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: RICH_CLEAN.text }, matchText: 'marker', format: { bold: true, alignment: 'center' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r.evidence));
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  assert.deepEqual(r.evidence.unsupportedUnderTrackMode, ['alignment']);
});

test('format_text RED (GH #479 U5b v2): the SAME paragraph-level boundary catches `style` too (splitWanted puts it in the "para" bucket, never TEXT_KEYS)', () => {
  const primary = primaryWithStyles(RICH_BLOCKS, [], true, { Heading1: {} });
  const op = { intent: 'format_text', selector: { text: RICH_CLEAN.text }, matchText: 'marker', format: { style: 'Heading1' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r.evidence));
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  assert.deepEqual(r.evidence.unsupportedUnderTrackMode, ['style']);
});

test('format_text GREEN (GH #479 U5b v2): a RANGE-targeted op with ONLY TEXT_KEYS (no paragraph-level key) is UNAFFECTED by the new boundary -- still reaches APPLY', () => {
  const primary = primaryWith(RICH_BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true, italic: true, color: '#FF0000' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('classifyUnderTrackMode (GH #479 U5b v2): a paragraph-level key refuses BEFORE diagnosePendingRevisionGate is ever consulted -- even a target that provably carries NO pending revision still refuses, named, for the para-key reason', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { shading: 'FF0000' } };
  const r = formatting.classifyUnderTrackMode(primary, op, { state: 'APPLY', evidence: { text: CLEAN.text } });
  assert.deepEqual(r, { state: 'FAIL_CLOSED', evidence: { reason: 'document-track-changes-on-unsupported', unsupportedUnderTrackMode: ['shading'] } });
});

test('format_text RED CONTROL (GH #479 U5b): track mode ON + an unresolvable range target refuses the SAME way as track mode OFF -- classifyInner\'s own unresolved/absent-range refusal runs BEFORE this round\'s own track-mode delegation is ever reached', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'this word is not in the paragraph', format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'range-absent');
});

test('format_text GREEN (GH #479 U5b): track mode OFF is UNAFFECTED by this round -- a clean range target reaches the SAME untracked APPLY as before (GH #479 U3)', () => {
  const primary = primaryWith(BLOCKS, [], false);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY');
});

// ============================= classifyUnderTrackMode / isTrackModeOn / direct family calls ======

test('isTrackModeOn: reads primary.document.trackChanges.trackModeOn directly, never guessed -- the SAME shape paragraph.cjs\'s own isTrackModeOn already proves', () => {
  assert.equal(formatting.isTrackModeOn(primaryWith(BLOCKS, [], true)), true);
  assert.equal(formatting.isTrackModeOn(primaryWith(BLOCKS, [], false)), false);
  assert.equal(formatting.isTrackModeOn({ blocks: BLOCKS, document: {} }), false);
  assert.equal(formatting.isTrackModeOn(null), false);
});

test('classifyUnderTrackMode: a clean range target returns classifyInner\'s OWN APPLY verbatim -- never a second, independently re-derived resolution', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const r = formatting.classifyUnderTrackMode(primary, op, { state: 'APPLY', evidence: { text: CLEAN.text } });
  assert.deepEqual(r, { state: 'APPLY', evidence: { text: CLEAN.text } });
});

test('classify: format_text DOES call classifyUnderTrackMode now (GH #479 U5b) -- EXCEPT when op is NOT range-targeted (isRange(op) false), which returns the blanket trackGate directly instead', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'formatting.cjs'), 'utf8');
  assert.match(src, /if \(reason === 'document-track-changes-on-unsupported'\) \{\s*\n\s*if \(isRange\(op\)\) return classifyUnderTrackMode\(primary, op, result\);\s*\n\s*return trackGate;\s*\n\s*\}/, 'the track-mode branch must check isRange(op) and return the blanket trackGate directly for a whole-paragraph target');
});

test('GH #479 U5b: adapter.cjs\'s own TRACK_MODE_DEFERRED_TO_FAMILY_FORMATTING_INTENTS list names format_text, and the gate\'s own OR-condition includes it', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'adapter.cjs'), 'utf8');
  assert.match(src, /const TRACK_MODE_DEFERRED_TO_FAMILY_FORMATTING_INTENTS = Object\.freeze\(\['format_text'\]\);/);
  assert.match(src, /TRACK_MODE_DEFERRED_TO_FAMILY_PARAGRAPH_STRUCTURE_INTENTS\.includes\(op\.intent\) \|\| TRACK_MODE_DEFERRED_TO_FAMILY_FORMATTING_INTENTS\.includes\(op\.intent\)\)\) return null;/);
});

// ============================= resolve: __trackedWrite tagging ===================================

test('resolve: track mode ON tags a RANGE-targeted resolved target __trackedWrite:true', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const r = formatting.resolve(primary, { text: CLEAN.text }, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedWrite, true);
  assert.equal(r.target.text, CLEAN.text);
});

test('resolve: track mode ON does NOT tag a WHOLE-PARAGRAPH (no matchText) resolved target -- the SAME surviving boundary classify() checks before ever reaching here', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, format: { bold: true } };
  const r = formatting.resolve(primary, { text: CLEAN.text }, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedWrite, undefined);
});

test('resolve: track mode OFF never tags the target, even for a range op -- the untracked path, unaffected', () => {
  const primary = primaryWith(BLOCKS, [], false);
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const r = formatting.resolve(primary, { text: CLEAN.text }, { operation: op });
  assert.equal(r.ok, true);
  assert.equal(r.target.__trackedWrite, undefined);
});

// ============================= lower: tracked body/meta selection ================================

test('lower: RANGE op with __trackedWrite dispatches via trackedRangeCommandBody, meta carries sessionAuthor/publicReceipt', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const target = { __trackedWrite: true, liveText: CLEAN.text };
  const r = formatting.lower(op, target);
  assert.equal(r.body, formatting.trackedRangeCommandBody(CLEAN.text, 'marker', { bold: true }, 1, 1));
  assert.equal(r.meta.family, 'formatting');
  assert.equal(r.meta.action, 'formatTracked');
  assert.equal(r.meta.sessionAuthor, true);
  assert.equal(r.meta.publicReceipt, true);
});

test('lower: RANGE op WITHOUT __trackedWrite dispatches via the plain, untracked rangeCommandBody -- unaffected', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const target = { liveText: CLEAN.text };
  const r = formatting.lower(op, target);
  assert.equal(r.body, formatting.rangeCommandBody(CLEAN.text, 'marker', { bold: true }, 1, 1));
  assert.equal(r.meta.action, 'format');
  assert.equal(r.meta.sessionAuthor, undefined);
  assert.equal(r.meta.publicReceipt, undefined);
});

test('lower: a WHOLE-PARAGRAPH op always dispatches via commandBody, even if (defensively) tagged -- never reached in practice (resolve() never tags one), but lower() itself only branches on isRange(op), not the tag, for the whole-paragraph shape', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, format: { bold: true } };
  const target = { __trackedWrite: true, text: CLEAN.text };
  const r = formatting.lower(op, target);
  assert.equal(r.body, formatting.commandBody(CLEAN.text, { bold: true }));
  assert.equal(r.meta.action, 'format');
});

// ============================= trackedRangeCommandBody: shape only ===============================
// The command body is a plain template string run only by the LIVE editor (no vm harness in this
// repo's own offline suite for this engine) -- mirrors paragraph.cjs's own trackedInsertBody/
// trackedDeleteBody offline coverage SHAPE (presence of the track-mode bracket, the named refusal
// reasons, the restore-always-runs discipline), never executes the body.

test('trackedRangeCommandBody (GH #479 U5b): carries the SetTrackRevisions(true)->format->restore bracket, every named refusal reason, and the SAME property-write calls rangeCommandBody issues', () => {
  const body = formatting.trackedRangeCommandBody('GH393OUTSIDE marker', 'marker', { bold: true }, 1, 1);
  assert.match(body, /SetTrackRevisions\(true\)/);
  assert.match(body, /SetTrackRevisions\(wasTrackOn\)/);
  assert.match(body, /format-text-tracked-parent-not_found/);
  assert.match(body, /format-text-tracked-occurrence-drift/);
  assert.match(body, /format-text-tracked-occurrence-not_found/);
  assert.match(body, /format-text-tracked-style-not_found/);
  assert.match(body, /format-text-tracked-write-threw/);
  assert.match(body, /track-restore-failed/);
  // GH #479 U5b v5 (a LIVE finding): every TEXT_KEY is now set on a fresh ApiTextPr ('tp'),
  // written through ONE range.SetTextPr(tp) call -- never a direct range.SetX() call.
  assert.match(body, /tp\.SetBold\(wanted\.bold\)/);
  assert.match(body, /tp\.SetItalic\(wanted\.italic\)/);
  assert.match(body, /tp\.SetColor\(Api\.HexColor\(wanted\.color\.replace/);
  assert.match(body, /range\.SetTextPr\(tp\)/);
  assert.match(body, /paraPr\.SetJc\(/);
  assert.doesNotMatch(body, /__sessionAuthor/, 'the tracked write never passes an author argument to the engine -- meta.sessionAuthor:true is a pre-dispatch gate only, the SAME GH #474 v11 decision every other tracked primitive in this adapter already documents');
});

test('trackedRangeCommandBody (GH #479 U5b v5): a FRESH ApiTextPr is created and EVERY requested setter checked for existence BEFORE track mode is ever toggled -- a missing setter refuses named, 0 dispatch', () => {
  const body = formatting.trackedRangeCommandBody('GH393OUTSIDE marker', 'marker', { italic: true, color: '#FF0000' }, 1, 1);
  assert.match(body, /Api\.CreateTextPr/, 'the fresh ApiTextPr instance must be created');
  assert.match(body, /format-text-tracked-createtextpr-unavailable/);
  assert.match(body, /format-text-tracked-textpr-setter-unavailable/);
  assert.match(body, /missingSetter/);
  const createAt = body.indexOf('Api.CreateTextPr');
  const setterCheckAt = body.indexOf('format-text-tracked-textpr-setter-unavailable');
  const trackOnAt = body.indexOf('SetTrackRevisions(true)');
  assert.ok(createAt > 0 && createAt < trackOnAt, 'CreateTextPr must precede the track-on call');
  assert.ok(setterCheckAt > 0 && setterCheckAt < trackOnAt, 'the setter-existence check must precede the track-on call');
  // exactly ONE write call per dispatch: a single range.SetTextPr(tp), never a per-property
  // range.SetX() call for any TEXT_KEY. Matched WITH the trailing semicolon -- the actual
  // statement, not this test file's OWN prose mentioning the same call shape in a comment.
  const setTextPrCallSites = (body.match(/range\.SetTextPr\(tp\);/g) || []).length;
  assert.equal(setTextPrCallSites, 1, `expected exactly 1 range.SetTextPr(tp); statement, got ${setTextPrCallSites}`);
  assert.doesNotMatch(body, /range\.SetItalic\(/, 'italic must be set on tp, never directly on range, under track mode');
  assert.doesNotMatch(body, /range\.SetColor\(/, 'color must be set on tp, never directly on range, under track mode');
});

test('trackedRangeCommandBody (GH #479 U5b v5): a wanted object with NO text key at all never creates a tp and never calls range.SetTextPr', () => {
  const body = formatting.trackedRangeCommandBody('GH393OUTSIDE marker', 'marker', { alignment: 'center' }, 1, 1);
  // the TEMPLATE text is unconditional (see the pre-existing 'empty wanted still contains r.SetBold'
  // lesson on this same file) -- the RUNTIME guard (`Object.keys(wanted).some(...)`) is what this
  // test actually proves exists, not the absence of the SetBold/SetTextPr CALL TEXT itself.
  assert.match(body, /Object\.keys\(wanted\)\.some\(k => TEXT_KEYS\.includes\(k\)\)/);
  assert.match(body, /if \(tp\) \{/, 'the write block must be guarded on tp being non-null');
});

test('trackedRangeCommandBody (GH #479 U5b v5): every TEXT_KEY has its OWN appliedProperties.push, in the SAME order the tp.SetX() calls themselves run', () => {
  const body = formatting.trackedRangeCommandBody('GH393OUTSIDE marker', 'marker', { bold: true }, 1, 1);
  const pushed = [...body.matchAll(/appliedProperties\.push\('([a-zA-Z]+)'\)/g)].map(m => m[1]);
  assert.deepEqual(pushed, ['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'language', 'color', 'highlight', 'vertAlign', 'characterSpacing'], 'one push per TEXT_KEY, in the SAME order the writes themselves run');
});

test('trackedRangeCommandBody (GH #479 U5b v6): fontSize is doubled before tp.SetFontSize -- ApiRange.SetFontSize is points, ApiTextPr.SetFontSize (this tp instance) is half-points', () => {
  const body = formatting.trackedRangeCommandBody('GH393OUTSIDE marker', 'marker', { fontSize: 16 }, 1, 1);
  assert.match(body, /tp\.SetFontSize\(wanted\.fontSize \* 2\)/);
  assert.doesNotMatch(body, /tp\.SetFontSize\(wanted\.fontSize\);/, 'fontSize must never be passed to tp.SetFontSize unconverted');
});

test('trackedRangeCommandBody (GH #479 U5b): the style/occurrence-drift pre-checks happen BEFORE the track-mode bracket is ever entered -- a style/drift refusal must never toggle track mode at all', () => {
  const body = formatting.trackedRangeCommandBody('GH393OUTSIDE marker', 'marker', { bold: true }, 1, 1);
  const styleCheckAt = body.indexOf('format-text-tracked-style-not_found');
  const driftCheckAt = body.indexOf('format-text-tracked-occurrence-drift');
  const trackOnAt = body.indexOf('SetTrackRevisions(true)');
  assert.ok(styleCheckAt > 0 && styleCheckAt < trackOnAt, 'the style check must precede the track-on call');
  assert.ok(driftCheckAt > 0 && driftCheckAt < trackOnAt, 'the occurrence-drift check must precede the track-on call');
});

// ============================= verifyPrimitive: tracked (range) vs untracked dispatch ============

const trackedChangesBlocks = (changes, trackModeOn = true) => ({ blocks: BLOCKS, document: { trackChanges: trackChanges(changes, trackModeOn), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } });

test('verifyPrimitive (RANGE, tracked): ok when the target\'s fresh live read already shows the new format AND a NEW "other"/TextPr change appears, bound by reviewedElement -- track mode ON is read from before.primary', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  const afterChanges = [chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 0)];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.level, 'RANGE_TRACKED');
  assert.equal(r.evidence.boundCount, 1);
  assert.equal(r.evidence.unboundNewCount, 0);
  assert.equal(r.evidence.freshFormatHolds, true);
});

test('verifyPrimitive (RANGE, tracked): fails, named, when the fresh tracked-changes list carries NO matching new "other"/TextPr change -- the live value alone is not enough', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  // no new tracked change at all -- simulates a track-mode toggle that silently failed to engage
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges([], true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.boundCount, 0);
});

test('verifyPrimitive (RANGE, tracked): fails, named, when a NEW "other"/TextPr change appears but the fresh live read does NOT show the new value -- the pending-change-list entry alone is not enough', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  // the live read still shows the OLD value (bold: false) despite a pending change existing
  const afterBlocks = [REVISION_BLOCK, CLEAN];
  const afterChanges = [chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 0)];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.boundCount, 1);
  assert.equal(r.evidence.freshFormatHolds, false);
});

test('verifyPrimitive (RANGE, tracked, a SECOND property group -- zero\'s own ROUND_T2 wording "italic + color, vagy fontSize"): the SAME mechanism, a DIFFERENT TEXT_KEYS set -- the binding and the live-read check are generic across every text property, never special-cased to bold', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { italic: true, color: '#FF0000' } };
  const beforeBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { italic: false, color: '#000000' })], 'P2')];
  const before = { primary: { blocks: beforeBlocks, document: { trackChanges: trackChanges([], true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { italic: true, color: '#FF0000' })], 'P2')];
  const afterChanges = [chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 0)];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('verifyPrimitive: track mode OFF is UNAFFECTED by this round -- the untracked RANGE shape still runs (evidence.observed/level:"RANGE" present, never the tracked shape\'s own boundCount field)', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const beforeOff = { primary: primaryWith(BLOCKS, [], false) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  const afterOff = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges([], false), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyPrimitive(op, beforeOff, afterOff);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.level, 'RANGE');
  assert.equal(r.evidence.boundCount, undefined);
});

// ============================= verifyFormatTracked: direct, named RED/GREEN ======================

test('verifyFormatTracked (GH #479 U5b): binds a NEW "other"/TextPr change by reviewedElement, NEVER by object.engineInternalId alone (the U5c lesson -- here measured TO resolve, unlike a pending-deletion paragraph, but the binding is reviewedElement-first regardless)', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  const afterChanges = [chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 0)];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const { trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');
  const rows = trackedChangesListOf(after.primary.document, after.primary.blocks).changes;
  const textPrRow = rows.find(c => c.type === 'other' && c.rawType === 'TextPr');
  assert.ok(textPrRow, 'the TextPr row must resolve at all');
  assert.equal(textPrRow.reviewedElement, 'P2');
  const r = formatting.verifyFormatTracked(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyFormatTracked (GH #479 U5b): a DIFFERENT paragraph\'s own new TextPr change (SAME reviewedElement value never matching this target\'s own engineInternalId) does NOT satisfy the binding -- an unrelated pending formatting change can never be mistaken for this one', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  // the new TextPr change is bound to P1 (the UNRELATED revision block), not P2 (this target)
  const afterChanges = [chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P1', 0)];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyFormatTracked(op, before, after);
  assert.equal(r.ok, false, JSON.stringify(r.evidence));
  assert.equal(r.evidence.boundCount, 0);
  assert.equal(r.evidence.unboundNewCount, 1, 'the new TextPr change, bound to the UNRELATED P1 block, must be counted as unbound relative to this (P2) target');
});

test('verifyFormatTracked (GH #479 U5b): a PRE-EXISTING "other"/TextPr change with the SAME signature (author/date/reviewedElement) as before this operation ran does NOT count as new -- the SAME before/after novelty discipline verifyInsertTracked/verifyDeleteTracked already use', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const preExisting = chg('B', 'TextPr', '', '2026-11-17T09:00:00Z', 'P2', 0);
  const before = { primary: { blocks: BLOCKS, document: { trackChanges: trackChanges([preExisting], true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  // the SAME single change, unchanged -- no NEW TextPr change was ever added by this operation
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges([preExisting], true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyFormatTracked(op, before, after);
  assert.equal(r.ok, false, JSON.stringify(r.evidence));
  assert.equal(r.evidence.boundCount, 0);
  assert.equal(r.evidence.unboundNewCount, 0);
});

test('verifyFormatTracked (GH #479 U5b v2, the MEASURED fix): a matchText spanning TWO runs with DIFFERING pre-existing formatting -- the engine writes ONE TextPr change PER RUN, so 2 new, target-bound TextPr changes from a SINGLE correct operation must still pass (>= 1, never === 1)', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  // TWO new TextPr rows, BOTH bound to the same target element (P2) -- the per-run split
  const afterChanges = [
    chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 0),
    chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 1),
  ];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyFormatTracked(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.boundCount, 2);
  assert.equal(r.evidence.unboundNewCount, 0);
});

test('verifyFormatTracked (GH #479 U5b v2, zero\'s own named RED): 1 bound new TextPr PLUS 1 unrelated, UNBOUND new "other" change (a different paragraph\'s own new pending formatting change, landing in the SAME dispatch window) fails -- the unbound one must never be silently absorbed into this operation\'s own proof', () => {
  const op = { intent: 'format_text', selector: { text: CLEAN.text }, matchText: 'marker', format: { bold: true } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterBlocks = [REVISION_BLOCK, para('GH393OUTSIDE marker', [run('GH393OUTSIDE ', 0, 13), run('marker', 13, 19, { bold: true })], 'P2')];
  const afterChanges = [
    chg('B', 'TextPr', '', '2026-11-17T10:00:00Z', 'P2', 0), // bound to this target
    chg('C', 'TextPr', '', '2026-11-17T10:00:01Z', 'P1', 0), // unrelated, bound to P1 instead
  ];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = formatting.verifyFormatTracked(op, before, after);
  assert.equal(r.ok, false, JSON.stringify(r.evidence));
  assert.equal(r.evidence.boundCount, 1);
  assert.equal(r.evidence.unboundNewCount, 1);
});

// ============================= structural shape: the shared classify()/classifyInner() wrapper ===

test('GH #479 U5b: formatting.cjs\'s own classify() wrapper still calls the shared trackChangesRefusal and still conditions the pending-revisions override on diagnosePendingRevisionGate -- unaffected by this round\'s own track-mode branch', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'formatting.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'formatting.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /diagnosePendingRevisionGate\(primary, op\)/, 'formatting.cjs must still condition the override on its own diagnosePendingRevisionGate');
});
