'use strict';

/**
 * GH #479 U5a (Track Changes 10/10 follow-up, parent #467, internal tracker, kiosztva zero comment
 * #ref). Narrows the blanket `document-track-changes-on-unsupported` refusal for
 * insert_paragraph_before/insert_paragraph_after ONLY -- move_paragraph_before/
 * move_paragraph_after stay at the unconditional blanket refusal (U5b, out of scope here; see
 * docx-gh479-u4-delete-move-pending-revision-narrowing.test.cjs's own unchanged move tests).
 * Reuses the EXACT SAME classifyUnderTrackMode shape text.cjs's own U2 already established (one
 * gate -- diagnosePendingRevisionGate, the U1 rule, reused verbatim -- then a dispatch), but
 * NEVER delegates to replace_text_tracked/track-insert.cjs/track-delete.cjs: all three operate on
 * a SUBSTRING inside an EXISTING paragraph's own text, never on a whole paragraph BLOCK, which is
 * what insert_paragraph_before/after themselves create even outside track mode. paragraph.cjs's
 * own trackedInsertBody instead applies the SAME document-global
 * SetTrackRevisions(true)->op->restore bracket GH #474/#475/#476 already proved LIVE, one
 * structural level up -- LIVE-measured, prod /7, by this card's own harness extension (ROUND_M/M2).
 *
 * GH #479 U5a v3 (a LIVE finding): delete_paragraph was tried here too in v1/v2, and MEASURED,
 * LIVE, to dispatch an UNTRACKED, physical delete under track mode on this engine (a whole-
 * paragraph `ApiParagraph.Delete()`) -- never the "paragraph stays, pending-deleted" shape the
 * card wanted. REMOVED entirely from this family's own track-mode narrowing for that round:
 * delete_paragraph under track mode ON stayed the unconditional blanket refusal
 * (document-track-changes-on-unsupported, 0 dispatch) until a DIFFERENT engine mechanism could
 * be measured -- a range-level tracked deletion of a whole paragraph's own content, deferred to
 * a SEPARATE, future unit (U5c).
 *
 * GH #479 U5c (a LIVE finding -- the deferred measurement is in, two independent diagnostic
 * rounds, both found the SAME shape): delete_paragraph REJOINS this family's own track-mode
 * narrowing. `ApiRange.Delete()` over the target's own FULL content range (`target.GetRange()`,
 * no arguments -- covers the text AND the paragraph mark on this engine) leaves the block
 * PHYSICALLY PRESENT, with a NEW pending 'deletion' entry for the text and a NEW 'ParaRem'-
 * rawType entry for the mark, both bound to the SAME element -- the "paragraph stays, pending-
 * deleted" shape this card wanted all along, just reached through a different API call than the
 * one U5a v1/v2 tried. The ONE boundary carried over, unchanged, from U5a v3: a target resolving
 * to a LIST ITEM stays at the SAME unconditional blanket refusal (out of this round's own scope
 * too) -- the tests below prove both the new APPLY path and this one surviving boundary.
 *
 * Fixture convention (run/para/chg/trackChanges helpers) copied verbatim from
 * docx-gh479-u2-track-mode-tracked-write.test.cjs / docx-gh479-u4-delete-move-pending-revision-
 * narrowing.test.cjs, so a resolvable allChanges row is built the SAME way those files' own
 * tests already prove it resolves.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter } = require('../../src/adapters/docx/adapter.cjs');
const paragraph = require('../../src/adapters/docx/families/paragraph.cjs');

const run = (t, start, end) => ({ text: t, start, end, format: {} });
const para = (t, runs, engineInternalId, extra = {}) => ({
  kind: 'paragraph', text: t, runs,
  engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId,
  locator: { fingerprint: 'x' },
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
const ONE_CHANGE = [chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)];

// the SAME single-section-array convention docx-gh479-u4-delete-move-pending-revision-narrowing.
// test.cjs's own primaryWith uses, keeping GH #413's own closesSectionBoundary guard (a separate,
// pre-existing, unrelated check) out of this file's own delete fixtures.
function primaryWith(blocks, allChanges, trackModeOn = false) {
  return { blocks, document: { trackChanges: trackChanges(allChanges, trackModeOn), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } };
}

const REVISION_BLOCK = para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1');
const CLEAN_MIDDLE = para('A clean paragraph', [run('A clean paragraph', 0, 18)], 'P2');
const TRAILING = para('A trailing paragraph', [run('A trailing paragraph', 0, 21)], 'P3');
const BLOCKS = [REVISION_BLOCK, CLEAN_MIDDLE, TRAILING];

// ============================= classify, through the adapter (the real dispatch path) =========

for (const intent of ['insert_paragraph_before', 'insert_paragraph_after']) {
  test(`${intent} GREEN (GH #479 U5a): track mode ON + a CLEAN anchor reaches APPLY (dispatched via trackedInsertBody)`, () => {
    const primary = primaryWith(BLOCKS, [], true);
    const op = { intent, selector: { text: CLEAN_MIDDLE.text }, text: 'Brand new paragraph text, never seen elsewhere' };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });

  test(`${intent} RED CONTROL (GH #479 U5a): track mode ON + an anchor that CARRIES an existing pending revision still refuses, named document-has-pending-revisions -- the U1 rule, reused verbatim under track mode`, () => {
    const primary = primaryWith(BLOCKS, ONE_CHANGE, true);
    const op = { intent, selector: { text: REVISION_BLOCK.text }, text: 'Brand new paragraph text, never seen elsewhere' };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-has-pending-revisions');
    assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
  });

  test(`${intent} RED CONTROL (GH #479 U5a): track mode ON + an unresolvable anchor refuses the SAME way as track mode OFF -- classifyInner's own unresolved-anchor refusal runs BEFORE this round's own track-mode delegation is ever reached`, () => {
    const primary = primaryWith(BLOCKS, [], true);
    const op = { intent, selector: { text: 'this anchor text does not exist anywhere in the document' }, text: 'Brand new paragraph text, never seen elsewhere' };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'insert-anchor-not-found');
  });

  test(`${intent} RED CONTROL (GH #479 U5a): track mode OFF is UNAFFECTED by this round -- a clean anchor reaches the SAME untracked APPLY as before`, () => {
    const primary = primaryWith(BLOCKS, [], false);
    const op = { intent, selector: { text: CLEAN_MIDDLE.text }, text: 'Brand new paragraph text, never seen elsewhere' };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'APPLY');
  });
}

// ============================= delete_paragraph: narrowed under track mode too (U5c) ===========
// Four angles, all through the REAL dispatch path (docxAdapter.classifyOperation), never a
// direct family call that could mask an adapter-level regression:

test('delete_paragraph GREEN (GH #479 U5c): track mode ON + a CLEAN target reaches APPLY (dispatched via trackedDeleteBody) -- the SAME U1 rule insert already has, reused verbatim', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
});

test('delete_paragraph RED CONTROL (GH #479 U5c): track mode ON + a target CARRYING an existing pending revision still refuses, named document-has-pending-revisions -- the U1 rule, reused verbatim under track mode, the SAME shape insert\'s own anchor check already proves', () => {
  const primary = primaryWith(BLOCKS, ONE_CHANGE, true);
  const op = { intent: 'delete_paragraph', selector: { text: REVISION_BLOCK.text } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.deepEqual(r.evidence.targetRevisionGate, { reason: 'target-carries-revision', matchIndex: 0, blockIndex: 0 });
});

test('delete_paragraph RED (GH #479 U5c, surviving boundary): a LIST ITEM target under track mode ON stays the unconditional blanket refusal -- out of this round\'s own scope, checked directly by classify() BEFORE classifyUnderTrackMode is ever called for this intent, so the reason is the blanket one, never document-has-pending-revisions', () => {
  const listBlock = { kind: 'list', items: [
    { kind: 'list_item', text: 'first item', prev: null, next: 'second item', node: { text: 'first item' } },
    { kind: 'list_item', text: 'second item', prev: 'first item', next: null, node: { text: 'second item' } },
  ] };
  const primary = primaryWith([REVISION_BLOCK, listBlock], ONE_CHANGE, true);
  const op = { intent: 'delete_paragraph', selector: { text: 'second item' } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('delete_paragraph GREEN (GH #479 U5a v3): track mode OFF is UNAFFECTED by this round -- a clean target reaches the SAME untracked APPLY as before (GH #479 U4)', () => {
  const primary = primaryWith(BLOCKS, [], false);
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'APPLY');
});

// ============================= move_paragraph_before / move_paragraph_after: unchanged, U5b =====
// A single, direct sanity check that this round did not accidentally widen move too -- the full
// move coverage stays in docx-gh479-u4-delete-move-pending-revision-narrowing.test.cjs, untouched.

for (const intent of ['move_paragraph_before', 'move_paragraph_after']) {
  test(`${intent} RED CONTROL (GH #479 U5a sanity check, unchanged scope): track mode ON still stays the unconditional blanket refusal -- move is U5b, not touched by this round`, () => {
    const primary = primaryWith(BLOCKS, [], true);
    const op = { intent, selector: { text: CLEAN_MIDDLE.text }, destinationSelector: { text: TRAILING.text } };
    const r = docxAdapter.classifyOperation(primary, op);
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  });
}

// ============================= classifyUnderTrackMode / direct family calls ====================

test('isTrackModeOn: reads primary.document.trackChanges.trackModeOn directly, never guessed', () => {
  assert.equal(paragraph.isTrackModeOn(primaryWith(BLOCKS, [], true)), true);
  assert.equal(paragraph.isTrackModeOn(primaryWith(BLOCKS, [], false)), false);
  assert.equal(paragraph.isTrackModeOn({ blocks: BLOCKS, document: {} }), false);
  assert.equal(paragraph.isTrackModeOn(null), false);
});

test('classifyUnderTrackMode: a clean insert anchor returns classifyInner\'s OWN APPLY verbatim -- never a second, independently re-derived resolution', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'Brand new paragraph text, never seen elsewhere' };
  const r = paragraph.classifyUnderTrackMode(primary, op, { state: 'APPLY', evidence: { anchor: CLEAN_MIDDLE.text, side: 'after' } });
  assert.deepEqual(r, { state: 'APPLY', evidence: { anchor: CLEAN_MIDDLE.text, side: 'after' } });
});

test('classify: delete_paragraph DOES call classifyUnderTrackMode now (GH #479 U5c) -- EXCEPT when its own resolved subject is a list item, which returns the blanket trackGate directly instead', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'paragraph.cjs'), 'utf8');
  assert.match(src, /if \(reason === 'document-track-changes-on-unsupported'\) \{\s*\n\s*if \(INSERT\[op\.intent\]\) return classifyUnderTrackMode\(primary, op, result\);\s*\n\s*if \(op\.intent === 'delete_paragraph'\) \{\s*\n\s*const subject = resolveDeleteSubject\(primary, subjectSelector\(op\)\);\s*\n\s*if \(subject\.ok && subject\.listItem\) return trackGate;\s*\n\s*return classifyUnderTrackMode\(primary, op, result\);\s*\n\s*\}\s*\n\s*return trackGate;/, 'the track-mode branch must check delete_paragraph too, with a list-item guard that returns trackGate directly');
});

// ============================= resolve: __trackedWrite tagging =================================

test('resolve: track mode ON tags the resolved INSERT anchor __trackedWrite:true', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'new' };
  const r = paragraph.resolve(primary, { text: CLEAN_MIDDLE.text }, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedWrite, true);
  assert.equal(r.target.text, CLEAN_MIDDLE.text);
});

test('resolve: track mode ON tags the resolved DELETE subject __trackedWrite:true too (GH #479 U5c) -- the SAME tag insert already gets', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const r = paragraph.resolve(primary, { text: CLEAN_MIDDLE.text }, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedWrite, true);
});

test('resolve: track mode ON does NOT tag a resolved DELETE subject that is a LIST ITEM -- the SAME surviving boundary classify() checks before ever reaching here', () => {
  const listBlock = { kind: 'list', items: [
    { kind: 'list_item', text: 'first item', prev: null, next: 'second item', node: { text: 'first item' } },
    { kind: 'list_item', text: 'second item', prev: 'first item', next: null, node: { text: 'second item' } },
  ] };
  const primary = primaryWith([CLEAN_MIDDLE, listBlock], [], true);
  const op = { intent: 'delete_paragraph', selector: { text: 'second item' } };
  const r = paragraph.resolve(primary, { text: 'second item' }, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedWrite, undefined);
});

test('resolve: track mode OFF never tags the target -- the untracked path, unaffected', () => {
  const primary = primaryWith(BLOCKS, [], false);
  const op = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'new' };
  const r = paragraph.resolve(primary, { text: CLEAN_MIDDLE.text }, { operation: op });
  assert.equal(r.ok, true);
  assert.equal(r.target.__trackedWrite, undefined);
});

test('resolve: a MOVE is never tagged, even under track mode ON -- move is out of this round\'s own scope (U5b)', () => {
  const primary = primaryWith(BLOCKS, [], true);
  const op = { intent: 'move_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, destinationSelector: { text: TRAILING.text } };
  const r = paragraph.resolve(primary, { text: CLEAN_MIDDLE.text }, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.__trackedWrite, undefined);
});

// ============================= lower: tracked body/meta selection ==============================

test('lower: INSERT with __trackedWrite dispatches via trackedInsertBody, meta carries sessionAuthor/publicReceipt', () => {
  const op = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'new' };
  const target = { __trackedWrite: true, text: CLEAN_MIDDLE.text };
  const r = paragraph.lower(op, target);
  assert.equal(r.body, paragraph.trackedInsertBody(CLEAN_MIDDLE.text, 'after', 'new'));
  assert.equal(r.meta.family, 'paragraph');
  assert.equal(r.meta.action, 'insertTracked');
  assert.equal(r.meta.sessionAuthor, true);
  assert.equal(r.meta.publicReceipt, true);
});

test('lower: INSERT WITHOUT __trackedWrite dispatches via the plain, untracked insertBody -- unaffected', () => {
  const op = { intent: 'insert_paragraph_before', selector: { text: CLEAN_MIDDLE.text }, text: 'new' };
  const target = { text: CLEAN_MIDDLE.text };
  const r = paragraph.lower(op, target);
  assert.equal(r.body, paragraph.insertBody(CLEAN_MIDDLE.text, 'before', 'new'));
  assert.equal(r.meta.sessionAuthor, undefined);
  assert.equal(r.meta.publicReceipt, undefined);
});

test('lower: DELETE with __trackedWrite dispatches via trackedDeleteBody, meta carries sessionAuthor/publicReceipt (GH #479 U5c) -- the SAME shape INSERT already has', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const target = { __trackedWrite: true, text: CLEAN_MIDDLE.text };
  const r = paragraph.lower(op, target);
  assert.equal(r.body, paragraph.trackedDeleteBody(CLEAN_MIDDLE.text));
  assert.equal(r.meta.family, 'paragraph');
  assert.equal(r.meta.action, 'deleteTracked');
  assert.equal(r.meta.sessionAuthor, true);
  assert.equal(r.meta.publicReceipt, true);
});

test('lower: DELETE WITHOUT __trackedWrite dispatches via the plain, untracked deleteBody -- unaffected', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const untaggedTarget = { text: CLEAN_MIDDLE.text };
  const r = paragraph.lower(op, untaggedTarget);
  assert.equal(r.body, paragraph.deleteBody(CLEAN_MIDDLE.text));
  assert.equal(r.meta.sessionAuthor, undefined);
  assert.equal(r.meta.publicReceipt, undefined);
});

test('trackedDeleteBody (GH #479 U5c): carries the SetTrackRevisions(true)->delete->restore bracket, every named refusal reason, GetRange() with NO arguments, and never an author argument to the engine call', () => {
  const body = paragraph.trackedDeleteBody('Target text');
  assert.match(body, /SetTrackRevisions\(true\)/);
  assert.match(body, /SetTrackRevisions\(wasTrackOn\)/);
  assert.match(body, /delete-paragraph-tracked-target-not_found/);
  assert.match(body, /delete-paragraph-tracked-refused/);
  assert.match(body, /delete-paragraph-tracked-threw/);
  assert.match(body, /track-restore-failed/);
  assert.match(body, /target\.GetRange\(\)/);
  assert.doesNotMatch(body, /__sessionAuthor/, 'the tracked write never passes an author argument to the engine -- meta.sessionAuthor:true is a pre-dispatch gate only, the SAME GH #474 v11 decision track-insert.cjs\'s own commandBody already documents');
});

test('trackedDeleteBody (GH #479 U5c, zero\'s own MI A KESZ wording): the generated body text NEVER calls target.Delete() -- the whole-paragraph API GH #479 U5a v1/v2 measured to be an UNTRACKED, physical delete on this engine. Only ever range.Delete()', () => {
  const body = paragraph.trackedDeleteBody('Target text');
  assert.doesNotMatch(body, /target\.Delete\(\)/, 'trackedDeleteBody must never call the whole-paragraph Delete() -- only range.Delete(), on the range object');
  assert.match(body, /range\.Delete\(\)/);
});

// ============================= trackedInsertBody: shape only ====================================
// The command body is a plain template string run only by the LIVE editor (no vm harness in this
// repo's own offline suite for this engine) -- this check mirrors track-insert.cjs's own offline
// coverage SHAPE (presence of the track-mode bracket, the named refusal reasons, the
// restore-always-runs discipline), never executes the body.

test('trackedInsertBody: carries the SetTrackRevisions(true)->insert->restore bracket, every named refusal reason, and never an author argument to the engine call', () => {
  const body = paragraph.trackedInsertBody('Anchor text', 'after', 'New paragraph text');
  assert.match(body, /SetTrackRevisions\(true\)/);
  assert.match(body, /SetTrackRevisions\(wasTrackOn\)/);
  assert.match(body, /insert-paragraph-tracked-anchor-not_found/);
  assert.match(body, /insert-paragraph-tracked-refused/);
  assert.match(body, /insert-paragraph-tracked-threw/);
  assert.match(body, /track-restore-failed/);
  assert.match(body, /InsertParagraph\(paragraph, "after", true\)/);
  assert.doesNotMatch(body, /__sessionAuthor/, 'the tracked write never passes an author argument to the engine -- meta.sessionAuthor:true is a pre-dispatch gate only, the SAME GH #474 v11 decision track-insert.cjs\'s own commandBody already documents');
});

// ============================= verifyPrimitive: tracked insert, untracked delete ================

const trackedChangesBlocks = (changes, trackModeOn = true) => ({ blocks: BLOCKS, document: { trackChanges: trackChanges(changes, trackModeOn), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } });

test('verifyPrimitive (INSERT, tracked): ok when the new paragraph is physically present, directionally adjacent, AND a NEW pending insertion carrying op.text appears -- track mode ON is read from before.primary', () => {
  const op = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'Brand new inserted text' };
  const before = { primary: trackedChangesBlocks([]) };
  const insertedPara = para('Brand new inserted text', [run('Brand new inserted text', 0, 24)], 'NEW1');
  const afterBlocks = [REVISION_BLOCK, CLEAN_MIDDLE, insertedPara, TRAILING];
  const afterChanges = [chg('B', 'TextAdd', 'Brand new inserted text', '2026-11-16T10:00:00Z', 'NEW1', 0)];
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = paragraph.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.directional, true);
  assert.equal(r.evidence.matchCount, 1);
});

test('verifyPrimitive (INSERT, tracked): fails, named, when the fresh tracked-changes list carries NO matching new insertion -- the physical placement alone is not enough', () => {
  const op = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'Brand new inserted text' };
  const before = { primary: trackedChangesBlocks([]) };
  const insertedPara = para('Brand new inserted text', [run('Brand new inserted text', 0, 24)], 'NEW1');
  const afterBlocks = [REVISION_BLOCK, CLEAN_MIDDLE, insertedPara, TRAILING];
  // no new tracked change at all -- simulates a track-mode toggle that silently failed to engage
  const after = { primary: { blocks: afterBlocks, document: { trackChanges: trackChanges([], true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = paragraph.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.matchCount, 0);
});

// GH #479 U5c v2 (a LIVE finding): the AFTER block carrying the SAME text/position as the
// target, but `engineInternalId: null` -- the MEASURED shape (inventory.cjs's own attachTo(),
// text-match based, leaves a pending-deletion paragraph's own block-level id null even though
// the raw engine still has one) -- reproduced here directly, rather than reusing the plain
// CLEAN_MIDDLE fixture (whose own engineInternalId stays 'P2', hiding the exact defect v1's own
// tests never caught). `reviewedElement: 'P2'` on both tracked-change rows is UNAFFECTED by this
// -- it is read straight off the engine's own change record, never through attachTo().
const CLEAN_MIDDLE_AFTER_PENDING_DELETE = { ...CLEAN_MIDDLE, engineInternalId: null };
const DELETE_TRACKED_AFTER_BLOCKS = [REVISION_BLOCK, CLEAN_MIDDLE_AFTER_PENDING_DELETE, TRAILING];

test('verifyPrimitive (DELETE, tracked, GH #479 U5c v2): ok when the target block is PHYSICALLY STILL PRESENT (block count unchanged) AND a NEW pending deletion (the full text) AND a NEW ParaRem entry both appear, both bound by reviewedElement -- the MEASURED shape, including the AFTER block\'s own engineInternalId coming back null', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterChanges = [
    chg('B', 'TextRem', CLEAN_MIDDLE.text, '2026-11-16T10:00:00Z', 'P2', 0),
    chg('B', 'ParaRem', '', '2026-11-16T10:00:00Z', 'P2', 1),
  ];
  const after = { primary: { blocks: DELETE_TRACKED_AFTER_BLOCKS, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = paragraph.verifyPrimitive(op, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.blockCountUnchanged, true);
  assert.equal(r.evidence.deletionMatchCount, 1);
  assert.equal(r.evidence.paraRemMatchCount, 1);
});

test('verifyPrimitive (DELETE, tracked, GH #479 U5c v2): fails, named, when the fresh tracked-changes list carries the deletion but NO ParaRem entry -- the mark\'s own deletion did not land, half the measured shape is not enough (SAME null-engineInternalId AFTER block as the GREEN case above)', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterChanges = [chg('B', 'TextRem', CLEAN_MIDDLE.text, '2026-11-16T10:00:00Z', 'P2', 0)];
  const after = { primary: { blocks: DELETE_TRACKED_AFTER_BLOCKS, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = paragraph.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.deletionMatchCount, 1);
  assert.equal(r.evidence.paraRemMatchCount, 0);
});

test('verifyPrimitive (DELETE, tracked, GH #479 U5c v2): fails, named, when the target block is GONE -- the block-count proof catches a mechanism that excised the block despite also reporting tracked changes', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterChanges = [
    chg('B', 'TextRem', CLEAN_MIDDLE.text, '2026-11-16T10:00:00Z', 'P2', 0),
    chg('B', 'ParaRem', '', '2026-11-16T10:00:00Z', 'P2', 1),
  ];
  const afterBlocksWithoutTarget = [REVISION_BLOCK, TRAILING];
  const after = { primary: { blocks: afterBlocksWithoutTarget, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = paragraph.verifyPrimitive(op, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.blockCountUnchanged, false);
});

test('verifyPrimitive (DELETE, tracked, GH #479 U5c v2, RED on the v1 binding): the bound-by-engineInternalId check v1 used can NEVER match this measured shape -- object.engineInternalId stays unavailable/null even on a CORRECT tracked delete, so a binding that requires `object.engineInternalId === targetEngineId` would always report 0 matches here, regardless of how many tests like the GREEN case above exist', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const before = { primary: trackedChangesBlocks([]) };
  const afterChanges = [
    chg('B', 'TextRem', CLEAN_MIDDLE.text, '2026-11-16T10:00:00Z', 'P2', 0),
    chg('B', 'ParaRem', '', '2026-11-16T10:00:00Z', 'P2', 1),
  ];
  const after = { primary: { blocks: DELETE_TRACKED_AFTER_BLOCKS, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const r = paragraph.verifyPrimitive(op, before, after);
  // the v2 fix's own result is ok:true (asserted above); this test documents WHY the v1 shape
  // (object.engineInternalId === targetEngineId) could never have produced it -- read straight
  // off the SAME tracked-changes computation inventory.cjs exposes, never re-derived.
  const { trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');
  const rows = trackedChangesListOf(after.primary.document, after.primary.blocks).changes;
  const delRow = rows.find(c => c.type === 'deletion' && c.value === CLEAN_MIDDLE.text);
  const paraRemRow = rows.find(c => c.type === 'other' && c.rawType === 'ParaRem');
  assert.ok(delRow, 'the deletion row must resolve at all');
  assert.ok(paraRemRow, 'the ParaRem row must resolve at all');
  assert.notEqual(delRow.object && delRow.object.engineInternalId, 'P2', 'the deletion row\'s own object.engineInternalId must NOT equal the target\'s engineInternalId -- that is exactly the measured defect');
  assert.notEqual(paraRemRow.object && paraRemRow.object.engineInternalId, 'P2', 'the ParaRem row\'s own object.engineInternalId must NOT equal the target\'s engineInternalId either');
  assert.equal(r.ok, true, 'yet verifyPrimitive() must still be ok:true -- v2\'s own reviewedElement-based binding, not object.engineInternalId, is what makes this pass');
});

test('verifyPrimitive: track mode OFF is UNAFFECTED by this round -- the untracked verifyInsert/verifyDelete shapes still run (evidence.insertedCount / evidence.remaining present, never the tracked shape\'s own fields)', () => {
  const insertOp = { intent: 'insert_paragraph_after', selector: { text: CLEAN_MIDDLE.text }, text: 'An ordinary inserted paragraph' };
  const insertedPara = para('An ordinary inserted paragraph', [run('An ordinary inserted paragraph', 0, 31)], 'NEW2');
  const beforeOff = { primary: primaryWith(BLOCKS, [], false) };
  const afterOff = { primary: primaryWith([REVISION_BLOCK, CLEAN_MIDDLE, insertedPara, TRAILING], [], false) };
  const insertResult = paragraph.verifyPrimitive(insertOp, beforeOff, afterOff);
  assert.equal(typeof insertResult.evidence.insertedCount, 'number');
  assert.equal(insertResult.evidence.matchCount, undefined);

  const deleteOp = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const afterDeleteOff = { primary: primaryWith([REVISION_BLOCK, TRAILING], [], false) };
  const deleteResult = paragraph.verifyPrimitive(deleteOp, beforeOff, afterDeleteOff);
  assert.equal(typeof deleteResult.evidence.remaining, 'number');
  assert.equal(deleteResult.evidence.stillPresent, undefined);
});

// ============================= wholeTaskChecks (L2): delete, always untracked (U5a v3) ==========

test('wholeTaskChecks (DELETE, track mode ON, GH #479 U5c): a pending tracked deletion carrying the exact text is the L2 proof now -- "deleted text absent" would wrongly fail, since the tracked write leaves the block physically present', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const afterChanges = [chg('B', 'TextRem', CLEAN_MIDDLE.text, '2026-11-16T10:00:00Z', 'P2', 0)];
  const finalObservation = { primary: { blocks: BLOCKS, document: { trackChanges: trackChanges(afterChanges, true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const checks = paragraph.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true, JSON.stringify(checks));
  assert.match(checks[0].name, /pending tracked deletion/);
});

test('wholeTaskChecks (DELETE, track mode ON, GH #479 U5c): fails, named, when no matching pending deletion exists for the text', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const finalObservation = { primary: { blocks: BLOCKS, document: { trackChanges: trackChanges([], true), protection: UNPROTECTED, sections: [{ header: {}, footer: {} }] } } };
  const checks = paragraph.wholeTaskChecks(op, finalObservation);
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, false, JSON.stringify(checks));
});

test('wholeTaskChecks (DELETE, track mode OFF): the UNCHANGED "deleted text absent" check still runs -- unaffected by this round', () => {
  const op = { intent: 'delete_paragraph', selector: { text: CLEAN_MIDDLE.text } };
  const finalObservation = { primary: primaryWith([REVISION_BLOCK, TRAILING], [], false) };
  const checks = paragraph.wholeTaskChecks(op, finalObservation);
  assert.equal(checks[0].ok, true, JSON.stringify(checks));
  assert.match(checks[0].name, /absent/);
});

// ============================= structural shape: the shared classify()/classifyInner() wrapper =

test('GH #479 U5a: paragraph.cjs\'s own classify() wrapper still calls the shared trackChangesRefusal and still conditions the pending-revisions override on diagnosePendingRevisionGate -- unaffected by this round\'s own track-mode branch', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'paragraph.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'paragraph.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /diagnosePendingRevisionGate\(primary, op\)/, 'paragraph.cjs must still condition the override on its own diagnosePendingRevisionGate');
});
