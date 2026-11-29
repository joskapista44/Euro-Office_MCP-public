'use strict';

/**
 * GH #468 (Track Changes 1/10, parent #467): read_text's THREE named views -- `original` (every
 * change rejected), `final` (every change accepted -- GH #418's existing `text`, unchanged
 * semantics), `markup` (with the changes, UNAMBIGUOUS runs marked `{+inserted+}`/`{-deleted-}`;
 * an ambiguous run is left PLAIN, never guessed -- GH #468 v2 review point 3) -- per block
 * (`original`/`markup` on `revisionInfoOf`'s own result, included on the SERIALIZED block ONLY
 * when they differ from `text` -- v2 review point 2) and document-level (`trackChangesViewsOf`,
 * joined from the already-projected `blocks[]`; `{ identical: true }` when nothing is pending;
 * `complete: false` + `incompleteBlocks` naming WHICH block and WHY -- ambiguous exclusion or a
 * table/list's own v1 boundary -- when the joined view cannot be trusted as a full resolution --
 * v2 review point 1). Offline only, same fixture shapes GH #418's own test file uses (hand-built
 * `inv.blocks`/`inv.document`, never a live read).
 *
 * The read itself changes nothing -- no new driver call, no Accept/RejectAll anywhere in this
 * unit; the parent's READ-side symmetry requirement is: these views, the document's `text`, the
 * author and the saved OOXML must all still agree after a reopen (the LIVE harness is where that
 * is actually measured, not here).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { trackChangesContextOf, revisionInfoOf, trackChangesViewsOf, locatedRevisionsOf, DOCX_PROJECTIONS } = require('../../src/server/read-tools.cjs');

const run = (text, start, end) => ({ text, start, end, format: {} });
const block = (text, runs) => ({ kind: 'paragraph', text, runs, locator: { fingerprint: 'x' } });
const tc = (TextAdd, TextRem) => ({ document: { trackChanges: { trackModeOn: false, pendingRevisionCount: TextAdd.length + TextRem.length, textChanges: { TextAdd, TextRem } } } });

test('insertion only: original excludes it, final and markup keep it', () => {
  const blocks = [block('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)])];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'INSERTED' }], []).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.originalText, 'Keep  end', 'the inserted run is removed, as if rejected');
  assert.equal(out.text, blocks[0].text, 'final: insertions are current content -- never excluded (GH #418, unchanged)');
  assert.equal(out.markupText, 'Keep {+INSERTED+} end', 'markup: the unambiguous insertion is marked (v2 review point 3)');
  assert.equal(out.insertionTextAmbiguous, false);
});

test('deletion only: original keeps it, final excludes it, markup keeps it (mirrors GH #418 test 1, for the new fields)', () => {
  const blocks = [block('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)])];
  const ctx = trackChangesContextOf(tc([], [{ author: 'A', text: 'DELETEME' }]).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.originalText, blocks[0].text, 'original: nothing deleted yet -- the rejected state keeps it');
  assert.equal(out.text, 'Keep  end');
  assert.equal(out.markupText, 'Keep {-DELETEME-} end', 'markup: the unambiguous deletion is marked (v2 review point 3)');
  assert.equal(out.insertionTextAmbiguous, false, 'no candidate insertion at all -- not ambiguous, just absent');
});

test('insertion AND deletion in the same paragraph: the three views all differ, correctly, from the same raw text', () => {
  const blocks = [block('Keep OLDTEXT and NEWTEXT end', [run('Keep ', 0, 5), run('OLDTEXT', 5, 12), run(' and ', 12, 17), run('NEWTEXT', 17, 24), run(' end', 24, 28)])];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'NEWTEXT' }], [{ author: 'A', text: 'OLDTEXT' }]).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.markupText, 'Keep {-OLDTEXT-} and {+NEWTEXT+} end', 'markup: both marked, unambiguous on both axes');
  assert.equal(out.text, 'Keep  and NEWTEXT end', 'final: the deletion gone, the insertion kept (accept all)');
  assert.equal(out.originalText, 'Keep OLDTEXT and  end', 'original: the insertion gone, the deletion kept (reject all)');
  assert.deepEqual(out.revisions, [{ type: 'delete', author: 'A', text: 'OLDTEXT' }, { type: 'insert', author: 'A', text: 'NEWTEXT' }]);
});

test('an ambiguous insertion (the same text occurs twice) leaves original unchanged and sets insertionTextAmbiguous, WITHOUT touching final/revisions', () => {
  const b1 = block('Price 80 pont', [run('Price ', 0, 6), run('80 pont', 6, 13)]);
  const b2 = block('Also 80 pont here', [run('Also ', 0, 5), run('80 pont', 5, 12), run(' here', 12, 17)]);
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: '80 pont' }], []).document, [b1, b2]);
  const out = revisionInfoOf(b1, ctx);
  assert.equal(out.originalText, b1.text, 'ambiguous -- never half-corrected, same discipline as a deletion ambiguity');
  assert.equal(out.insertionTextAmbiguous, true);
  assert.equal(out.text, b1.text, 'final is unaffected: GH #418 never excluded insertions in the first place');
  assert.deepEqual(out.revisions, [], 'an ambiguous insert is still silently omitted from revisions[] -- GH #418\'s own rule, unchanged');
  assert.equal(out.markupText, b1.text, 'markup: an ambiguous run is left PLAIN, never guessed either way (v2 review point 3)');
});

test('an ambiguous deletion does not force original to be ambiguous too, and vice versa -- the two flags are independent', () => {
  // the deletion text ('80 pont') occurs on two runs across the document -> revisionTextAmbiguous; the
  // insertion ('NEWVAL') is unique -> insertionTextAmbiguous stays false, original still resolves.
  const b1 = block('Price 80 pont and NEWVAL', [run('Price ', 0, 6), run('80 pont', 6, 13), run(' and ', 13, 18), run('NEWVAL', 18, 24)]);
  const b2 = block('Also 80 pont', [run('Also ', 0, 5), run('80 pont', 5, 12)]);
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'NEWVAL' }], [{ author: 'A', text: '80 pont' }]).document, [b1, b2]);
  const out = revisionInfoOf(b1, ctx);
  assert.equal(out.revisionTextAmbiguous, true, 'the deletion candidate is ambiguous (two runs share its text)');
  assert.equal(out.text, b1.text, 'final: left unchanged because of the deletion ambiguity');
  assert.equal(out.insertionTextAmbiguous, false, 'the insertion itself is unambiguous');
  assert.equal(out.originalText, 'Price 80 pont and ', 'original: the UNAMBIGUOUS insertion is still removed, independent of the deletion\'s own ambiguity');
  assert.equal(out.markupText, 'Price 80 pont and {+NEWVAL+}', 'markup: the ambiguous deletion stays plain, the unambiguous insertion is marked -- the two axes resolve independently here too');
});

test('a block with no candidate change at all: all three views are byte-identical to the raw text', () => {
  const blocks = [block('Nothing changed here', [run('Nothing changed here', 0, 21)])];
  const ctx = trackChangesContextOf(tc([], []).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.originalText, blocks[0].text);
  assert.equal(out.text, blocks[0].text);
  assert.equal(out.markupText, blocks[0].text);
  assert.equal(out.revisionTextAmbiguous, false);
  assert.equal(out.insertionTextAmbiguous, false);
});

// MI A KESZ's own named scenario: a tracked FORMATTING-ONLY change (docx-driver.cjs's own
// pendingRevisionCount comment: "format-tracking counts too", a ParaPr/RPr review-report entry
// with no TextAdd/TextRem value at all). read_text's three views are TEXT views -- a paragraph
// whose only tracked change is formatting has no candidate TextAdd/TextRem match, so all three
// come back byte-identical to the raw text; `pendingRevisionCount` (the document-level summary,
// unchanged by this unit) is what still names that something IS pending.
test('a tracked FORMATTING-ONLY change (no text insert/delete) leaves all three TEXT views unchanged', () => {
  const blocks = [block('Bold now, text unchanged', [run('Bold now, text unchanged', 0, 24)])];
  // the review report counts the format entry (pendingRevisionCount), but textChanges (TextAdd/
  // TextRem) only ever carries the two text-bearing types -- a ParaPr/RPr entry contributes NOTHING
  // to either list, by construction (docx-driver.cjs never puts one there).
  const ctx = trackChangesContextOf(tc([], []).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.originalText, blocks[0].text);
  assert.equal(out.text, blocks[0].text);
  assert.equal(out.markupText, blocks[0].text);
  assert.equal(out.revisionTextAmbiguous, false);
  assert.equal(out.insertionTextAmbiguous, false);
});

// GH #468 v2 review (point 2, size): on the SERIALIZED block (textOf's own output, what
// DOCX_PROJECTIONS.read_text actually returns) `original`/`markup` are present ONLY when they
// differ from `text` -- a document with nothing pending must come back byte-identical to
// pre-GH-#468 read_text, not carrying two redundant copies of every block's text.
test('DOCX_PROJECTIONS.read_text: original/markup are omitted from the serialized block when they equal text (byte-identical to pre-GH-468 read_text)', () => {
  const blocks = [block('Nothing changed here', [run('Nothing changed here', 0, 21)])];
  const out = DOCX_PROJECTIONS.read_text({ document: tc([], []).document, blocks }).blocks[0];
  assert.equal(Object.hasOwn(out, 'original'), false, 'original would equal text -- omitted');
  assert.equal(Object.hasOwn(out, 'markup'), false, 'markup would equal text -- omitted');
  assert.equal(out.text, blocks[0].text);
});

test('DOCX_PROJECTIONS.read_text: original/markup ARE present on the serialized block once they diverge from text', () => {
  const blocks = [block('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)])];
  const out = DOCX_PROJECTIONS.read_text({ document: tc([{ author: 'A', text: 'INSERTED' }], []).document, blocks }).blocks[0];
  assert.equal(out.original, 'Keep  end');
  assert.equal(out.markup, 'Keep {+INSERTED+} end');
});

// GH #468 v3 (a maintainer's v2 LIVE finding, card comment #ref): a tracked deletion whose text the
// engine's own read ALREADY excludes from every block's raw text, before revisionInfoOf ever
// sees it, is invisible to the whole per-block match -- neither resolved nor flagged ambiguous.
// locatedRevisionsOf counts, independent of that per-block logic, how many TEXT-bearing pending
// entries (ctx.textAdd/ctx.textRem) are found in ANY block's raw text at all.
test('locatedRevisionsOf: every text-bearing entry found somewhere -- located equals pending', () => {
  const blocks = [block('Also NEWVAL here', [])];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'NEWVAL' }], []).document, blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 1, pending: 1 });
});

test('locatedRevisionsOf: the live bug shape -- a TextRem entry absent from every block\'s raw text is NOT located', () => {
  // the engine already excluded "DELETEME" from this block's own text (simulating GetText()
  // stripping tracked-deleted content before revisionInfoOf ever runs) -- no block anywhere
  // carries the word, so the document-wide count, not the per-block match, is what can see it.
  const blocks = [block('Keep  end', []), block('Also NEWVAL here', [])];
  const ctx = trackChangesContextOf(tc([{ author: 'A', text: 'NEWVAL' }], [{ author: 'A', text: 'DELETEME' }]).document, blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 1, pending: 2 });
});

test('locatedRevisionsOf: no text-bearing entries at all (e.g. a format-only pending change) -- { located: 0, pending: 0 }, never a false alarm', () => {
  const blocks = [block('Bold now, text unchanged', [])];
  const ctx = trackChangesContextOf(tc([], []).document, blocks);
  assert.deepEqual(locatedRevisionsOf(ctx, blocks), { located: 0, pending: 0 });
});

// ---- document-level trackChangesViewsOf (the parent's "dokumentum-szinten" requirement) ----

test('trackChangesViewsOf: null when trackChanges was never confirmed read -- not three identical, unverified strings', () => {
  assert.equal(trackChangesViewsOf(undefined, []), null);
  assert.equal(trackChangesViewsOf({}, []), null);
});

// GH #468 v2 review (point 1): "asked, could not confirm" (the driver's own 'UNOBSERVABLE:...'
// string, or any shape where pendingRevisionCount is not a confirmed integer) is the SAME
// cannot-safely-say outcome as never asked -- a views object cannot be safely built NOR safely
// skipped as "nothing pending" without a confirmed count.
test('trackChangesViewsOf: null when trackChanges was asked but could not be confirmed (non-integer pendingRevisionCount)', () => {
  assert.equal(trackChangesViewsOf({ trackChanges: { trackModeOn: true, pendingRevisionCount: 'UNOBSERVABLE:driver-error' } }, []), null);
  assert.equal(trackChangesViewsOf({ trackChanges: { trackModeOn: true } }, []), null, 'pendingRevisionCount missing entirely');
});

// GH #468 v2 review (point 2, size): the overwhelmingly common case -- nothing pending at all --
// must not join the whole document three times over. `{ identical: true }` names it explicitly.
test('trackChangesViewsOf: { identical: true } when pendingRevisionCount is confirmed zero -- no joining', () => {
  const views = trackChangesViewsOf({ trackChanges: { trackModeOn: false, pendingRevisionCount: 0 } }, [{ kind: 'paragraph', text: 'whatever' }]);
  assert.deepEqual(views, { identical: true });
});

// GH #468 v2 review (point 1, the most important one): incompleteBlocks names WHICH block and WHY
// the joined view cannot be trusted as a full resolution -- read straight from the flags textOf
// already carries, never re-derived here.
test('trackChangesViewsOf: incompleteBlocks names an ambiguous insertion and an ambiguous deletion by index and reason', () => {
  const doc = { trackChanges: { trackModeOn: false, pendingRevisionCount: 2 } };
  const projectedBlocks = [
    { kind: 'paragraph', text: 'Plain insertion-ambiguous one', insertionTextAmbiguous: true },
    { kind: 'paragraph', text: 'Plain deletion-ambiguous one', revisionTextAmbiguous: true },
    { kind: 'paragraph', text: 'Clean, no flags at all' },
  ];
  const views = trackChangesViewsOf(doc, projectedBlocks);
  assert.equal(views.complete, false);
  assert.deepEqual(views.incompleteBlocks, [
    { index: 0, reason: 'insertion-ambiguous' },
    { index: 1, reason: 'deletion-ambiguous' },
  ]);
});

// GH #468 v3: the `locateInfo` sentinel forces complete:false even when NO per-block flag or
// table/list is present at all -- exactly the live bug (a block that looks entirely clean to
// revisionInfoOf because the pending text was never even in its raw text to begin with).
test('trackChangesViewsOf: a located < pending sentinel forces complete:false, document-wide (index: null), even with zero per-block flags', () => {
  const doc = { trackChanges: { trackModeOn: false, pendingRevisionCount: 2 } };
  const projectedBlocks = [{ kind: 'paragraph', text: 'Perfectly clean block, no flags at all' }];
  const views = trackChangesViewsOf(doc, projectedBlocks, { located: 1, pending: 2 });
  assert.equal(views.complete, false);
  assert.deepEqual(views.incompleteBlocks, [{ index: null, reason: 'revisions-not-located', located: 1, pending: 2 }]);
});

test('trackChangesViewsOf: located === pending (or locateInfo omitted) -- no revisions-not-located entry', () => {
  const doc = { trackChanges: { trackModeOn: false, pendingRevisionCount: 1 } };
  const projectedBlocks = [{ kind: 'paragraph', text: 'Clean' }];
  assert.deepEqual(trackChangesViewsOf(doc, projectedBlocks, { located: 1, pending: 1 }).incompleteBlocks, []);
  assert.deepEqual(trackChangesViewsOf(doc, projectedBlocks).incompleteBlocks, [], 'no 3rd argument at all -- the old call shape stays valid');
});

test('trackChangesViewsOf: joins paragraph/heading blocks (using their own original/text/markup), and table/list blocks contribute their RAW text unchanged to all three views', () => {
  const doc = tc([{ author: 'A', text: 'NEWVAL' }], [{ author: 'A', text: 'OLDVAL' }]).document;
  const projectedBlocks = [
    { kind: 'paragraph', original: 'Keep OLDVAL end', text: 'Keep  NEWVAL end'.replace('  ', ' '), markup: 'Keep OLDVAL NEWVAL end' },
    { kind: 'table', rows: [['c1', 'c2'], ['c3', 'c4']] },
    { kind: 'list', ordered: false, items: ['item one', 'item two'] },
  ];
  const views = trackChangesViewsOf(doc, projectedBlocks);
  assert.ok(views);
  assert.match(views.original, /Keep OLDVAL end/);
  assert.match(views.original, /c1\tc2\nc3\tc4/, 'table cells joined tab/newline, unchanged -- no run data to resolve a change inside one');
  assert.match(views.original, /item one\nitem two/, 'list items joined by line, unchanged -- the same v1 boundary as table cells');
  // the table/list contribution is IDENTICAL across all three views (nothing in them was ever resolved)
  const tableAndListPart = s => s.split('\n\n').slice(1).join('\n\n');
  assert.equal(tableAndListPart(views.original), tableAndListPart(views.final));
  assert.equal(tableAndListPart(views.final), tableAndListPart(views.markup));
  // GH #468 v2 review (point 1): a table/list block carries no run breakdown -- it is ALWAYS
  // named incomplete here (this branch only runs when something IS pending, confirmed above).
  assert.equal(views.complete, false);
  assert.deepEqual(views.incompleteBlocks, [
    { index: 1, reason: 'table-not-revision-processed' },
    { index: 2, reason: 'list-not-revision-processed' },
  ]);
});

test('trackChangesViewsOf: GH #480 U2 A -- a table/list block carrying originalRows/markupRows (originalItems/markupItems) is NOT named incomplete, and original/markup use the reconstructed text, final stays the live join', () => {
  const doc = { trackChanges: { trackModeOn: false, pendingRevisionCount: 1 } };
  const projectedBlocks = [
    { kind: 'paragraph', text: 'Clean' },
    { kind: 'table', rows: [['base INS']], originalRows: [['base DEL']], markupRows: [['base {+INS+}{-DEL-}']] },
    { kind: 'list', ordered: false, items: ['base INS'], originalItems: ['base DEL'], markupItems: ['base {+INS+}{-DEL-}'] },
  ];
  const views = trackChangesViewsOf(doc, projectedBlocks);
  assert.ok(views);
  assert.match(views.original, /base DEL/);
  assert.match(views.final, /base INS/);
  assert.match(views.markup, /base \{\+INS\+\}\{-DEL-\}/);
  // the reconstructed table/list is no longer named incomplete -- `complete` reflects that
  assert.equal(views.complete, true);
  assert.deepEqual(views.incompleteBlocks, []);
});

test('trackChangesViewsOf: GH #480 U2 A -- a table/list block WITHOUT originalRows/originalItems (unreconciled -- the existing v1-boundary case) is unchanged: RAW text, named incomplete', () => {
  const doc = { trackChanges: { trackModeOn: false, pendingRevisionCount: 1 } };
  const projectedBlocks = [
    { kind: 'table', rows: [['c1']] },
    { kind: 'list', ordered: false, items: ['item one'] },
  ];
  const views = trackChangesViewsOf(doc, projectedBlocks);
  assert.deepEqual(views.incompleteBlocks, [
    { index: 0, reason: 'table-not-revision-processed' },
    { index: 1, reason: 'list-not-revision-processed' },
  ]);
  assert.equal(views.complete, false);
});

test('DOCX_PROJECTIONS.read_text wires views end to end, and it is null on a document that never requested trackChanges', () => {
  const blocks = [block('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)])];
  const withTc = { document: tc([], [{ author: 'A', text: 'DELETEME' }]).document, blocks };
  const r1 = DOCX_PROJECTIONS.read_text(withTc);
  assert.ok(r1.views);
  assert.equal(r1.views.final, 'Keep  end');
  assert.equal(r1.views.original, 'Keep DELETEME end');
  assert.equal(r1.views.markup, 'Keep {-DELETEME-} end', 'the unambiguous deletion is marked (v2 review point 3)');
  assert.equal(r1.views.complete, true, 'the only block had no ambiguity flag and was not a table/list');
  assert.deepEqual(r1.views.incompleteBlocks, []);

  const withoutTc = { document: {}, blocks };
  const r2 = DOCX_PROJECTIONS.read_text(withoutTc);
  assert.equal(r2.views, null);
  assert.equal(r2.trackChanges, null, 'the existing GH #418 null-convention, unchanged');
});

// GH #468 v3: the exact live bug, end to end -- a tracked deletion the engine's own read already
// excludes from its block's raw text (so revisionInfoOf finds no candidate there at all, flags
// nothing), alongside a normal, resolved insertion in a DIFFERENT block. Before v3 this silently
// returned complete:true; v3 must catch it via the document-wide located-vs-pending count.
test('DOCX_PROJECTIONS.read_text: a vanished tracked deletion (absent from every block\'s raw text) forces complete:false, not a silent complete:true', () => {
  const vanished = block('Keep  end', [run('Keep ', 0, 5), run(' end', 5, 9)]); // "DELETEME" never appears here at all
  const resolved = block('Also NEWVAL here', [run('Also ', 0, 5), run('NEWVAL', 5, 11), run(' here', 11, 16)]);
  const doc = tc([{ author: 'A', text: 'NEWVAL' }], [{ author: 'A', text: 'DELETEME' }]).document;
  const r = DOCX_PROJECTIONS.read_text({ document: doc, blocks: [vanished, resolved] });
  assert.equal(r.views.complete, false);
  assert.deepEqual(r.views.incompleteBlocks, [{ index: null, reason: 'revisions-not-located', located: 1, pending: 2 }]);
  // the resolved block elsewhere is untouched by this -- its own original/markup still work
  assert.equal(r.blocks[1].original, 'Also  here');
  assert.equal(r.blocks[1].markup, 'Also {+NEWVAL+} here');
  // and the "clean-looking" block really does carry none of the per-block flags -- confirming
  // this is NOT the insertion/deletion-ambiguous path, but the third, previously-silent case
  assert.equal(Object.hasOwn(r.blocks[0], 'insertionTextAmbiguous'), false);
  assert.equal(Object.hasOwn(r.blocks[0], 'revisionTextAmbiguous'), false);
});

test('DOCX_PROJECTIONS.read_text: views is { identical: true } end to end when pendingRevisionCount is confirmed zero', () => {
  const blocks = [block('Nothing pending here', [run('Nothing pending here', 0, 21)])];
  const r = DOCX_PROJECTIONS.read_text({ document: tc([], []).document, blocks });
  assert.deepEqual(r.views, { identical: true });
});
