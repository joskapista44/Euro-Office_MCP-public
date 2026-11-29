'use strict';

/**
 * GH #418 (P1) v1: read_text's own revision-aware text + `revisions`/`revisionTextAmbiguous`/
 * document-level `trackChanges` (src/server/read-tools.cjs: `trackChangesContextOf`,
 * `revisionInfoOf`, `trackChangesSummaryOf`, and the `DOCX_PROJECTIONS.read_text` mapper itself).
 * Offline only -- hand-built `inv.blocks`/`inv.document` shapes, exactly what inventory.cjs's own
 * `normalizeInventory` would produce from a real driver read (block.runs: [{text, start, end,
 * format}], document.trackChanges.textChanges: {TextAdd, TextRem}: [{author, text}]).
 *
 * The four named branches from the card's own spec, IN THIS ORDER:
 *   1. a run's text matches EXACTLY ONE TextRem Value, globally unique on BOTH axes -> excluded,
 *      recorded in revisions[] as {type:'delete', ...}
 *   2. two runs (anywhere in the document) share the SAME text that also matches a TextRem Value
 *      -> ambiguous, text unchanged, revisionTextAmbiguous:true
 *   3. two TextRem entries share the SAME Value -> ambiguous, same as above, even if only one run
 *      happens to carry that text
 *   4. a deletion spanning more than one run, so NO single run equals the full TextRem Value ->
 *      ambiguous (detected via the raw-text substring safety net, never a multi-run concatenation
 *      guess)
 * Plus the POSITIVE CONTROL (a block with no candidate deletion at all stays byte-identical) and
 * insert attribution (never excludes, never sets the ambiguous flag).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { trackChangesContextOf, revisionInfoOf, trackChangesSummaryOf, DOCX_PROJECTIONS } = require('../../src/server/read-tools.cjs');

const run = (text, start, end) => ({ text, start, end, format: {} });
const block = (text, runs, engineInternalId = null) => ({ kind: 'paragraph', text, runs, engineInternalId, locator: { fingerprint: 'x' } });
const tc = (TextAdd, TextRem) => ({ document: { trackChanges: { trackModeOn: false, pendingRevisionCount: TextAdd.length + TextRem.length, textChanges: { TextAdd, TextRem } } } });

test('1. an unambiguous single-run deletion is excluded from text and recorded in revisions[]', () => {
  const blocks = [block('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)])];
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'DELETEME' }]).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.text, 'Keep  end');
  assert.deepEqual(out.revisions, [{ type: 'delete', author: 'ReviewerA', text: 'DELETEME' }]);
  assert.equal(out.revisionTextAmbiguous, false);
});

test('2. two runs sharing the same text (same block or a different one) make the match ambiguous', () => {
  const b1 = block('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)]);
  const b2 = block('Other DELETEME too', [run('Other ', 0, 6), run('DELETEME', 6, 14), run(' too', 14, 18)]);
  const blocks = [b1, b2];
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'DELETEME' }]).document, blocks);
  const out = revisionInfoOf(b1, ctx);
  assert.equal(out.text, b1.text, 'unchanged -- never half-corrected');
  assert.equal(out.revisionTextAmbiguous, true);
  assert.deepEqual(out.revisions, []);
});

test('3. two TextRem entries sharing the same Value make the match ambiguous, even with one matching run', () => {
  const blocks = [block('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)])];
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'DELETEME' }, { author: 'ReviewerB', text: 'DELETEME' }]).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.text, blocks[0].text);
  assert.equal(out.revisionTextAmbiguous, true);
  assert.deepEqual(out.revisions, []);
});

test('4. a deletion spanning more than one run (no single run equals the full Value) is caught by the raw-text safety net', () => {
  // the TextRem Value is "DELETE ME" but the live engine split it into two adjacent runs --
  // no SINGLE run equals the Value, yet it is still visible, verbatim, in the raw paragraph text.
  const blocks = [block('Keep DELETE ME end', [run('Keep ', 0, 5), run('DELETE ', 5, 12), run('ME', 12, 14), run(' end', 14, 18)])];
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'DELETE ME' }]).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.text, blocks[0].text, 'unchanged -- the span was never cleanly resolved');
  assert.equal(out.revisionTextAmbiguous, true);
  assert.deepEqual(out.revisions, []);
});

test('POSITIVE CONTROL: a block with no candidate deletion at all is untouched, not flagged', () => {
  const blocks = [block('Nothing tracked here', [run('Nothing tracked here', 0, 21)])];
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'DELETEME' }]).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.text, blocks[0].text);
  assert.equal(out.revisionTextAmbiguous, false);
  assert.deepEqual(out.revisions, []);
});

test('insert attribution: an unambiguous tracked-inserted run is listed in revisions[] but NEVER excluded or flagged', () => {
  const blocks = [block('Base INSERTED text', [run('Base ', 0, 5), run('INSERTED', 5, 13), run(' text', 13, 18)])];
  const ctx = trackChangesContextOf(tc([{ author: 'ReviewerA', text: 'INSERTED' }], []).document, blocks);
  const out = revisionInfoOf(blocks[0], ctx);
  assert.equal(out.text, blocks[0].text, 'insertions are current content -- never excluded');
  assert.deepEqual(out.revisions, [{ type: 'insert', author: 'ReviewerA', text: 'INSERTED' }]);
  assert.equal(out.revisionTextAmbiguous, false);
});

test('an ambiguous insert is simply omitted from revisions[], never guessed, and never sets the ambiguous flag', () => {
  const b1 = block('Base INSERTED text', [run('Base ', 0, 5), run('INSERTED', 5, 13), run(' text', 13, 18)]);
  const b2 = block('Other INSERTED too', [run('Other ', 0, 6), run('INSERTED', 6, 14), run(' too', 14, 18)]);
  const blocks = [b1, b2];
  const ctx = trackChangesContextOf(tc([{ author: 'ReviewerA', text: 'INSERTED' }], []).document, blocks);
  const out = revisionInfoOf(b1, ctx);
  assert.equal(out.text, b1.text);
  assert.deepEqual(out.revisions, []);
  assert.equal(out.revisionTextAmbiguous, false, 'ambiguity in attribution is not ambiguity about the TEXT');
});

test('a paragraph not "covered" by runs (b.runs is null) treats any candidate deletion as ambiguous, never silently clean', () => {
  const b = { kind: 'paragraph', text: 'Keep DELETEME end', runs: null, locator: { fingerprint: 'x' } };
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'DELETEME' }]).document, [b]);
  const out = revisionInfoOf(b, ctx);
  assert.equal(out.text, b.text);
  assert.equal(out.revisionTextAmbiguous, true);
});

test('trackChangesContextOf: a null/missing document.trackChanges yields empty TextAdd/TextRem, never a throw', () => {
  const blocks = [block('plain', [run('plain', 0, 5)])];
  assert.doesNotThrow(() => trackChangesContextOf(undefined, blocks));
  assert.doesNotThrow(() => trackChangesContextOf({ trackChanges: 'UNOBSERVABLE:x' }, blocks));
  const ctx = trackChangesContextOf(undefined, blocks);
  assert.deepEqual(ctx.textAdd, []);
  assert.deepEqual(ctx.textRem, []);
});

test('trackChangesSummaryOf: three states -- never requested (null), confirmed shape, and an unobservable shape', () => {
  assert.equal(trackChangesSummaryOf(undefined), null);
  assert.equal(trackChangesSummaryOf({}), null);
  assert.deepEqual(trackChangesSummaryOf({ trackChanges: { trackModeOn: true, pendingRevisionCount: 2, textChanges: {} } }), { trackModeOn: true, pendingRevisionCount: 2 });
  assert.deepEqual(trackChangesSummaryOf({ trackChanges: 'UNOBSERVABLE:x' }), { trackModeOn: null, pendingRevisionCount: null });
});

// ---- end-to-end: the actual DOCX_PROJECTIONS.read_text mapper, as createReadTool would call it ----
test('DOCX_PROJECTIONS.read_text: wires trackChanges into the top-level result and revisions/ambiguity into the right block only', () => {
  const clean = block('Nothing tracked', [run('Nothing tracked', 0, 15)]);
  const withDel = block('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)]);
  const inv = {
    blocks: [clean, withDel],
    document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'ReviewerA', text: 'DELETEME' }] } } },
  };
  const out = DOCX_PROJECTIONS.read_text(inv);
  assert.deepEqual(out.trackChanges, { trackModeOn: false, pendingRevisionCount: 1 });
  assert.equal(out.blocks[0].text, 'Nothing tracked');
  assert.equal('revisions' in out.blocks[0], false, 'an unaffected block carries no revisions key at all');
  assert.equal('revisionTextAmbiguous' in out.blocks[0], false);
  assert.equal(out.blocks[1].text, 'Keep  end');
  assert.deepEqual(out.blocks[1].revisions, [{ type: 'delete', author: 'ReviewerA', text: 'DELETEME' }]);
});

test('DOCX_PROJECTIONS.read_text: table blocks are untouched by the revision machinery (textOf\'s own table branch)', () => {
  const tableBlock = { kind: 'table', rows: [[{ text: 'a' }, { text: 'b' }]], locator: { fingerprint: 'x' } };
  const inv = { blocks: [tableBlock], document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } } } };
  const out = DOCX_PROJECTIONS.read_text(inv);
  assert.deepEqual(out.blocks[0].rows, [['a', 'b']]);
});

test('DOCX_PROJECTIONS.read_text: a document that never requested trackChanges reports trackChanges:null, not a guessed clean state', () => {
  const inv = { blocks: [block('x', [run('x', 0, 1)])], document: {} };
  const out = DOCX_PROJECTIONS.read_text(inv);
  assert.equal(out.trackChanges, null);
});

// GH #418 v2 (a maintainer's review, point 2 -- a real crash): a 'list' block has no own `.text` (its
// items do) -- revisionInfoOf used to be called on it unconditionally and threw on
// `rawText.indexOf(...)` for `undefined`. v1 boundary: list items are NOT revision-processed.
test('DOCX_PROJECTIONS.read_text: a list block with a tracked deletion elsewhere in the document does not throw, and its items are untouched', () => {
  const listBlock = { kind: 'list', ordered: false, items: [{ text: 'x DELETEME' }, { text: 'plain item' }], locator: { fingerprint: 'x' } };
  const inv = { blocks: [listBlock], document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'ReviewerA', text: 'DELETEME' }] } } } };
  assert.doesNotThrow(() => DOCX_PROJECTIONS.read_text(inv));
  const out = DOCX_PROJECTIONS.read_text(inv);
  assert.deepEqual(out.blocks[0].items, ['x DELETEME', 'plain item'], 'list items pass through verbatim -- v1 does not revision-process them');
  assert.equal('revisions' in out.blocks[0], false);
  assert.equal('revisionTextAmbiguous' in out.blocks[0], false);
});

test('revisionInfoOf called directly on a list-shaped block throws -- confirms textOf\'s own kind-check is what prevents this, not revisionInfoOf itself', () => {
  const listBlock = { kind: 'list', items: [{ text: 'x DELETEME' }] };
  const ctx = trackChangesContextOf({ trackChanges: { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'ReviewerA', text: 'DELETEME' }] } } }, []);
  assert.throws(() => revisionInfoOf(listBlock, ctx), /Cannot read propert/);
});

// ---- GH #418 fix (a LIVE finding off GH #479 U6): a
// TextRem/TextAdd entry carrying its own `reviewedElement`, matched against the block's own
// `engineInternalId` (the SAME equality inventory.cjs's own `reduceByOwnPendingDeletions` /
// `locateChangeBlockByReviewedElement` already use), binds the entry to the ONE paragraph it
// actually belongs to -- an entry naming a DIFFERENT paragraph is never even a candidate for
// this block anymore, closing the cross-paragraph text collision test #2/#3 above only proved
// SAFE for (both sides stay unprocessed), not CORRECT (the owning paragraph's OWN deletion still
// does not resolve either). Binding also lets a deletion split across multiple runs within its
// OWN paragraph resolve (test #4 above's "ambiguous" outcome, now upgraded to "excluded" once
// identity removes the cross-paragraph risk that made unbounded multi-run matching unsafe).
// Every test below that supplies NO `engineInternalId`/`reviewedElement` is a BYTE-IDENTICAL
// repeat of the pre-fix behaviour -- the existing 15 tests above already prove that path
// untouched; these are additive.

test('5. bound mode: a deletion split across multiple runs in its OWN paragraph is now excluded, AND a different paragraph with the identical full text is left untouched', () => {
  const A = block('keep X Y end', [run('keep ', 0, 5), run('X', 5, 6), run(' ', 6, 7), run('Y', 7, 8), run(' end', 8, 12)], 'para-A');
  const B = block('X Y', [run('X Y', 0, 3)], 'para-B');
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'X Y', reviewedElement: 'para-A' }]).document, [A, B]);
  const outA = revisionInfoOf(A, ctx);
  assert.equal(outA.text, 'keep  end', 'A resolves its OWN multi-run deletion once bound');
  assert.deepEqual(outA.revisions, [{ type: 'delete', author: 'ReviewerA', text: 'X Y' }]);
  assert.equal(outA.revisionTextAmbiguous, false);
  const outB = revisionInfoOf(B, ctx);
  assert.equal(outB.text, 'X Y', 'B is untouched -- the deletion names para-A, never B, regardless of the shared text value');
  assert.deepEqual(outB.revisions, []);
});

test('6. RED CONTROL -- the SAME shape as #5, but with NO reviewedElement/engineInternalId anywhere, reproduces the PRE-FIX bug byte-for-byte: B loses its valid text, A does not resolve its own', () => {
  const A = block('keep X Y end', [run('keep ', 0, 5), run('X', 5, 6), run(' ', 6, 7), run('Y', 7, 8), run(' end', 8, 12)]);
  const B = block('X Y', [run('X Y', 0, 3)]);
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'X Y' }]).document, [A, B]);
  const outA = revisionInfoOf(A, ctx);
  assert.equal(outA.text, A.text, 'unbound: A cannot resolve its own split deletion either -- the OLD, documented limit stays');
  assert.equal(outA.revisionTextAmbiguous, true);
  const outB = revisionInfoOf(B, ctx);
  assert.equal(outB.text, '', 'this is the LIVE finding itself, reproduced offline, with the fix NOT engaged (no identity info supplied)');
  assert.deepEqual(outB.revisions, [{ type: 'delete', author: 'ReviewerA', text: 'X Y' }]);
});

test('7. REVIEW TIGHTENING -- an entry whose reviewedElement is confirmed but matches NO block in this read (an orphan reference) falls back to the pre-fix, document-wide text match, exactly as if reviewedElement had never been supplied -- it does not become permanently invisible', () => {
  const A = block('keep X Y end', [run('keep ', 0, 5), run('X', 5, 6), run(' ', 6, 7), run('Y', 7, 8), run(' end', 8, 12)], 'para-A');
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'X Y', reviewedElement: 'para-ORPHAN' }]).document, [A]);
  const out = revisionInfoOf(A, ctx);
  assert.equal(out.text, A.text, 'the fallback still cannot resolve a multi-run span by text alone -- the OLD, documented limit (test #4)');
  assert.equal(out.revisionTextAmbiguous, true, 'unlike a KNOWN-elsewhere owner (test #5\'s B), an ORPHAN reference is treated as unidentifiable, same as no reviewedElement at all');
  assert.deepEqual(out.revisions, []);
});

test('8. RED CONTROL -- more than one matching run-span inside the SAME bound paragraph stays ambiguous, never guessed', () => {
  // "X Y" occurs twice as a contiguous span within A's own runs: [0..1] and [3..4]
  const A = block('X Y mid X Y', [run('X', 0, 1), run(' Y', 1, 3), run(' mid ', 3, 8), run('X', 8, 9), run(' Y', 9, 11)], 'para-A');
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'X Y', reviewedElement: 'para-A' }]).document, [A]);
  const out = revisionInfoOf(A, ctx);
  assert.equal(out.text, A.text, 'two equally-valid spans -- never pick one by guessing');
  assert.equal(out.revisionTextAmbiguous, true);
  assert.deepEqual(out.revisions, []);
});

test('9. insertions bind the SAME way: a tracked insert split across runs resolves in its OWN paragraph, and does not bleed into an unrelated paragraph with the same text', () => {
  const A = block('base NEW text', [run('base ', 0, 5), run('NEW', 5, 8), run(' text', 8, 13)], 'para-A');
  const B = block('NEW', [run('NEW', 0, 3)], 'para-B');
  const ctx = trackChangesContextOf(tc([{ author: 'ReviewerA', text: 'NEW', reviewedElement: 'para-A' }], []).document, [A, B]);
  const outA = revisionInfoOf(A, ctx);
  assert.equal(outA.text, A.text, 'insertions are current content -- never excluded, bound or not');
  assert.deepEqual(outA.revisions, [{ type: 'insert', author: 'ReviewerA', text: 'NEW' }]);
  assert.equal(outA.insertionTextAmbiguous, false);
  const outB = revisionInfoOf(B, ctx);
  assert.equal(outB.text, B.text);
  assert.deepEqual(outB.revisions, [], 'B carries NO insert attribution -- the entry names para-A, never B');
  assert.equal(outB.insertionTextAmbiguous, false);
});

test('10. mixed input (one entry bound, a different entry on the SAME block not) -- each entry resolves on its own terms, independently', () => {
  const A = block('keep X end, also Z', [run('keep ', 0, 5), run('X', 5, 6), run(' end, also ', 6, 17), run('Z', 17, 18)], 'para-A');
  const elsewhereZ = block('Z', [run('Z', 0, 1)], 'para-elsewhere');
  const ctx = trackChangesContextOf(tc([], [
    { author: 'ReviewerA', text: 'X', reviewedElement: 'para-A' },
    { author: 'ReviewerB', text: 'Z' },
  ]).document, [A, elsewhereZ]);
  const outA = revisionInfoOf(A, ctx);
  // 'X' resolves (bound, unique run match in A). 'Z' is unbound, document-wide text match: 'Z'
  // is unique in remValueCount, but runTextCount('Z') is 2 (A's own run + elsewhereZ's own run)
  // -- ambiguous under the OLD rule, so 'Z' stays unresolved and the WHOLE block falls to the
  // ambiguous branch, same as test #2 above.
  assert.equal(outA.text, A.text, 'the unbound Z candidate makes the whole block ambiguous -- the SAME pre-existing rule, untouched');
  assert.equal(outA.revisionTextAmbiguous, true);
});

// ---- GH #418 fix, REVIEW TIGHTENING (a maintainer's own review): ownership is resolved DOCUMENT-WIDE
// (trackChangesContextOf's own `engineIdCount`), never just against the CURRENT block's own id.
// The gap this closes: B's own id is UNRESOLVED (e.g. a text-match attachMode twin, exactly the
// shape GH #479 U6's own LIVE finding showed) -- the pre-tightening code treated B's own
// unresolved id as "fall back to document-wide text match for every candidate", which could
// still let B claim an entry whose TRUE owner (A) is confirmed and known. Now: once an entry's
// owner is confirmed AND uniquely resolved to SOME block (A), NO OTHER block -- bound or not --
// is even a candidate for it.

test('11. the LIVE finding\'s own gap: B has NO engineInternalId at all (unresolved, e.g. a text-match twin) -- it must still be protected from a KNOWN-elsewhere entry, not just from a bound-elsewhere one', () => {
  const A = block('keep X Y end', [run('keep ', 0, 5), run('X', 5, 6), run(' ', 6, 7), run('Y', 7, 8), run(' end', 8, 12)], 'para-A');
  const B = block('X Y', [run('X Y', 0, 3)], null); // B's own id is UNRESOLVED, not merely absent from the doc
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'X Y', reviewedElement: 'para-A' }]).document, [A, B]);
  const outA = revisionInfoOf(A, ctx);
  assert.equal(outA.text, 'keep  end', 'A still resolves its own, now-uniquely-owned deletion');
  const outB = revisionInfoOf(B, ctx);
  assert.equal(outB.text, 'X Y', 'B is untouched -- the entry\'s owner (A) is confirmed and known, so B is never even a candidate, even though B\'s OWN id could not be resolved');
  assert.deepEqual(outB.revisions, []);
});

test('12. RED CONTROL for #11 -- the SAME shape, but the entry\'s reviewedElement matches TWO blocks (an engine anomaly) -- ownership is not confirmable, so it falls back to the pre-fix text match on BOTH (reproducing the old bug on the one whose text happens to collide)', () => {
  const A = block('keep X Y end', [run('keep ', 0, 5), run('X', 5, 6), run(' ', 6, 7), run('Y', 7, 8), run(' end', 8, 12)], 'para-A');
  const A2 = block('also X Y here', [run('also X Y here', 0, 13)], 'para-A'); // SAME id as A -- anomaly
  const B = block('X Y', [run('X Y', 0, 3)], null);
  const ctx = trackChangesContextOf(tc([], [{ author: 'ReviewerA', text: 'X Y', reviewedElement: 'para-A' }]).document, [A, A2, B]);
  const outA = revisionInfoOf(A, ctx);
  assert.equal(outA.text, A.text, 'A cannot resolve its own deletion either once ownership is unconfirmable (2 blocks share the id)');
  const outB = revisionInfoOf(B, ctx);
  assert.equal(outB.text, '', 'unconfirmable ownership falls back to the pre-fix text match, with the pre-fix bug intact for this entry');
});
