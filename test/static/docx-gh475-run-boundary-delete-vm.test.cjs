'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { commandBody } = require('../../src/adapters/docx/families/track-delete.cjs');

/**
 * GH #475 run-boundary padding (a DEFENSIVE widening, not a confirmed prod defect -- see the
 * regression-record probe's own header comment for why) -- a VM proof that `commandBody`'s own
 * padded range search (a) finds the correct range when the target word sits across a run
 * boundary and the budget covers it, (b) refuses NAMED, never deleting a wrong range, when the
 * budget does not, and (c) the SIMPLE, single-run case (already prod-proven, GH #475 U1) still
 * works at pad 0, unchanged.
 *
 * Mirrors the `docx-driver-rewrite-named-reason-vm.test.cjs` precedent (GH #359, text.cjs's own
 * run-boundary fix): this does not claim the live engine ACTUALLY exhibits this shape on this
 * family's own write path (that would need a LIVE measurement, and a maintainer's own re-measurement
 * did not reproduce it through the product path) -- it proves `commandBody`'s JS reacts
 * correctly to a fake engine BUILT to exhibit the SAME shape GH #359 measured elsewhere (a range
 * of the word's natural length reads back WRONG; only a range widened by the paragraph's own run
 * count minus one can ever read back correct), so the widening is provably never a regression
 * even on a document where it was never needed.
 *
 * `correctPad` says how many EXTRA characters of end-offset the fake paragraph's run-boundary
 * needs before `GetRange(...).GetText()` reads back the real target word; any other width reads
 * back a deliberately WRONG string, so `commandBody`'s own GetText-equality guard is the ONLY
 * thing that can ever pick the right one -- never an assumption from the offset alone.
 */
function makeTargetParagraph(text, word, { correctPad = 0, runCount = 1, deleteFails = false } = {}) {
  const state = { text, deletedRange: null };
  const para = {
    GetClassType: () => 'paragraph',
    GetText: () => state.text,
    // Re-purposed here as the PARAGRAPH's OWN run walk (commandBody's `elementsOf(match)`) --
    // the SAME two methods the outer document-level walk also uses, at a different scope.
    GetElementsCount: () => runCount,
    GetElement: () => ({ GetClassType: () => 'run' }),
    GetRange: (start, end) => ({
      GetText: () => (end - start === word.length + correctPad ? word : 'WRONG'),
      Delete: () => {
        if (deleteFails) return false;
        state.deletedRange = { start, end };
        // Removes exactly the word's own characters -- the padded end position is the engine's
        // own run-boundary artifact, not a real character (the SAME shape GH #359's header
        // comment describes: "a run boundary... ALSO claims one GetRange position that GetText
        // does not count").
        state.text = state.text.slice(0, start) + state.text.slice(start + word.length);
        return true;
      },
    }),
  };
  return { para, state };
}

function runCommandBody(targetText, deleteText, paragraph) {
  const sandbox = {
    Api: {
      GetDocument: () => ({
        GetElementsCount: () => 1,
        GetElement: () => paragraph,
        IsTrackRevisions: () => false,
        SetTrackRevisions: () => {},
      }),
    },
    window: {},
  };
  vm.createContext(sandbox);
  return vm.runInContext(`(function(){ ${commandBody(targetText, deleteText)} })()`, sandbox);
}

test('GREEN: the SIMPLE, single-run case (already prod-proven, GH #475 U1) still deletes at pad 0, unchanged', () => {
  const { para, state } = makeTargetParagraph('Hello world', 'world', { correctPad: 0, runCount: 1 });
  const r = runCommandBody('Hello world', 'world', para);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(state.text, 'Hello ');
  assert.equal(state.deletedRange.start, 6);
  assert.equal(state.deletedRange.end, 11);
});

test('GREEN (the regression\'s own shape): a word across a run boundary is found and deleted ONLY at the padded offset, never at the naive one', () => {
  // 2 runs -> maxPad = 1. The fake's "true" match needs exactly 1 extra end-offset character --
  // the SAME shape a word in its own (e.g. bolded) run produced on prod.
  const { para, state } = makeTargetParagraph('keep control end', 'control', { correctPad: 1, runCount: 2 });
  const r = runCommandBody('keep control end', 'control', para);
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(state.text, 'keep  end');
  // the ACCEPTED range is the padded one (end = start + word.length + 1), never the naive one
  assert.equal(state.deletedRange.start, 5);
  assert.equal(state.deletedRange.end, 13);
});

test('RED CONTROL: the run-boundary artifact exceeds the paragraph\'s own run-count budget -- refuses NAMED, deletes NOTHING, never guesses', () => {
  // Only 2 runs -> maxPad = 1, but the fake's "true" match needs pad 3 -- out of budget on
  // every try. The OLD, unpadded code would have silently accepted a WRONG 7-character range
  // here (this file's whole point: that silent acceptance is exactly what this fix forbids).
  const { para, state } = makeTargetParagraph('keep control end', 'control', { correctPad: 3, runCount: 2 });
  const r = runCommandBody('keep control end', 'control', para);
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.reason, 'delete-text-tracked-range-mismatch');
  assert.equal(r.stage, 'RANGE');
  assert.equal(r.runCount, 2);
  assert.equal(state.text, 'keep control end', 'no write happened -- the document is untouched');
  assert.equal(state.deletedRange, null, 'Delete() was never called on any wrong range');
});

test('the refusal above never touches the document\'s global track-changes toggle -- range resolution fails BEFORE SetTrackRevisions(true) is ever reached', () => {
  const body = commandBody('keep control end', 'control');
  assert.ok(body.indexOf('delete-text-tracked-range-mismatch') < body.indexOf('SetTrackRevisions(true'));
});
