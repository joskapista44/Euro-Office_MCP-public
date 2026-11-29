'use strict';

/**
 * GH #442 U3 offline: shape-overflow-from-render.cjs -- pure geometry/text-match
 * logic against hand-built page/word fixtures (the SAME shape pdf-word-bbox.cjs's own parser
 * produces), modeled on the measured LIVE shape (a maintainer, installed 1.2.0-baf7c227d28b + the
 * follow-up acceptance round): a fitting box's text stays inside; an overflowing box's later
 * words render past the box's own bottom edge.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { EMU_PER_POINT, tokenize, findRuns, findAcrossPages, findBestRun, rectOf, wordsBelowBox, isContiguousSubsequence, confirmedAndAmbiguous, overflowFromRender, X_BAND_TOLERANCE_PT } = require('../../src/server/shape-overflow-from-render.cjs');

const PT = EMU_PER_POINT;
/** a word at [x, x+w] x [y, y+h], in points -- the SAME field names pdf-word-bbox.cjs's parser gives. */
const W = (text, x, y, w = 10, h = 11) => ({ text, xMin: x, yMin: y, xMax: x + w, yMax: y + h });
/** `line('a b c', x, y)` -- one word per space-split token, laid out left to right, each 20pt wide, same row. */
const line = (text, x, y) => tokenize(text).map((t, i) => W(t, x + i * 20, y, 18));

test('tokenize: splits on whitespace, drops empties, trims', () => {
  assert.deepEqual(tokenize('  Hello   overflow test  '), ['Hello', 'overflow', 'test']);
  assert.deepEqual(tokenize(''), []);
  assert.deepEqual(tokenize(null), []);
});

test('findRuns: a contiguous match, case-sensitive, no match across a gap', () => {
  const words = [W('a', 0, 0), W('b', 20, 0), W('c', 40, 0), W('a', 60, 0), W('b', 80, 0)];
  assert.equal(findRuns(words, ['a', 'b']).length, 2);
  assert.equal(findRuns(words, ['a', 'c']).length, 0, 'a and c are not adjacent -- no run');
  assert.equal(findRuns(words, ['A', 'b']).length, 0, 'case-sensitive');
});

test('rectOf: the bounding box of a set of words', () => {
  const r = rectOf([W('a', 10, 5, 10, 10), W('b', 30, 2, 10, 20)]);
  assert.deepEqual(r, { left: 10, top: 2, right: 40, bottom: 22 });
});

// ---- wordsBelowBox / isContiguousSubsequence / confirmedAndAmbiguous -- the new discriminators --

test('wordsBelowBox: only words AT/PAST the bottom edge AND within the horizontal span (+- tolerance) qualify', () => {
  const words = [W('inside', 100, 50), W('below-in-band', 110, 200), W('below-out-of-band', 500, 200), W('above-in-band', 110, 10)];
  const out = wordsBelowBox(words, { left: 100, right: 200, bottom: 100, tolerance: 10 });
  assert.deepEqual(out.map(w => w.text), ['below-in-band']);
});

test('isContiguousSubsequence: a plain substring-of-sequence search over plain strings', () => {
  assert.equal(isContiguousSubsequence(['b', 'c'], ['a', 'b', 'c', 'd']), true);
  assert.equal(isContiguousSubsequence(['c', 'b'], ['a', 'b', 'c', 'd']), false, 'order matters');
  assert.equal(isContiguousSubsequence([], ['a', 'b']), false, 'an empty needle never matches');
});

test('confirmedAndAmbiguous: a clean 2+-word run against the box\'s own text is CONFIRMED; an isolated word that cannot extend is AMBIGUOUS, never asserted', () => {
  const belowBand = [W('two', 0, 0), W('three', 20, 0), W('XTRA', 40, 0)];
  const boxTextSeq = ['one', 'two', 'three', 'four'];
  const { confirmed, ambiguous } = confirmedAndAmbiguous(belowBand, boxTextSeq);
  assert.deepEqual(confirmed.map(w => w.text), ['two', 'three']);
  assert.deepEqual(ambiguous.map(w => w.text), ['XTRA']);
});

test('confirmedAndAmbiguous: a single word with NO 2+-word extension is entirely ambiguous, even if the word itself is one of the box\'s own', () => {
  const belowBand = [W('two', 0, 0)];
  const boxTextSeq = ['one', 'two', 'three'];
  const { confirmed, ambiguous } = confirmedAndAmbiguous(belowBand, boxTextSeq);
  assert.equal(confirmed.length, 0);
  assert.equal(ambiguous.length, 1);
});

// ---- overflowFromRender: the case shapes the card itself names -------------------------------

const FIT_BOX = { paragraphs: ['fit line one', 'fit line two'], cxEmu: 300 * PT, cyEmu: 60 * PT };

test('a box whose every paragraph renders INSIDE its own footprint: observable, overflows false, nothing ambiguous', () => {
  const pages = [{ width: 612, height: 792, words: [...line('fit line one', 100, 100), ...line('fit line two', 100, 120)] }];
  const r = overflowFromRender(pages, FIT_BOX);
  assert.equal(r.observable, true);
  assert.equal(r.overflows, false);
  assert.deepEqual(r.hiddenWords, []);
  assert.equal(r.ambiguousWords, 0);
  assert.equal(r.page, 1);
});

const OVERFLOW_BOX = { paragraphs: ['overflow line one', 'overflow line two', 'overflow line three'], cxEmu: 300 * PT, cyEmu: 20 * PT };

test('a box whose LATER paragraphs render BELOW the box footprint (cyEmu is small), with NO interleaving: observable, overflows true, every below-band word confirmed (one clean contiguous run)', () => {
  // box footprint: top 100, bottom = 100 + 20pt = 120 -- the first row (anchor) sits AT top 100 (inside), the
  // second/third rows at 120/140 are AT/PAST the bottom edge -> below the box, exactly the measured LIVE shape.
  const pages = [{ width: 612, height: 792, words: [...line('overflow line one', 100, 100), ...line('overflow line two', 100, 120), ...line('overflow line three', 100, 140)] }];
  const r = overflowFromRender(pages, OVERFLOW_BOX);
  assert.equal(r.observable, true);
  assert.equal(r.overflows, true);
  assert.deepEqual(r.hiddenWords, ['overflow', 'line', 'two', 'overflow', 'line', 'three']);
  assert.equal(r.ambiguousWords, 0);
  assert.equal(r.page, 1);
});

test('the SAME overflowing box on page 2 -- page is reported 1-indexed as 2, not 0-indexed', () => {
  const pages = [{ width: 612, height: 792, words: [] }, { width: 612, height: 792, words: [...line('overflow line one', 100, 100), ...line('overflow line two', 100, 120)] }];
  const r = overflowFromRender(pages, { paragraphs: ['overflow line one', 'overflow line two'], cxEmu: 300 * PT, cyEmu: 10 * PT });
  assert.equal(r.page, 2);
});

test('a box whose first paragraph is NOT found anywhere on the render: observable false, named', () => {
  const pages = [{ width: 612, height: 792, words: line('something else entirely', 100, 100) }];
  const r = overflowFromRender(pages, FIT_BOX);
  assert.equal(r.observable, false);
  assert.equal(r.reason, 'first-paragraph-not-found-on-render');
});

test('a box whose first paragraph appears TWICE (ambiguous anchor): observable false, named, with the match count', () => {
  const pages = [{ width: 612, height: 792, words: [...line('fit line one', 100, 100), ...line('fit line one', 300, 300)] }];
  const r = overflowFromRender(pages, FIT_BOX);
  assert.equal(r.observable, false);
  assert.equal(r.reason, 'first-paragraph-ambiguous-on-render');
  assert.equal(r.matches, 2);
});

test('an empty LATER paragraph contributes no tokens to the box\'s own text sequence -- harmless, never blocks the box', () => {
  const pages = [{ width: 612, height: 792, words: [...line('fit line one', 100, 100), ...line('fit line two', 100, 120)] }];
  const r = overflowFromRender(pages, { paragraphs: ['fit line one', '', 'fit line two'], cxEmu: 300 * PT, cyEmu: 60 * PT });
  assert.equal(r.observable, true);
  assert.equal(r.overflows, false);
});

test('box-shape refusals: no paragraphs, no extent, first paragraph itself empty', () => {
  assert.equal(overflowFromRender([], { paragraphs: [] }).reason, 'box-has-no-paragraphs');
  assert.equal(overflowFromRender([], null).reason, 'box-has-no-paragraphs');
  assert.equal(overflowFromRender([], { paragraphs: ['x'] }).reason, 'box-extent-not-stored');
  assert.equal(overflowFromRender([], { paragraphs: [''], cxEmu: 1, cyEmu: 1 }).reason, 'first-paragraph-empty');
  assert.equal(overflowFromRender(null, { paragraphs: ['x'], cxEmu: 1, cyEmu: 1 }).reason, 'render-pages-unavailable');
});

test('the result names its own scope limits unconditionally, so a caller never mistakes silence for "measured and clean"', () => {
  const pages = [{ width: 612, height: 792, words: line('fit line one', 100, 100).concat(line('fit line two', 100, 120)) }];
  const r = overflowFromRender(pages, FIT_BOX);
  assert.equal(r.horzOverflowNotMeasured, true);
  assert.equal(r.pageContinuationNotMeasured, true);
});

// ---- RED mutants: each must fail the suite above (the gate can go red) -----------------------

function runSuiteAgainst(impl) {
  const cases = [
    () => impl([{ width: 612, height: 792, words: [...line('fit line one', 100, 100), ...line('fit line two', 100, 120)] }], FIT_BOX).overflows === false,
    () => impl([{ width: 612, height: 792, words: [...line('overflow line one', 100, 100), ...line('overflow line two', 100, 120), ...line('overflow line three', 100, 140)] }], OVERFLOW_BOX).overflows === true,
    () => impl([{ width: 612, height: 792, words: line('something else entirely', 100, 100) }], FIT_BOX).observable === false,
    () => impl([{ width: 612, height: 792, words: [...line('fit line one', 100, 100), ...line('fit line one', 300, 300)] }], FIT_BOX).observable === false,
  ];
  return cases.every(c => { try { return c(); } catch { return false; } });
}

test('RED: a mutant that ignores the box footprint (always overflows:false when observable) fails the suite', () => {
  const mutant = (pages, box) => { const r = overflowFromRender(pages, box); return r.observable ? { ...r, overflows: false } : r; };
  assert.equal(runSuiteAgainst(mutant), false);
});

test('RED: a mutant that treats an ambiguous anchor as the FIRST match (never refuses) fails the suite', () => {
  const mutant = (pages, box) => {
    const firstTokens = tokenize(box.paragraphs[0]);
    for (const [pageIndex, page] of pages.entries()) {
      const hits = findRuns(page.words, firstTokens);
      if (hits.length >= 1) { const r = overflowFromRender([pages[pageIndex]], box); return r.observable === false && r.reason === 'first-paragraph-ambiguous-on-render' ? { ...r, observable: true, overflows: false, reason: undefined } : r; }
    }
    return overflowFromRender(pages, box);
  };
  assert.equal(runSuiteAgainst(mutant), false);
});

// ---- the MEASURED LIVE defect #1 (a maintainer, GH #442 U3 acceptance round 1): a paragraph wider than
// its own box wraps onto several render lines, and poppler's page-wide reading order interleaves a
// later wrapped line with OTHER content at the same height -- the paragraph's FULL token sequence
// then never appears contiguous at all, even though the render plainly shows it. -----------------

test('findBestRun: tries full length first, shortens only until exactly one hit; a never-unambiguous single word is named not-found/ambiguous, never guessed', () => {
  const words = [...line('a b c', 0, 0)];
  const search = toks => findRuns(words, toks);
  assert.deepEqual(findBestRun(search, ['a', 'b', 'c']), { ok: true, hits: findRuns(words, ['a', 'b', 'c']), usedLength: 3 });
  assert.equal(findBestRun(search, ['x', 'y', 'z']).ok, false);
  assert.equal(findBestRun(search, ['x', 'y', 'z']).reason, 'not-found');
  const dupWords = [...line('a b', 0, 0), ...line('a b', 100, 100)];
  const dupSearch = toks => findRuns(dupWords, toks);
  // 'c' never appears, but the SHORTEST prefix ('a') still matches twice -- the reason reflects the
  // shortest-prefix attempt, 'ambiguous', not 'not-found' (that word genuinely exists, just not uniquely)
  assert.equal(findBestRun(dupSearch, ['a', 'b', 'c']).ok, false);
  assert.equal(findBestRun(dupSearch, ['a', 'b', 'c']).reason, 'ambiguous');
  assert.equal(findBestRun(dupSearch, ['a', 'b', 'c']).matches, 2);
});

test('a FIRST paragraph whose FULL token sequence is broken by foreign words interleaved on its OWN wrapped render line is still found via the LONGEST unambiguous shorter prefix -- partialAnchorMatch names it, and a genuine LATER overflow is still correctly reported', () => {
  // row 1 (y=100): the box's own CLEAN top line -- "overflow line one lorem", unambiguous and whole
  // row 2 (y=105, still inside the box's 20pt-tall footprint): the box's own WRAPPED continuation
  //   ("ipsum dolor sit amet") interleaved word-by-word with ANOTHER box's own content ("ANCHOR"/
  //   "OTHER"/"WORD") -- poppler's page-wide reading order, never confined to this box's column
  // row 3 (y=140, past the 20pt bottom): an unrelated LATER paragraph of this SAME box, genuinely overflowing, clean
  const pages = [{ width: 612, height: 792, words: [
    ...line('overflow line one lorem', 100, 100),
    W('ipsum', 100, 105), W('ANCHOR', 115, 105), W('dolor', 130, 105), W('OTHER', 145, 105), W('sit', 160, 105), W('WORD', 175, 105), W('amet', 190, 105),
    ...line('second paragraph text', 100, 140),
  ] }];
  const box = { paragraphs: ['overflow line one lorem ipsum dolor sit amet', 'second paragraph text'], cxEmu: 100 * PT, cyEmu: 20 * PT };
  // PROOF the interleaving really does break the FULL 8-token sequence (0 hits) -- this is the bug, reproduced:
  assert.equal(findAcrossPages(pages, tokenize(box.paragraphs[0])).length, 0);
  const r = overflowFromRender(pages, box);
  assert.equal(r.observable, true, 'the box IS anchored -- via a shorter prefix, never silently treated the same as a full match');
  assert.equal(r.overflows, true, 'the genuinely-overflowing SECOND paragraph is still correctly reported, despite the first paragraph needing a partial anchor');
  assert.equal(r.partialAnchorMatch, 5, 'the anchor used only its first 5 tokens (up to "ipsum") -- NAMED, not silently equated with a full match');
});

test('RED (reproduces the actual LIVE bug before the anchor fix): the OLD full-length-only anchor search on the SAME interleaved fixture reports first-paragraph-not-found-on-render, HIDING a genuine overflow:true behind a false "not measured"', () => {
  const pages = [{ width: 612, height: 792, words: [
    ...line('overflow line one lorem', 100, 100),
    W('ipsum', 100, 105), W('ANCHOR', 115, 105), W('dolor', 130, 105), W('OTHER', 145, 105), W('sit', 160, 105), W('WORD', 175, 105), W('amet', 190, 105),
    ...line('second paragraph text', 100, 140),
  ] }];
  const box = { paragraphs: ['overflow line one lorem ipsum dolor sit amet', 'second paragraph text'], cxEmu: 100 * PT, cyEmu: 20 * PT };
  const oldImpl = (pgs, b) => {
    const firstTokens = tokenize(b.paragraphs[0]);
    const firstHits = findAcrossPages(pgs, firstTokens);
    if (firstHits.length !== 1) return { observable: false, reason: firstHits.length === 0 ? 'first-paragraph-not-found-on-render' : 'first-paragraph-ambiguous-on-render' };
    return overflowFromRender(pgs, b); // unreachable here -- the point is that the OLD gate never gets this far
  };
  const old = oldImpl(pages, box);
  assert.equal(old.observable, false);
  assert.equal(old.reason, 'first-paragraph-not-found-on-render');
  const fixed = overflowFromRender(pages, box);
  assert.equal(fixed.observable, true);
  assert.equal(fixed.overflows, true);
});

// ---- the MEASURED LIVE defect #2 (a maintainer, the FOLLOW-UP acceptance round): the SAME interleaving
// defeats a full-paragraph match for LATER paragraphs too (the measured case: paragraphs 3-11 of a
// 12-line box, every one). The fix drops per-paragraph identification entirely for the overflow
// question: a SPATIAL (x-band + below-bottom) + CONTENT (2+-word confirmation against the box's
// own flattened text) test, never requiring any one paragraph to resolve as its own unique run. ---

test('LATER paragraphs interleaved with foreign content (the ACTUAL reported mechanism, not just the first): overflows is still correctly TRUE -- a clean later run (paragraph 3) gets fully CONFIRMED, the interleaved one (paragraph 2) is mostly ambiguousWords, named as a count, never asserted', () => {
  // anchor (y=100): clean, two words, no partial match needed this time -- isolates the LATER-paragraph fix.
  // row y=125 (below the 20pt bottom=120): paragraph[1] ("two three four") interleaved word-by-word
  //   with foreign content ("XTRA1"/"XTRA2") -- the SAME mechanism that broke the anchor, now hitting a later paragraph.
  // row y=145: paragraph[2] ("five six seven") renders CLEAN, no interleaving -- a later paragraph is not ALWAYS broken.
  const pages = [{ width: 612, height: 792, words: [
    ...line('top line', 100, 100),
    W('two', 100, 125), W('XTRA1', 115, 125), W('three', 130, 125), W('XTRA2', 145, 125), W('four', 160, 125),
    ...line('five six seven', 100, 145),
  ] }];
  const box = { paragraphs: ['top line', 'two three four', 'five six seven'], cxEmu: 100 * PT, cyEmu: 20 * PT };
  // PROOF the interleaving really does break paragraph[1]'s FULL 3-token sequence as a contiguous run:
  const pageWords = pages[0].words;
  assert.equal(findRuns(pageWords, ['two', 'three', 'four']).length, 0);
  const r = overflowFromRender(pages, box);
  assert.equal(r.observable, true);
  assert.equal(r.overflows, true);
  // 'four' (the paragraph boundary word) + the whole clean 'five six seven' run confirm as one run:
  assert.deepEqual(r.hiddenWords, ['four', 'five', 'six', 'seven']);
  assert.equal(r.ambiguousWords, 4, '"two", "XTRA1", "three", "XTRA2" -- none extends into a 2+-word confirmed run, named, never asserted as overflow evidence');
});

test('RED (reproduces the SECOND reported LIVE bug): the OLD per-paragraph exact-match rule on the SAME interleaved-later-paragraph fixture would refuse the WHOLE box as unlocated, hiding the genuine overflow the NEW spatial test correctly finds', () => {
  const pages = [{ width: 612, height: 792, words: [
    ...line('top line', 100, 100),
    W('two', 100, 125), W('XTRA1', 115, 125), W('three', 130, 125), W('XTRA2', 145, 125), W('four', 160, 125),
    ...line('five six seven', 100, 145),
  ] }];
  const box = { paragraphs: ['top line', 'two three four', 'five six seven'], cxEmu: 100 * PT, cyEmu: 20 * PT };
  const pageWords = pages[0].words;
  // the OLD rule: every later paragraph must resolve as ONE exact, unambiguous, full-length run --
  // paragraph[1] never does (0 hits), so the old code would have refused the WHOLE box, named
  // 'paragraph-not-uniquely-located-on-render:1', regardless of paragraph[2] rendering cleanly.
  const oldHitsForParagraph1 = findRuns(pageWords, tokenize(box.paragraphs[1]));
  assert.equal(oldHitsForParagraph1.length, 0, 'the OLD exact-match rule finds 0 hits for paragraph[1] -- it would have refused the whole box');
  const fixed = overflowFromRender(pages, box);
  assert.equal(fixed.observable, true);
  assert.equal(fixed.overflows, true);
});

test('a LATER paragraph that is genuinely MISSING (never rendered at all, not merely interleaved) contributes NOTHING to confirmed/ambiguous -- correctly reports overflows:false when nothing else renders below the box either', () => {
  // paragraph[1] ("two three four") is simply ABSENT from the render -- no words anywhere claim to
  // be it, interleaved or not. Nothing renders below the box's own bottom edge at all.
  const pages = [{ width: 612, height: 792, words: [...line('top line', 100, 100)] }];
  const box = { paragraphs: ['top line', 'two three four'], cxEmu: 100 * PT, cyEmu: 60 * PT };
  const r = overflowFromRender(pages, box);
  assert.equal(r.observable, true, 'this unit no longer refuses on a missing LATER paragraph -- it only ever answers the overflow question from what actually renders below the box');
  assert.equal(r.overflows, false);
  assert.equal(r.ambiguousWords, 0);
});

test('RED: a mutant that counts an AMBIGUOUS word as overflow evidence (confirmed.length ignored, ambiguousWords alone drives `overflows`) fails the suite -- ambiguity must never assert overflow on its own', () => {
  const mutant = (pages, box) => { const r = overflowFromRender(pages, box); return { ...r, overflows: r.overflows || r.ambiguousWords > 0 }; };
  // on the CLEAN fit case, ambiguousWords is 0 (checked above) so this mutant does not differ there --
  // but on the genuinely-missing-later-paragraph case just above, a stray single ambiguous word
  // (there are none there either) would need to exist to distinguish the mutant; this is tested instead
  // on a fixture that DOES carry a lone ambiguous word while genuinely NOT overflowing:
  const pagesAmbiguousOnly = [{ width: 612, height: 792, words: [...line('top line', 100, 100), W('STRAY', 100, 125)] }];
  const boxAmbiguousOnly = { paragraphs: ['top line'], cxEmu: 100 * PT, cyEmu: 20 * PT };
  const real = overflowFromRender(pagesAmbiguousOnly, boxAmbiguousOnly);
  assert.equal(real.overflows, false, 'a single stray word below the box, matching NOTHING of the box\'s own text, is ambiguous at most -- never asserted as overflow');
  assert.equal(real.ambiguousWords, 1);
  const mutated = mutant(pagesAmbiguousOnly, boxAmbiguousOnly);
  assert.equal(mutated.overflows, true, 'the mutant wrongly flips to overflows:true from ambiguity alone -- proving the real code does NOT do this');
});
