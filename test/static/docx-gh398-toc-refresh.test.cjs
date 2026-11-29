'use strict';

/**
 * GH #398 U2: offline-only checks on test/live/docx-gh398-toc-refresh.live.cjs -- the file itself
 * needs a real DS session and is NOT run here. This card is a RAW BUILDER PROBE (the card's own
 * scope: "NEM termek-kod"), so unlike #395/#396/#397 there is no product-intent pre-dispatch
 * section here -- every round body is a raw script, never an `{intent, selector}` shaped step.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh398-toc-refresh.live.cjs';
const skip = needsPrivate('test/live/docx-gh398-toc-refresh.live.cjs');

test('every round-body generator is syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.renameHeadingBody('old', 'new', true)}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.renameHeadingBody('old', 'new', false)}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.addHeadingBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.deleteHeadingBody('x')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.changeHeadingLevelBody('x', 'Heading 3')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.refreshOnlyBody()}})`));
});

/**
 * The card's own, source-read risk: `AddTableOfContents(null)` throws (`typeof null === 'object'`,
 * so the function's own `"object"!=typeof oTocPr&&(oTocPr={})` reset guard never fires for null --
 * only for `undefined`). Every round that refreshes must call with ZERO arguments, never `null`
 * and never an explicit `{}` that could later be hand-edited into something that changes the TOC's
 * own style as a refresh side effect. This locks the exact call shape in, not just "a call exists".
 */
test('every refreshing round calls AddTableOfContents with ZERO arguments, never null', { skip }, () => {
  const h = require(HARNESS);
  const bodies = [
    h.renameHeadingBody('old', 'new', true),
    h.addHeadingBody(),
    h.deleteHeadingBody('x'),
    h.changeHeadingLevelBody('x', 'Heading 3'),
    h.refreshOnlyBody(),
  ];
  for (const body of bodies) {
    assert.match(body, /doc\.AddTableOfContents\(\)/, 'must call with zero arguments');
    assert.doesNotMatch(body, /AddTableOfContents\(null\)/, 'RED: null would throw inside the live engine');
  }
  // RED CONTROL body must NOT refresh at all -- that is the whole point of the control.
  const red = h.renameHeadingBody('old', 'new', false);
  assert.doesNotMatch(red, /AddTableOfContents/, 'the RED CONTROL body must never call the refresh');
});

test('renameHeadingBody: finds by EXACT text (===), never a prefix/startsWith -- the #397 lesson', { skip }, () => {
  const h = require(HARNESS);
  const body = h.renameHeadingBody('GH398 Heading One', 'GH398 Heading One RENAMED', true);
  // measured LIVE: ApiParagraph.GetText() ends with "\r\n", so a raw `GetText() ===` never matches (the v1/v2 found:false rounds)
  assert.match(body, /GetText\(\)\.trim\(\)\s*===\s*/, 'must use strict equality against the trimmed GetText()');
  assert.doesNotMatch(body, /GetText\(\)\s*===/, 'RED: a raw GetText() === never matches the measured trailing CR/LF');
  assert.doesNotMatch(body, /startsWith/, 'RED: a prefix search can match the TOC\'s own mirrored row (GH #397 lesson)');
});

test('allSdtBlocks: finds the TOC block (depth-aware against a nested sdt), POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const nested = '<w:body>'
    + '<w:sdt><w:sdtPr><w:tag w:val="OUTER"/></w:sdtPr><w:sdtContent>'
    + '<w:sdt><w:sdtPr><w:tag w:val="INNER"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>inner</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    + '</w:sdtContent></w:sdt>'
    + '</w:body>';
  const blocks = h.allSdtBlocks(nested);
  assert.equal(blocks.length, 2, 'both the outer and the inner sdt must be found, depth-aware');
  // the stack-based scanner closes blocks in CLOSE order, so the INNER block (closes first)
  // lands at index 0, and the OUTER (closes last, and therefore contains the inner one) at 1.
  const outer = blocks.find(b => b.includes('OUTER') && b.includes('INNER'));
  assert.ok(outer, 'the outer block must contain the inner one');
  const inner = blocks.find(b => !b.includes('OUTER'));
  assert.ok(inner && inner.includes('INNER'), 'the inner block must be found on its own, too');
  // NEG. KONTROLL: no sdt at all -> empty array, never a throw.
  assert.deepEqual(h.allSdtBlocks('<w:body><w:p><w:r><w:t>plain</w:t></w:r></w:p></w:body>'), []);
});

test('tocBookmarkNames: only _Toc-prefixed bookmarks counted, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body>'
    + '<w:bookmarkStart w:id="1" w:name="_Toc123456789"/><w:bookmarkEnd w:id="1"/>'
    + '<w:bookmarkStart w:id="2" w:name="_Toc987654321"/><w:bookmarkEnd w:id="2"/>'
    + '<w:bookmarkStart w:id="3" w:name="GH398_BOOKMARK"/><w:bookmarkEnd w:id="3"/>'
    + '</w:body>';
  const names = h.tocBookmarkNames(xml);
  assert.deepEqual(names, ['_Toc123456789', '_Toc987654321'], 'the non-TOC bookmark must be excluded');
  // NEG. KONTROLL: no bookmarks at all -> empty array.
  assert.deepEqual(h.tocBookmarkNames('<w:body><w:p/></w:body>'), []);
});

test('findProductExact: exact match only, never a prefix hit on a TOC-mirrored entry', { skip }, () => {
  const h = require(HARNESS);
  const blocks = [
    { kind: 'paragraph', text: 'GH398 Heading One' }, // a TOC-generated row, SAME text as the real heading below
    { kind: 'paragraph', text: 'GH398 Heading One' },
  ];
  // both entries are identical here on purpose: findProductExact must not assume uniqueness --
  // it is a `.find()`, so it returns the first; the harness itself must not rely on count===1
  // without checking, which the live harness does not (it reads whole-document text, not identity).
  const found = h.findProductExact(blocks, 'GH398 Heading One');
  assert.ok(found, 'must find the exact text');
  assert.equal(h.findProductExact(blocks, 'GH398 Heading On'), undefined, 'a shorter prefix must NOT match');
  assert.equal(h.findProductExact(blocks, 'GH398 Heading One (longer)'), undefined, 'a longer string must NOT match');
});

test('addHeadingBody / deleteHeadingBody / changeHeadingLevelBody target via GetAllHeadingParagraphs, not a free paragraph walk', { skip }, () => {
  const h = require(HARNESS);
  assert.match(h.deleteHeadingBody('x'), /GetAllHeadingParagraphs\(\)/);
  assert.match(h.changeHeadingLevelBody('x', 'Heading 3'), /GetAllHeadingParagraphs\(\)/);
  // the new heading's own fixed text constant is exported for the live reader to check against.
  assert.equal(typeof h.P_H4_TEXT, 'string');
  assert.ok(h.P_H4_TEXT.length > 0);
});

/**
 * v2: the reviewer's own v1 LIVE run on prod found all three lookup-dependent
 * round bodies silently returning `{ ok: true, found: false }` on prod, with the TOC-text FINDINGS
 * computed from an unchanged before/after -- a false PASS. Each not-found branch must now also
 * surface every actually-observed heading text, so the next LIVE run shows the real text instead
 * of guessing at it.
 */
test('v2: renameHeadingBody / deleteHeadingBody / changeHeadingLevelBody not-found branch surfaces allHeadingTexts', { skip }, () => {
  const h = require(HARNESS);
  for (const body of [
    h.renameHeadingBody('old', 'new', true),
    h.deleteHeadingBody('x'),
    h.changeHeadingLevelBody('x', 'Heading 3'),
  ]) {
    assert.match(body, /found:\s*false\s*,\s*allHeadingTexts:\s*headings\.map\(h\s*=>\s*h\.GetText\(\)\)/,
      'the not-found branch must return every observed heading text alongside found:false');
  }
});

/**
 * v2: roundFoundFailures() is the pure check freshRound() uses to turn a silent found:false into
 * NEM-MERT instead of a false MEASURED/PASS. Covered here with synthetic round-output shapes
 * matching what each real round body returns, POZ+NEG, and the RED_CONTROL shape specifically
 * (the v1 blind spot: RED_CONTROL reuses renameHeadingBody's lookup too).
 */
test('v2: roundFoundFailures flags a found:false callResult/callResult1/callResult2, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundFoundFailures(undefined), [], 'NEG: no round output at all');
  assert.deepEqual(h.roundFoundFailures({}), [], 'NEG: a round with no call-result fields');
  assert.deepEqual(
    h.roundFoundFailures({ callResult: { ok: true, refreshResult: {} } }),
    [],
    'NEG: a round whose body has no found concept (e.g. addHeadingBody/refreshOnlyBody) must not false-positive'
  );
  const miss = { ok: true, found: false, allHeadingTexts: ['A', 'B'] };
  assert.deepEqual(h.roundFoundFailures({ callResult: miss }), [miss], 'POZ: RENAME_REFRESH/DELETE_HEADING_REFRESH/LEVEL_CHANGE_REFRESH shape');
  assert.deepEqual(h.roundFoundFailures({ callResult: { ok: true, found: false, allHeadingTexts: ['X'] } }).length, 1,
    'POZ: the RED_CONTROL shape, same renameHeadingBody lookup -- v1\'s blind spot');
  assert.deepEqual(
    h.roundFoundFailures({ callResult1: { ok: true, refreshResult: {} }, callResult2: { ok: true, refreshResult: {} } }),
    [],
    'NEG: IDEMPOTENCE shape (two refresh-only calls, no found concept)'
  );
  // a body that THREW (ok:false) measured nothing either -- a LIVE run once counted such rounds as MEASURED
  const threw = { ok: false, error: 'Invalid regular expression: missing /' };
  assert.deepEqual(h.roundFoundFailures({ callResult: threw }), [threw], 'POZ: an ok:false call result is not a measurement');
  assert.deepEqual(
    h.roundFoundFailures({ callResult: { ok: true, found: true } }),
    [],
    'NEG: found:true must not be flagged'
  );
});
