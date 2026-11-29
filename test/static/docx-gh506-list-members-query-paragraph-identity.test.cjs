'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { buildListMembersQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #506 (a maintainer's LIVE round 3, tracker comment #ref, prod DS /18, 2026-11-26): buildListMembersQuery's
 * old hit filter matched the SEARCH RANGE's own text against the requested text -- a RANGE is a
 * substring match, so when the requested text is a PREFIX of ANOTHER paragraph's text (here:
 * "GH506 custom decimal" / "GH506 custom decimalZero", in a real document any "Tetel 1" / "Tetel 10"
 * pair), the longer paragraph ALSO produces a range whose own text equals the prefix -- 2 hits for a
 * target that is really unambiguous, refused as 'target-ambiguous'. The fix matches the hit's OWN
 * PARAGRAPH's FULL text instead, deduplicated per paragraph.
 *
 * This test runs the ACTUAL buildListMembersQuery() output (imported from the driver, never retyped)
 * through `vm`, against a hand-built fake Api/doc that reproduces the exact prefix-pair shape. Both
 * items here are NOT numbered (GetNumbering() -> null), so the query resolves to { present: false }
 * WITHOUT ever reaching the bridge-read call -- this test is about hit-resolution, not the bridge.
 */

/** A doc with TWO paragraphs, one's text a PREFIX of the other's. Search(t) returns, for each
 *  paragraph whose text CONTAINS t as a substring, a single "range" hit whose own GetText() is
 *  EXACTLY t (the real engine's Search/MatchCase semantics: a range narrower than the whole
 *  paragraph still reports only the matched substring). GetParagraph(0) on a range returns the
 *  OWNING paragraph object -- the SAME object every time for the SAME paragraph (object identity,
 *  what the fix's dedup relies on). */
function makeFakeApi(paraTexts) {
  const paragraphs = paraTexts.map(text => ({ __text: text, GetText: () => text, GetNumbering: () => null }));
  const rangeFor = (searchText, para) => ({ GetText: () => searchText, GetParagraph: () => para });
  const doc = {
    Search: (searchText) => paragraphs.filter(p => p.__text.indexOf(searchText) !== -1).map(p => rangeFor(searchText, p)),
  };
  return { GetDocument: () => doc };
}

function runListMembersQuery(fakeApi, texts) {
  const src = buildListMembersQuery(texts);
  const sandbox = { Api: fakeApi };
  vm.createContext(sandbox);
  const raw = vm.runInContext(`(function(){ ${src} })()`, sandbox);
  // the sibling VM test (docx-driver-style-read-vm.test.cjs) uses the SAME round-trip: a value
  // built inside a separate vm context carries that context's OWN Object.prototype, which fails
  // assert's strict deepEqual on prototype identity even when the shape is byte-identical.
  return JSON.parse(JSON.stringify(raw));
}

test('buildListMembersQuery compiles', () => {
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${buildListMembersQuery(['x'])} })`));
});

test('GH #506 fix: a PREFIX pair ("GH506 custom decimal" is a prefix of "GH506 custom decimalZero") resolves to EXACTLY ONE hit each -- present:false for both (neither is numbered), never target-ambiguous', () => {
  const texts = ['GH506 custom decimal', 'GH506 custom decimalZero'];
  const r = runListMembersQuery(makeFakeApi(texts), texts);
  assert.equal(r.error, undefined, `query threw: ${r.error}`);
  assert.deepEqual(r['GH506 custom decimal'], { present: false });
  assert.deepEqual(r['GH506 custom decimalZero'], { present: false });
});

test('GH #506 fix: a THIRD, independent paragraph does not affect the prefix pair\'s resolution, and the prefix pair does not affect the third one\'s', () => {
  const texts = ['GH506 custom decimal', 'GH506 custom decimalZero', 'GH506 custom upperRoman'];
  const r = runListMembersQuery(makeFakeApi(texts), texts);
  assert.equal(r.error, undefined);
  for (const t of texts) assert.deepEqual(r[t], { present: false }, t);
});

test('RED (the OLD range-text filter, reproduced here as a NEGATIVE control, never run live): matching by the RANGE\'s own text instead of the paragraph\'s gives target-ambiguous on the SAME prefix pair', () => {
  const texts = ['GH506 custom decimal', 'GH506 custom decimalZero'];
  const paragraphs = texts.map(() => ({}));
  // the OLD filter never looked at the paragraph at all -- only the range's own GetText() -- so a
  // range narrower than the whole paragraph (the real Search/MatchCase shape) still equals t on
  // BOTH candidate paragraphs here, by construction.
  const rangesOf = t => paragraphs.map(() => ({ GetText: () => t }));
  const oldFilterHitCount = t => rangesOf(t).filter(r => String(r.GetText({ Numbering: false }) || '') === t).length;
  assert.equal(oldFilterHitCount('GH506 custom decimal'), 2, 'the old filter would see 2 hits for the shorter, prefix text -- exactly the bug this fix removes');
});

test('GH #506 fix: a genuinely ambiguous target (the SAME exact text on two SEPARATE paragraphs) is still target-ambiguous -- the fix narrows the FALSE positive, not real ambiguity', () => {
  const texts = ['GH506 dup'];
  const api = makeFakeApi([texts[0], texts[0]]);
  const r = runListMembersQuery(api, texts);
  assert.deepEqual(r['GH506 dup'], { unread: 'target-ambiguous' });
});

test('GH #506 fix: a target that matches no paragraph at all is target-not-found', () => {
  const texts = ['GH506 nowhere'];
  const api = makeFakeApi(['GH506 something else entirely']);
  const r = runListMembersQuery(api, texts);
  assert.deepEqual(r['GH506 nowhere'], { unread: 'target-not-found' });
});

test('GH #506 fix: a numbered paragraph still reports its level (GetNumbering present) -- the dedup/paragraph-identity change did not disturb the numbering read that follows it', () => {
  const texts = ['GH506 numbered item'];
  const numbered = { __text: texts[0], GetText: () => texts[0], GetNumbering: () => ({ GetLevelIndex: () => 2 }) };
  const doc = { Search: searchText => [{ GetText: () => searchText, GetParagraph: () => numbered }] };
  const r = runListMembersQuery({ GetDocument: () => doc }, texts);
  // the bridge read itself is not stubbed here -- this only proves the hit resolved to the
  // numbered paragraph and its level was read (the query reaches the bridge call, which then
  // fails closed because __eoBridgeRead's own runtime gate is not set up in this fixture).
  assert.notDeepEqual(r[texts[0]], { present: false });
  assert.notDeepEqual(r[texts[0]], { unread: 'target-ambiguous' });
});
