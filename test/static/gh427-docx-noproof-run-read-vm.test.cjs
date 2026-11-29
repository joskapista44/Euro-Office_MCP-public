'use strict';

/**
 * GH #427 (U2a): `read_formatting`'s per-run `noProof` field. LIVE (internal tracker, U1) already
 * confirmed there is no PUBLIC SETTER (`SetNoProof`/`SetSpellCheckingLang` both no-such-method on a
 * real `ApiTextPr` instance) -- but GET and SET are not guaranteed symmetric, so `propertyQuery`'s
 * run-level reader now tries a TARGETED `GetNoProof` getter probe regardless, named the same way
 * every other possibly-absent getter in this file already is: a real boolean when the getter
 * exists, the `UNOBSERVABLE:no-public-getter` sentinel when it does not, `UNOBSERVABLE:<message>`
 * on a throw -- never a silently missing field.
 *
 * This runs the REAL `PROPERTY_QUERY` string (imported from the driver, not retyped) via `vm`
 * against a hand-built fake `Api`/`doc`, the same discipline `gh310-docx-small-font-size-read-
 * vm.test.cjs` and `docx-driver-linespacing-read-vm.test.cjs` already use: only executing the
 * driver's OWN source can prove what it actually reads, not a re-implementation of it.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const PROPERTY_QUERY = propertyQuery();

/** One paragraph per case, each with ONE run whose TextPr's `GetNoProof` behaves as given.
 * `textPrFactory` receives nothing and returns the fake TextPr object for that case -- a function,
 * not a plain object, so a case can omit `GetNoProof` entirely (the NEG case) without `undefined`
 * accidentally becoming a present key. */
function makeFakeApi(cases) {
  const elements = cases.map(({ label, textPrFactory }) => {
    const pr = textPrFactory();
    const run = { GetClassType: () => 'run', GetText: () => label, GetRange: () => ({ GetTextPr: () => pr }) };
    return { GetClassType: () => 'paragraph', GetText: () => label, GetElementsCount: () => 1, GetElement: () => run,
      GetNumbering: () => null, GetParaPr: () => null, GetStyle: () => null, __pr: pr };
  });
  const doc = {
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    Search: text => elements.filter(e => e.GetText() === text).map(e => ({ GetText: () => text, GetTextPr: () => e.__pr })),
    GetAllBookmarksNames: () => [],
    GetBookmarkRange: () => null,
    GetFootnotesFirstParagraphs: () => [],
    GetEndNotesFirstParagraphs: () => [],
    GetCurrentFootEndnote: () => null,
    GetAllTables: () => [],
    GetSections: () => [],
    GetDefaultTextPr: () => null,
  };
  return { GetDocument: () => doc };
}

function runPropertyQuery(api) {
  const sandbox = { Api: api, result: undefined };
  vm.createContext(sandbox);
  return JSON.parse(JSON.stringify(vm.runInContext(`(function(){ ${PROPERTY_QUERY} })()`, sandbox)));
}

function noProofOf(r, label) {
  const p = r.paragraphs.find(x => x.text === label);
  assert.ok(p, `paragraph "${label}" must be present in the read`);
  assert.equal(p.runs.length, 1, `paragraph "${label}" must carry exactly one run`);
  return p.runs[0].format.noProof;
}

test('GH #427 U2a: GetNoProof() === true reads back as the boolean true', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'NP_TRUE', textPrFactory: () => ({ GetNoProof: () => true }) }]));
  assert.equal(r.error, undefined, `PROPERTY_QUERY threw: ${r.error}`);
  assert.equal(noProofOf(r, 'NP_TRUE'), true);
});

test('GH #427 U2a: GetNoProof() === false reads back as the boolean false (never omitted as falsy)', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'NP_FALSE', textPrFactory: () => ({ GetNoProof: () => false }) }]));
  assert.equal(noProofOf(r, 'NP_FALSE'), false);
});

test('GH #427 U2a NEG: no GetNoProof method at all -> the UNOBSERVABLE:no-public-getter sentinel, never a silently missing field', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'NP_ABSENT', textPrFactory: () => ({}) }]));
  assert.equal(noProofOf(r, 'NP_ABSENT'), 'UNOBSERVABLE:no-public-getter');
});

test('GH #427 U2a NEG: a throwing GetNoProof -> UNOBSERVABLE:<message>, named, never aborting the whole paragraph\'s read', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'NP_THROWS', textPrFactory: () => ({ GetNoProof: () => { throw new Error('boom'); } }) }]));
  assert.equal(r.error, undefined, 'a per-run throw must not abort the whole PROPERTY_QUERY');
  const v = noProofOf(r, 'NP_THROWS');
  assert.ok(typeof v === 'string' && v.startsWith('UNOBSERVABLE:'), `expected an UNOBSERVABLE sentinel, got ${JSON.stringify(v)}`);
  assert.ok(v.includes('boom'), `the sentinel must carry the thrown message, got ${JSON.stringify(v)}`);
});

test('GH #427 U2a: GetTextPr() itself returning null still leaves noProof as the UNOBSERVABLE sentinel, not a throw', () => {
  const run = { GetClassType: () => 'run', GetText: () => 'NP_NO_TEXTPR', GetRange: () => ({ GetTextPr: () => null }) };
  const paragraph = { GetClassType: () => 'paragraph', GetText: () => 'NP_NO_TEXTPR', GetElementsCount: () => 1, GetElement: () => run,
    GetNumbering: () => null, GetParaPr: () => null, GetStyle: () => null };
  const doc = {
    GetElementsCount: () => 1, GetElement: () => paragraph,
    Search: () => [], GetAllBookmarksNames: () => [], GetBookmarkRange: () => null,
    GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
    GetAllTables: () => [], GetSections: () => [], GetDefaultTextPr: () => null,
  };
  const r = runPropertyQuery({ GetDocument: () => doc });
  assert.equal(r.error, undefined, `PROPERTY_QUERY threw: ${r.error}`);
  assert.equal(noProofOf(r, 'NP_NO_TEXTPR'), 'UNOBSERVABLE:no-public-getter');
});

test('all four cases coexist in one read without interfering with each other\'s noProof value', () => {
  const r = runPropertyQuery(makeFakeApi([
    { label: 'MULTI_TRUE', textPrFactory: () => ({ GetNoProof: () => true }) },
    { label: 'MULTI_FALSE', textPrFactory: () => ({ GetNoProof: () => false }) },
    { label: 'MULTI_ABSENT', textPrFactory: () => ({}) },
  ]));
  assert.equal(noProofOf(r, 'MULTI_TRUE'), true);
  assert.equal(noProofOf(r, 'MULTI_FALSE'), false);
  assert.equal(noProofOf(r, 'MULTI_ABSENT'), 'UNOBSERVABLE:no-public-getter');
});
