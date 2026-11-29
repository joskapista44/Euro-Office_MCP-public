'use strict';

/**
 * GH #318 (internal tracker, U2): `read_formatting`'s per-RUN `characterSpacing` field. LIVE already
 * confirmed (a maintainer, tracker bc226014 #ref, test/live/gh318-run-range-textpr-spacing-probe.live.cjs)
 * that run.GetRange().GetTextPr().GetSpacing() -- the accessor the driver's W1.1 per-run loop
 * actually calls -- agrees with the DIRECT run.GetTextPr().GetSpacing() accessor gh315-318's own
 * probe already proved: both give v*20 twips, across -2/0/1/3/6 pt. This test runs the
 * REAL PROPERTY_QUERY string (imported from the driver, not retyped) via vm against a hand-built
 * fake Api/doc, the same discipline gh310-docx-small-font-size-read-vm.test.cjs and
 * gh427-docx-noproof-run-read-vm.test.cjs already use for this exact loop: only executing the
 * driver's OWN source can prove what it actually reads, not a re-implementation of it.
 *
 * Before the fix, EVERY one of these cases left `characterSpacing` absent from the run's `format`
 * object -- which is exactly why a range/matchText format_text write on characterSpacing was always
 * refused as range-terminal-property-unobservable (families/formatting.cjs's rangeState(), the only
 * consumer of this per-run format object).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const PROPERTY_QUERY = propertyQuery();

/** points -> the twips value the editor's GetSpacing() returns (the SAME v*20 convention LIVE-measured
 * for the paragraph-level props reader and the write side, now also confirmed for this accessor). */
const SPACING_GRID_PT = [-2, 0, 1, 3, 6];

function runWithTextPr(label, textPrFactory) {
  const pr = textPrFactory();
  const run = { GetClassType: () => 'run', GetText: () => label, GetRange: () => ({ GetTextPr: () => pr }) };
  return { GetClassType: () => 'paragraph', GetText: () => label, GetElementsCount: () => 1, GetElement: () => run,
    GetNumbering: () => null, GetParaPr: () => null, GetStyle: () => null, __pr: pr };
}

function makeFakeApi(cases) {
  const elements = cases.map(({ label, textPrFactory }) => runWithTextPr(label, textPrFactory));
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

function csOf(r, label) {
  const p = r.paragraphs.find(x => x.text === label);
  assert.ok(p, `paragraph "${label}" must be present in the read`);
  assert.equal(p.runs.length, 1, `paragraph "${label}" must carry exactly one run`);
  return p.runs[0].format.characterSpacing;
}

test('GH #318 U2: every grid point (-2/0/1/3/6 pt, as twips*20) reads back in points on the per-run path', () => {
  const r = runPropertyQuery(makeFakeApi(SPACING_GRID_PT.map(pt => ({
    label: `CS_${pt}`,
    textPrFactory: () => ({ GetSpacing: () => Math.round(pt * 20) }),
  }))));
  assert.equal(r.error, undefined, `PROPERTY_QUERY threw: ${r.error}`);
  for (const pt of SPACING_GRID_PT) assert.equal(csOf(r, `CS_${pt}`), pt, `run characterSpacing ${pt} pt`);
});

test('GH #318 U2: explicit zero is NOT dropped as falsy -- 0 twips reads back as the number 0, not absent', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'CS_ZERO', textPrFactory: () => ({ GetSpacing: () => 0 }) }]));
  assert.equal(csOf(r, 'CS_ZERO'), 0);
  assert.notEqual(csOf(r, 'CS_ZERO'), undefined);
});

test('GH #318 U2 NEG: no GetSpacing method at all -> characterSpacing is absent from format, not a guessed value', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'CS_ABSENT', textPrFactory: () => ({}) }]));
  assert.equal(csOf(r, 'CS_ABSENT'), undefined);
});

test('GH #318 U2 NEG: GetTextPr() itself returning null still leaves characterSpacing absent, not a throw', () => {
  const run = { GetClassType: () => 'run', GetText: () => 'CS_NO_TEXTPR', GetRange: () => ({ GetTextPr: () => null }) };
  const paragraph = { GetClassType: () => 'paragraph', GetText: () => 'CS_NO_TEXTPR', GetElementsCount: () => 1, GetElement: () => run,
    GetNumbering: () => null, GetParaPr: () => null, GetStyle: () => null };
  const doc = {
    GetElementsCount: () => 1, GetElement: () => paragraph,
    Search: () => [], GetAllBookmarksNames: () => [], GetBookmarkRange: () => null,
    GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
    GetAllTables: () => [], GetSections: () => [], GetDefaultTextPr: () => null,
  };
  const r = runPropertyQuery({ GetDocument: () => doc });
  assert.equal(r.error, undefined, `PROPERTY_QUERY threw: ${r.error}`);
  assert.equal(csOf(r, 'CS_NO_TEXTPR'), undefined);
});

test('GH #318 U2 NEG: a non-numeric GetSpacing() return value leaves characterSpacing absent (Number.isFinite guard)', () => {
  const r = runPropertyQuery(makeFakeApi([{ label: 'CS_NONNUMERIC', textPrFactory: () => ({ GetSpacing: () => undefined }) }]));
  assert.equal(csOf(r, 'CS_NONNUMERIC'), undefined);
});

test('all five grid points plus both NEG cases coexist in one read without interfering with each other\'s characterSpacing value', () => {
  const r = runPropertyQuery(makeFakeApi([
    ...SPACING_GRID_PT.map(pt => ({ label: `MULTI_${pt}`, textPrFactory: () => ({ GetSpacing: () => Math.round(pt * 20) }) })),
    { label: 'MULTI_ABSENT', textPrFactory: () => ({}) },
  ]));
  for (const pt of SPACING_GRID_PT) assert.equal(csOf(r, `MULTI_${pt}`), pt);
  assert.equal(csOf(r, 'MULTI_ABSENT'), undefined);
});
