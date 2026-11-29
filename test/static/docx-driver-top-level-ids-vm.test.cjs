'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { PROPERTY_QUERY } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #479 U2 v6 (a LIVE finding + GO, card #ref): inventory.cjs's attachTo() attaches a
 * paragraph's own `engineInternalId` by a TEXT match between the HTML projection and this file's
 * per-paragraph array -- which can leave it `null` even when the raw engine genuinely has an id
 * for that element (measured: a track-mode pending-deletion paragraph). `document.topLevelIds`
 * (docx-driver.cjs's own PROPERTY_QUERY, the top-level `doc.GetElement(i)` walk) exists so a
 * caller can fall back to POSITION instead of TEXT for that one case -- captured for EVERY
 * top-level element, by index, INCLUDING the ones the `paragraphs` array itself skips (non-
 * paragraph classType, or empty text).
 *
 * Runs PROPERTY_QUERY itself, in a vm (the SAME discipline docx-driver-property-query-table-
 * read-vm.test.cjs already established, for the SAME reason: a bug inside the real in-document
 * script is invisible to any test that mocks the driver's behaviour by hand instead of executing
 * it) -- against a fake Api with THREE top-level elements: a table (skipped from `paragraphs`,
 * never even reaches the classType check that would need it to be one), an empty-text paragraph
 * (skipped from `paragraphs` by the empty-text guard), and a real paragraph. All three must still
 * appear in `topLevelIds`, by index, with their own id/classType -- `paragraphs` must still only
 * ever carry the one real paragraph, UNCHANGED.
 */

function fakeApiWithMixedTopLevel() {
  const table = { GetClassType: () => 'table', GetInternalId: () => 'TBL1' };
  const emptyPara = { GetClassType: () => 'paragraph', GetText: () => '', GetInternalId: () => 'EMPTY1' };
  const realPara = {
    GetClassType: () => 'paragraph',
    GetText: () => 'Keep DELETEME end',
    GetInternalId: () => '920',
    GetElementsCount: () => 0,
    GetRange: () => ({ GetTextPr: () => null }),
  };
  const elements = [table, emptyPara, realPara];
  const doc = {
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [],
    GetCurrentFootEndnote: () => null,
    GetAllTables: () => [],
    GetDefaultTextPr: () => null,
    GetSections: () => [],
    GetAllStyles: () => [],
  };
  return { GetDocument: () => doc };
}

function runPropertyQuery(Api) {
  const script = new vm.Script(`(function(Api){${PROPERTY_QUERY}})`);
  return script.runInThisContext()(Api);
}

test('PROPERTY_QUERY, run in a vm: document.topLevelIds captures every top-level element by index, including ones paragraphs itself skips', () => {
  const result = runPropertyQuery(fakeApiWithMixedTopLevel());
  assert.equal(result.error, undefined, JSON.stringify(result));
  assert.ok(Array.isArray(result.document && result.document.topLevelIds), `document.topLevelIds must be an array, got: ${JSON.stringify(result.document && result.document.topLevelIds)}`);
  assert.deepEqual(result.document.topLevelIds, [
    { index: 0, id: 'TBL1', classType: 'table' },
    { index: 1, id: 'EMPTY1', classType: 'paragraph' },
    { index: 2, id: '920', classType: 'paragraph' },
  ]);
});

test("PROPERTY_QUERY's topLevelIds does not widen `paragraphs` itself -- the table and the empty-text paragraph stay absent there, unchanged", () => {
  const result = runPropertyQuery(fakeApiWithMixedTopLevel());
  assert.equal(result.paragraphs.length, 1, JSON.stringify(result.paragraphs));
  assert.equal(result.paragraphs[0].text, 'Keep DELETEME end');
  assert.equal(result.paragraphs[0].engineInternalId, '920', 'the real paragraph\'s own engineInternalId is read exactly once and reused, never guessed from topLevelIds');
});

test('RED CONTROL: an element whose GetInternalId throws is named UNOBSERVABLE in topLevelIds, never a guessed id, and does not abort the rest of the walk', () => {
  const throwing = { GetClassType: () => 'paragraph', GetText: () => '', GetInternalId: () => { throw new Error('boom'); } };
  const after = { GetClassType: () => 'table', GetInternalId: () => 'TBL2' };
  const elements = [throwing, after];
  const doc = {
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [],
    GetCurrentFootEndnote: () => null,
    GetAllTables: () => [],
    GetDefaultTextPr: () => null,
    GetSections: () => [],
    GetAllStyles: () => [],
  };
  const result = runPropertyQuery({ GetDocument: () => doc });
  assert.equal(result.error, undefined, JSON.stringify(result));
  assert.equal(result.document.topLevelIds[0].id, 'UNOBSERVABLE:boom');
  assert.equal(result.document.topLevelIds[1].id, 'TBL2', 'one element\'s own throw never aborts the rest of the positional walk');
});
