'use strict';

/**
 * READ-REWRITES-STORED U7 (internal tracker, offline): the ROOT gate. LIVE (U5 D8a, U6a): ApiShape.GetDocContent() ALONE dirties a document whose shape has NO text body (it CREATES the body; the DS then re-saves the stored
 * package on close); the shape's own ToJSON(false,false) does NOT dirty and carries `graphic.content`. The three GetDocContent() call sites of the read script (docx-shapes-read.cjs x2, docx-driver.cjs drawingContentIds x1)
 * now sit behind the SAME predicate: ONLY an explicit `graphic.content === null` skips the call; a missing key, any object, or an unreadable ToJSON reads exactly as before (fail-open to the OLD behaviour: a wrong
 * guess can only keep today's defect, never hide a text). Runs the REAL PROPERTY_QUERY in a vm against a stub document and COUNTS the GetDocContent calls.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { PROPERTY_QUERY } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');

function shape(name, graphic, counter, opts = {}) {
  return {
    GetClassType: () => 'shape',
    GetWidth: () => 1800000, GetHeight: () => 1080000,
    ToJSON: () => { if (opts.toJsonThrows) throw new Error('boom'); return JSON.stringify({ drawingType: 'anchor', ...(graphic === undefined ? {} : { graphic }) }); },
    GetDocContent: () => {
      counter.n += 1; counter.names.push(name);
      const para = { GetClassType: () => 'paragraph', GetText: () => opts.text || '', GetInternalId: () => `P-${name}` };
      return { GetElementsCount: () => 1, GetElement: () => para };
    },
  };
}
function runQuery(shapes) {
  const hostPara = { GetClassType: () => 'paragraph', GetText: () => '', GetInternalId: () => 'H1', GetAllDrawingObjects: () => shapes, GetElementsCount: () => 0, GetRange: () => ({ GetTextPr: () => null }) };
  const anchor = { GetClassType: () => 'paragraph', GetText: () => 'anchor', GetInternalId: () => 'A1', GetElementsCount: () => 0, GetRange: () => ({ GetTextPr: () => null }) };
  const els = [anchor, hostPara];
  const doc = {
    GetElementsCount: () => els.length, GetElement: i => els[i], GetAllShapes: () => shapes, GetAllImages: () => [], GetAllCharts: () => [],
    GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
    GetAllTables: () => [], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [], GetAllContentControls: () => [],
  };
  return new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()({ GetDocument: () => doc });
}

test('RED/GREEN: a shape whose ToJSON says graphic.content === null (NO text body) never gets GetDocContent() -- through the REAL read script, every call site', () => {
  const c = { n: 0, names: [] };
  const r = runQuery([shape('nobody', { content: null }, c)]);
  assert.equal(r.error, undefined, JSON.stringify(r.error));
  assert.equal(c.n, 0, `GetDocContent was called ${c.n}x on a shape with no text body: ${c.names}`);
  const row = r.document.shapes[0];
  assert.equal(row.textBody, 'absent'); assert.equal(row.text, ''); assert.deepEqual(row.paragraphTexts, []);
});

test('a shape WITH a text body (content an object / array / empty object) is read exactly as before: GetDocContent called, the text is read, textBody present', () => {
  for (const content of [{ paragraphs: 1 }, [], {}]) {
    const c = { n: 0, names: [] };
    const r = runQuery([shape('withbody', { content }, c, { text: 'Hello box' })]);
    assert.equal(r.error, undefined);
    const row = r.document.shapes[0];
    assert.equal(row.textBody, 'present', JSON.stringify(content)); assert.equal(row.text, 'Hello box'); assert.deepEqual(row.paragraphTexts, ['Hello box']);
    assert.ok(c.n >= 2, `the OLD path (shapes-read x2 + drawingContentIds) is kept: ${c.n} calls`);
  }
});

test('FAIL-OPEN: a missing graphic / missing content key / an unreadable or throwing ToJSON reads as before (textBody unknown, GetDocContent called) -- the gate can only keep today\'s defect, never hide a text', () => {
  for (const [label, g, o] of [['no graphic key', undefined, {}], ['graphic without content', { other: 1 }, {}], ['graphic not an object', 'x', {}], ['ToJSON throws', undefined, { toJsonThrows: true }], ['content undefined', { content: undefined }, {}]]) {
    const c = { n: 0, names: [] };
    const r = runQuery([shape(label, g, c, { ...o, text: 'T' })]);
    assert.equal(r.error, undefined, label);
    assert.equal(r.document.shapes[0].textBody, 'unknown', label); assert.equal(r.document.shapes[0].text, 'T', label);
    assert.ok(c.n >= 1, `${label}: GetDocContent must still be called`);
  }
});

test('a mixed document: only the body-less shape is skipped, the text-bearing neighbour is read, and the drawingContentIds locator lists the paragraph ids of the text box only', () => {
  const c = { n: 0, names: [] };
  const r = runQuery([shape('nobody', { content: null }, c), shape('withbody', { content: { x: 1 } }, c, { text: 'Box' })]);
  assert.equal(r.error, undefined);
  assert.deepEqual([...new Set(c.names)], ['withbody']);
  assert.deepEqual(r.document.shapes.map(s => [s.textBody, s.text]), [['absent', ''], ['present', 'Box']]);
  assert.deepEqual((r.document.drawingContentIds || []).map(x => x.id), ['P-withbody']);
});

test('STATIC: EVERY GetDocContent() in the read script sits behind the predicate (a content === null test precedes it in the same drawing loop); a new unguarded call fails this test', () => {
  const src = String(PROPERTY_QUERY); const calls = [...src.matchAll(/\.GetDocContent\(\)/g)];
  assert.ok(calls.length >= 3, `the three known call sites exist (found ${calls.length})`);
  for (const m of calls) assert.match(src.slice(Math.max(0, m.index - 2200), m.index), /content === null|textBody === 'absent'|__noBody/, `an unguarded GetDocContent() at offset ${m.index}`);
  assert.equal(typeof readShapesInto, 'function');
});

test('NEG CONTROL: the static guard is not vacuous -- a script with the gate stripped has an unguarded call', () => {
  const stripped = String(PROPERTY_QUERY).replace(/content === null/g, 'XX').replace(/textBody === 'absent'/g, 'YY').replace(/__noBody/g, 'ZZ');
  const calls = [...stripped.matchAll(/\.GetDocContent\(\)/g)];
  assert.ok(calls.some(m => !/content === null|textBody === 'absent'|__noBody/.test(stripped.slice(Math.max(0, m.index - 2200), m.index))));
});
