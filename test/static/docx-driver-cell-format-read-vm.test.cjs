'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { PROPERTY_QUERY, inflateCellFormats } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #451 U2: the driver's per-CELL formatting read (cellFormat), run through PROPERTY_QUERY itself in a vm -- the SAME discipline
 * docx-driver-property-query-table-read-vm.test.cjs uses (never the fake driver). The shape under test is the one MEASURED on prod
 * (GH #451 U1b, cell.ToJSON() ROOT is the cell property object, there is no tcPr wrapper):
 *   { type:'tableCellPr', shd:{val, color:{auto,r,g,b}, fill:{auto,r,g,b}}, tcBorders:{top|bottom|start|end:{value, sz, space, color:{auto,r,g,b}}},
 *     tcMar:{top|bottom|left|right:{type:'dxa', w}} }
 * Border edges rename ONLY left/right to start/end (the SAME rename tblBorders has); margins keep left/right.
 */

const RED = { auto: false, r: 204, g: 0, b: 0 };
const GREEN = { auto: false, r: 0, g: 153, b: 76 };

function fakeApi(cellJsons) {
  // cellJsons: array of strings | functions | undefined (one per cell of a single row)
  const para = { GetClassType: () => 'paragraph', GetElementsCount: () => 0, GetText: () => 'cell text', GetRange: () => ({ GetTextPr: () => null }), GetStyle: () => null, GetParaPr: () => null };
  const content = { GetElementsCount: () => 1, GetElement: () => para, GetText: () => 'cell text' };
  const cells = cellJsons.map(j => {
    const cell = { GetContent: () => content };
    if (j !== undefined) cell.ToJSON = typeof j === 'function' ? j : () => j;
    return cell;
  });
  const table = {
    GetClassType: () => 'table', GetRowsCount: () => 1,
    GetRow: () => ({ GetCellsCount: () => cells.length, GetCell: i => cells[i] }),
    Table: {}, ToJSON: () => JSON.stringify({ tblPr: { tblBorders: {}, tblCellMar: {} } }),
  };
  const doc = {
    GetElementsCount: () => 1, GetElement: () => table,
    GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [],
    GetCurrentFootEndnote: () => null, GetAllTables: () => [table], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [],
  };
  return { GetDocument: () => doc };
}
const runRaw = Api => new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()(Api);
// what readLive hands on: the page result after the driver's own inflation (richOutcome -> inflateCellFormats)
const runQuery = Api => { const r = runRaw(Api); if (r && r.document) inflateCellFormats(r.document); return r; };
const cellOf = (result, c = 0) => result.document.tables[0].rows[0][c];

// the transport-escape class (GH #451 U2 LIVE FAIL, prod /10): a nested OBJECT cell format under a formatted cell wiped the whole callCommand result (read_tables -> null).
const depthOf = (v, d = 0) => (v && typeof v === 'object' ? Math.max(d, ...Object.values(v).map(x => depthOf(x, d + 1))) : d);
test('TRANSPORT (RED on the object-valued cell format): the RAW page result carries NO nested cellFormat object -- only a JSON STRING, and no object deeper than the cell itself', () => {
  const raw = runRaw(fakeApi([FULL]));
  const cell = raw.document.tables[0].rows[0][0];
  assert.equal(cell.cellFormat, undefined, 'the nested object must not cross the callCommand boundary');
  assert.equal(typeof cell.cellFormatJson, 'string');
  assert.equal(depthOf(cell.paraFormats) <= 3, true);
  // formatting a cell adds NO object depth to the raw table result: the same depth as a cell with no tcPr at all (ROUND1 of the LIVE harness, which read fine)
  const plain = runRaw(fakeApi([JSON.stringify({ type: 'tableCellPr' })]));
  assert.equal(depthOf(raw.document.tables[0]), depthOf(plain.document.tables[0]), 'a formatted cell must not deepen the raw result');
  // the inflated cell carries the full format (the string loses nothing)
  const f = cellOf(runQuery(fakeApi([FULL]))).cellFormat;
  assert.deepEqual(f.borders.bottom, { value: 'single', sz: 8, color: RED });
});

test('inflateCellFormats: an unparseable string is NAMED, never dropped; a nested table cell is inflated too; cells without the string are untouched', () => {
  const doc = { tables: [{ rows: [[{ text: 'a', cellFormatJson: '{oops' }, { text: 'b' }, { text: 'c', cellFormatJson: JSON.stringify('UNOBSERVABLE:no-such-getter'), nestedTables: [{ rows: [[{ text: 'n', cellFormatJson: JSON.stringify({ borders: { top: null } }) }]] }] }]] }] };
  inflateCellFormats(doc);
  const [a, b, c] = doc.tables[0].rows[0];
  assert.match(a.cellFormat, /^UNOBSERVABLE:cell-format-json: /); assert.equal('cellFormatJson' in a, false);
  assert.equal('cellFormat' in b, false);
  assert.equal(c.cellFormat, 'UNOBSERVABLE:no-such-getter');
  assert.deepEqual(c.nestedTables[0].rows[0][0].cellFormat, { borders: { top: null } });
});

const FULL = JSON.stringify({
  type: 'tableCellPr',
  shd: { val: 'clear', color: { auto: true, r: 0, g: 0, b: 0 }, fill: GREEN },
  tcBorders: { top: { value: 'none', sz: 0, space: 0, color: { auto: true, r: 0, g: 0, b: 0 } }, bottom: { value: 'single', sz: 8, space: 0, color: RED }, start: { value: 'single', sz: 8, space: 0, color: RED }, end: { value: 'single', sz: 8, space: 0, color: RED } },
  tcMar: { top: { type: 'dxa', w: 120 }, bottom: { type: 'dxa', w: 120 }, left: { type: 'dxa', w: 120 }, right: { type: 'dxa', w: 120 } },
});

test('cellFormat: the MEASURED cell.ToJSON() shape is read -- start/end surface as left/right, margins/shading carried', () => {
  const r = runQuery(fakeApi([FULL]));
  assert.equal(r.error, undefined, JSON.stringify(r));
  const f = cellOf(r).cellFormat;
  assert.ok(f && typeof f === 'object', `cellFormat must be an object, got ${JSON.stringify(f)}`);
  assert.deepEqual(f.borders.left, { value: 'single', sz: 8, color: RED });
  assert.deepEqual(f.borders.right, { value: 'single', sz: 8, color: RED });
  assert.deepEqual(f.borders.bottom, { value: 'single', sz: 8, color: RED });
  assert.equal(f.borders.top.value, 'none');
  assert.deepEqual(f.shading, { val: 'clear', fill: GREEN });
  assert.deepEqual(f.margins, { top: { type: 'dxa', w: 120 }, right: { type: 'dxa', w: 120 }, bottom: { type: 'dxa', w: 120 }, left: { type: 'dxa', w: 120 } });
});

test('cellFormat: a cell with no cell-level properties reads ABSENT (null per field), not UNOBSERVABLE', () => {
  const f = cellOf(runQuery(fakeApi([JSON.stringify({ type: 'tableCellPr' })]))).cellFormat;
  assert.deepEqual(f.borders, { top: null, bottom: null, left: null, right: null });
  assert.equal(f.shading, null);
  assert.deepEqual(f.margins, { top: null, right: null, bottom: null, left: null });
});

test('cellFormat: only the edges the JSON carries are set -- the others stay null (per-cell edge identity)', () => {
  const f = cellOf(runQuery(fakeApi([JSON.stringify({ type: 'tableCellPr', tcBorders: { top: { value: 'single', sz: 12, space: 0, color: RED } } })]))).cellFormat;
  assert.equal(f.borders.top.sz, 12);
  assert.equal(f.borders.bottom, null); assert.equal(f.borders.left, null); assert.equal(f.borders.right, null);
});

test('NEG: no ToJSON on the cell -> a NAMED UNOBSERVABLE, never a guessed empty format', () => {
  const f = cellOf(runQuery(fakeApi([undefined]))).cellFormat;
  assert.equal(typeof f, 'string');
  assert.match(f, /^UNOBSERVABLE:no-such-getter/);
});

test('NEG: an unparsable ToJSON result -> a NAMED UNOBSERVABLE', () => {
  const f = cellOf(runQuery(fakeApi(['{not json']))).cellFormat;
  assert.equal(typeof f, 'string');
  assert.match(f, /^UNOBSERVABLE:/);
});

test('NEG: a throwing ToJSON on ONE cell does not take the neighbour cell or the table read down', () => {
  const r = runQuery(fakeApi([() => { throw new Error('boom'); }, FULL]));
  assert.equal(r.error, undefined, JSON.stringify(r));
  assert.match(cellOf(r, 0).cellFormat, /^UNOBSERVABLE:/);
  assert.equal(cellOf(r, 1).cellFormat.shading.fill.g, 153);
  assert.equal(cellOf(r, 0).text.length > 0, true, 'the cell text is still read');
});

test('CAP: beyond the cell budget the read is a NAMED UNOBSERVABLE (no unbounded ToJSON walk on a huge table)', () => {
  const many = Array.from({ length: 450 }, () => FULL);
  const r = runQuery(fakeApi(many));
  assert.equal(r.error, undefined, JSON.stringify(r));
  assert.equal(typeof cellOf(r, 0).cellFormat, 'object');
  assert.match(cellOf(r, 449).cellFormat, /^UNOBSERVABLE:cell-format-cap/);
});
