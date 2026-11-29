'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { PROPERTY_QUERY, inflateCellFormats } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { FORMATS, cellFormatProjection } = require('../../src/server/read-tools.cjs');
const tcf = require('../../src/adapters/docx/families/table-cell-format.cjs');

/**
 * GH #451 U3: read_tables carries a per-cell `cellFormat` (ADDITIVE, next to text / format / paraFormats), in the SAME vocabulary format_table_cell WRITES:
 * borders per edge { style:'single', size, color:'#RRGGBB' } | { style:'none' } | null, shading '#RRGGBB' | null, margins per edge in twips | null.
 * The REAL PROPERTY_QUERY runs in a vm against a scripted cell.ToJSON() (the measured root shape, GH #451 U1b), then the driver's own inflation, the inventory and the product
 * projection -- the whole read path, never a hand-built inventory.
 */

const RED = { auto: false, r: 204, g: 0, b: 0 };
const GREEN = { auto: false, r: 0, g: 153, b: 76 };
const AUTO = { auto: true, r: 0, g: 0, b: 0 };
const FULL = JSON.stringify({
  type: 'tableCellPr',
  shd: { val: 'clear', color: AUTO, fill: GREEN },
  tcBorders: { top: { value: 'single', sz: 8, space: 0, color: RED }, bottom: { value: 'none', sz: 0, space: 0, color: AUTO }, start: { value: 'single', sz: 4, space: 0, color: GREEN }, end: { value: 'single', sz: 16, space: 0, color: RED } },
  tcMar: { top: { type: 'dxa', w: 40 }, bottom: { type: 'dxa', w: 60 }, left: { type: 'dxa', w: 70 }, right: { type: 'dxa', w: 50 } },
});

function fakeApi(cellJsons) {
  const para = { GetClassType: () => 'paragraph', GetElementsCount: () => 0, GetText: () => 'cell text', GetRange: () => ({ GetTextPr: () => null }), GetStyle: () => null, GetParaPr: () => null };
  const content = { GetElementsCount: () => 1, GetElement: () => para, GetText: () => 'cell text' };
  const cells = cellJsons.map(j => { const cell = { GetContent: () => content }; if (j !== undefined) cell.ToJSON = typeof j === 'function' ? j : () => j; return cell; });
  const table = { GetClassType: () => 'table', GetRowsCount: () => 1, GetRow: () => ({ GetCellsCount: () => cells.length, GetCell: i => cells[i] }), Table: {}, ToJSON: () => JSON.stringify({ tblPr: { tblBorders: {}, tblCellMar: {} } }) };
  const doc = { GetElementsCount: () => 1, GetElement: () => table, GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null, GetAllTables: () => [table], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [] };
  return { GetDocument: () => doc };
}
// the PAGE result exactly as the callback carries it (JSON round trip), then the driver's inflation, the inventory, the product projection
const readTables = cellJsons => {
  const raw = JSON.parse(JSON.stringify(new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()(fakeApi(cellJsons))));
  inflateCellFormats(raw.document);
  return FORMATS.docx.project(normalizeInventory({ html: '<p>x</p>', paragraphs: raw.paragraphs, document: raw.document }), { operation: 'read_tables' });
};
const cellFmt = (r, c = 0) => r.tables[0].rows[0][c].cellFormat;

test('read_tables: a formatted cell reads in the WRITE vocabulary (single/none borders, #RRGGBB shading, twip margins); the table stays readable (the U2 read regression)', () => {
  const r = readTables([FULL]);
  assert.ok(Array.isArray(r.tables) && r.tables.length === 1, JSON.stringify(r).slice(0, 200));
  assert.deepEqual(cellFmt(r), {
    borders: { top: { style: 'single', size: 8, color: '#CC0000' }, right: { style: 'single', size: 16, color: '#CC0000' }, bottom: { style: 'none' }, left: { style: 'single', size: 4, color: '#00994C' } },
    shading: '#00994C',
    margins: { top: 40, right: 50, bottom: 60, left: 70 },
  });
  assert.equal(r.tables[0].rows[0][0].text, 'cell text');
});

test('read_tables: ROUND TRIP -- what format_table_cell wants equals what read_tables reads (the planner\'s own values, mapped back)', () => {
  const op = tcf.plan({ intent: 'format_table_cell', selector: { tableCell: { text: 'cell text' } }, borders: { top: { style: 'single', size: 8, color: '#CC0000' }, bottom: { style: 'none' } }, shading: '#00994C', margins: { top: 40, right: 50, bottom: 60, left: 70 } }, 0).operation;
  const read = cellFmt(readTables([FULL]));
  assert.deepEqual(read.borders.top, { style: 'single', size: 8, color: '#CC0000' });
  assert.deepEqual(read.borders.bottom, { style: 'none' });
  assert.equal(read.shading, '#00994C');
  assert.deepEqual(read.margins, { top: op.fields.margins.top, right: op.fields.margins.right, bottom: op.fields.margins.bottom, left: op.fields.margins.left });
});

test('read_tables: an unformatted cell reads all-null (a measured ABSENCE), not unobservable; an unread format is null; a cell without ToJSON is a NAMED unobservable', () => {
  const r = readTables([JSON.stringify({ type: 'tableCellPr' }), undefined]);
  assert.deepEqual(cellFmt(r, 0), { borders: { top: null, right: null, bottom: null, left: null }, shading: null, margins: { top: null, right: null, bottom: null, left: null } });
  assert.equal(cellFmt(r, 1), 'UNOBSERVABLE:no-such-getter');
});

test('read_tables: BACKWARD COMPATIBLE -- text / simple / format / paraFormats are unchanged and cellFormat is the only new cell key', () => {
  const c = readTables([FULL]).tables[0].rows[0][0];
  assert.deepEqual(Object.keys(c).sort(), ['cellFormat', 'format', 'merge', 'paraFormats', 'simple', 'text']);
});

test('cellFormatProjection: values the vocabulary cannot carry stay NAMED, never coerced; a per-field unobservable passes through; NEG a malformed value is named', () => {
  const p = cellFormatProjection({
    borders: { top: { value: 'single', sz: 8, color: AUTO }, bottom: { value: 'double', sz: 6, color: RED }, left: 'UNOBSERVABLE:boom', right: null },
    shading: { val: 'pct25', fill: GREEN },
    margins: { top: { type: 'pct', w: 5 }, right: null, bottom: 'UNOBSERVABLE:x', left: { type: 'dxa', w: 0 } },
  });
  assert.deepEqual(p.borders.top, { style: 'single', size: 8, color: 'auto' });
  assert.deepEqual(p.borders.bottom, { style: 'double', size: 6, color: '#CC0000' });
  assert.equal(p.borders.left, 'UNOBSERVABLE:boom'); assert.equal(p.borders.right, null);
  assert.deepEqual(p.shading, { pattern: 'pct25', fill: '#00994C' });
  assert.deepEqual(p.margins, { top: { type: 'pct', w: 5 }, right: null, bottom: 'UNOBSERVABLE:x', left: 0 });
  assert.equal(cellFormatProjection(null), null);
  assert.equal(cellFormatProjection('UNOBSERVABLE:cell-format-cap'), 'UNOBSERVABLE:cell-format-cap');
  assert.equal(cellFormatProjection({ nope: 1 }), 'UNOBSERVABLE:cell-format-malformed');
  assert.equal(cellFormatProjection({ borders: { top: { value: 'single', sz: 4, color: { auto: false, r: 300, g: 0, b: 0 } } }, shading: null, margins: {} }).borders.top.color, 'UNOBSERVABLE:cell-colour-malformed');
});
