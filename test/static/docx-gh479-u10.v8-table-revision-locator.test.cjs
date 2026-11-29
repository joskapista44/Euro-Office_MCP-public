'use strict';
// GH #479 U10 v8: a pending change inside a table (the table's own id, or a CELL paragraph's id) is placed on that table's block, so it stops reading as an
// unlocated change (`reviewed-element-position-unprovable`) -- it neither blocks a clean target elsewhere nor hides from a target in the table itself.
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { PROPERTY_QUERY } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory, trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const cell = t => ({ text: t, paragraphs: 1, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const GRID = [['A1', 'B1'], ['A2', 'B2']];
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
const rev = (type, el, i = 0) => ({ type, author: 'A', date: 1000 + i, reviewedElement: el, value: type === 'TextAdd' ? `v${i}` : '', authorSeq: i });
// block 0 = 'intro' (id pi), block 1 = the table, block 2 = 'tail' (id pt)
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TBL', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }];
const CELLS = [{ tableIndex: 0, row: 0, col: 0, id: 'c00' }, { tableIndex: 0, row: 0, col: 1, id: 'c01' }, { tableIndex: 0, row: 1, col: 0, id: 'c10' }, { tableIndex: 0, row: 1, col: 1, id: 'c11' }];
const primaryFor = (rows, over = {}) => normalizeInventory({
  html: `<p>intro</p>${htmlOf(GRID)}<p>tail</p>`,
  document: { tables: [{ rows: GRID.map(r => r.map(cell)), gridCalc: null, format: {} }], trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, topLevelIds: TOP, tableCellIds: CELLS, protection: PROT, shapes: [], charts: [], images: [], ...over },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const changesOf = p => trackedChangesListOf(p.document, p.blocks).changes;

test('a cell-paragraph change (ParaPr / ParaAdd / an insertion) is placed on the table block, with its cell; the inventory carries the cell ids', () => {
  const p = primaryFor([rev('ParaPr', 'c01', 0), rev('ParaAdd', 'c10', 1), rev('TextAdd', 'c11', 2)]);
  assert.equal(p.document.tableCellIds.length, 4);
  const ch = changesOf(p);
  assert.deepEqual(ch.map(c => c.object && c.object.blockIndex), [1, 1, 1], JSON.stringify(ch.map(c => [c.type, c.unresolvedReason])));
});

test('a table-level change (the table\'s own id) is placed on the table block', () => {
  const ch = changesOf(primaryFor([rev('TablePr', 'TBL')]));
  assert.equal(ch[0].object.blockIndex, 1);
});

test('NEG. CONTROLS: an id no cell carries, an id two cells carry, and a document whose cell ids were not read all stay UNPLACED, named', () => {
  assert.equal(changesOf(primaryFor([rev('ParaPr', 'nowhere')]))[0].object, null);
  const dup = changesOf(primaryFor([rev('ParaPr', 'dup')], { tableCellIds: [{ tableIndex: 0, row: 0, col: 0, id: 'dup' }, { tableIndex: 0, row: 0, col: 1, id: 'dup' }] }));
  assert.equal(dup[0].object, null);
  const unread = changesOf(primaryFor([rev('ParaPr', 'c01')], { tableCellIds: undefined }));
  assert.equal(unread[0].object, null);
  assert.equal(unread[0].unresolvedReason !== undefined, true);
});

test('a table ordinal with no table block is not placed (never a guess)', () => {
  const ch = changesOf(primaryFor([rev('ParaPr', 'far')], { tableCellIds: [{ tableIndex: 3, row: 0, col: 0, id: 'far' }] }));
  assert.equal(ch[0].object, null);
});

test('through the gates: a change in a cell no longer blocks a clean target elsewhere, and DOES refuse a write on the table itself', () => {
  const p = primaryFor([rev('ParaPr', 'c01', 0), rev('ParaAdd', 'c10', 1)]);
  const delImage = planOperations({ steps: [{ intent: 'delete_image', selector: { index: 0 } }] }).operations[0];
  const withImage = { ...p, document: { ...p.document, images: [{ index: 0, paragraph: 'tail', placement: 'inline', wrap: 'none', widthEmu: 1, heightEmu: 1 }] } };
  const clean = docxAdapter.classifyOperation(withImage, delImage);
  assert.notEqual(clean.evidence && clean.evidence.reason, 'pending-revision-location-unproven', JSON.stringify(clean.evidence));
  const tableOp = planOperations({ steps: [{ intent: 'replace_table_cell', selector: { tableCell: { text: 'A1', tableAnchor: 'B2' } }, text: 'X' }] }).operations[0];
  const r = docxAdapter.classifyOperation(p, tableOp);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'target-in-pending-change');
  assert.deepEqual(r.evidence.hostBlockIndexes, [1]);
});

// ---- the driver capture, run in a vm against a fake Api -----------------------------------------------------------------------------
const runQuery = Api => new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()(Api);
const para = id => ({ GetClassType: () => 'paragraph', GetInternalId: () => id, GetText: () => '' });
const content = ids => ({ GetElementsCount: () => ids.length, GetElement: i => para(ids[i]) });
const fakeTable = (id, grid) => ({
  GetClassType: () => 'table', GetInternalId: () => id,
  GetRowsCount: () => grid.length,
  GetRow: r => ({ GetCellsCount: () => grid[r].length, GetCell: c => ({ GetContent: () => content(grid[r][c]) }) }),
});
const fakeApi = elements => ({ GetDocument: () => ({
  GetElementsCount: () => elements.length, GetElement: i => elements[i],
  GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null,
  GetAllTables: () => [], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [],
}) });

test('driver capture (vm): the cell paragraph ids of every top-level table, by table ordinal / row / column, a second table counted separately', () => {
  const result = runQuery(fakeApi([para('p0'), fakeTable('T0', [[['a'], ['b', 'b2']], [['c'], ['d']]]), fakeTable('T1', [[['e']]])]));
  assert.equal(result.error, undefined, JSON.stringify(result));
  assert.deepEqual(result.document.tableCellIds, [
    { tableIndex: 0, row: 0, col: 0, id: 'a' }, { tableIndex: 0, row: 0, col: 1, id: 'b' }, { tableIndex: 0, row: 0, col: 1, id: 'b2' },
    { tableIndex: 0, row: 1, col: 0, id: 'c' }, { tableIndex: 0, row: 1, col: 1, id: 'd' }, { tableIndex: 1, row: 0, col: 0, id: 'e' },
  ]);
});

test('driver capture (vm), NEG. CONTROLS: no table -> an empty list; a walk that throws leaves the field ABSENT (unread), not empty, and the rest of the read survives', () => {
  const none = runQuery(fakeApi([para('p0')]));
  assert.deepEqual(none.document.tableCellIds, []);
  const broken = { GetClassType: () => 'table', GetInternalId: () => 'TB', GetRowsCount: () => { throw new Error('boom'); } };
  const r = runQuery(fakeApi([para('p0'), broken]));
  assert.equal(r.error, undefined, JSON.stringify(r));
  assert.equal('tableCellIds' in r.document, false);
  assert.equal(r.document.topLevelIds.length, 2, 'the top-level capture is unaffected');
});

test('NEG. CONTROL: when the engine\'s top-level table count differs from the inventory\'s table blocks the cell id is NOT placed (the ordinal would name the wrong table)', () => {
  const top = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TBL', classType: 'table' }, { index: 2, id: 'TBL2', classType: 'table' }];
  const ch = changesOf(primaryFor([rev('ParaPr', 'c01')], { topLevelIds: top }));
  assert.equal(ch[0].object, null);
});
