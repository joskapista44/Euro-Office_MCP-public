'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { propertyQuery, inflateTableDimensions } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #450 U2: the driver's per-TABLE dimensions read (row heights, cell widths, the column grid (U2 (b)), the layout), run through the property query itself in a vm -- the SAME discipline
 * docx-driver-cell-format-read-vm.test.cjs uses (never the fake driver). PUBLIC API only: every value comes from a public ToJSON() (row / cell / table); the fake editor has NO internal model
 * (a Table / Row / Cell property throws). What is LIVE-measured (GH #451 U1b): cell.ToJSON() ROOT is the cell property object { type 'tableCellPr', ... }. NOT measured: the keys of a row
 * height ({ type 'tableRowPr', trHeight { hRule, val } } is the CANDIDATE), of a cell width (tcW { type, w }), of the column grid (table.ToJSON().tblGrid, an array of millimetres -- the
 * SAME key the word /11 Bridge grid-sync handler's own readback already trusts) and of the layout (tblPr.tblLayout) -- those fail CLOSED (named UNOBSERVABLE) on a shape this reader does not
 * recognise, never read as ABSENT.
 */

const PROPERTY_QUERY = propertyQuery({ includeTableDimensions: true }); // the dimensions read is OPT-IN (request.includeTableDimensions)

const cellJson = tcW => JSON.stringify({ type: 'tableCellPr', ...(tcW ? { tcW } : {}) });
const dxa = w => ({ type: 'dxa', w });
const strict = obj => new Proxy(obj, { get(t, k) { if (typeof k === 'symbol' || k in t) return t[k]; if (['Table', 'Row', 'Cell', 'Pr'].includes(k)) throw new Error(`internal model access: ${k}`); return undefined; } });

/** rowSpecs: [{ height: <row.ToJSON() string | function | undefined>, cells: [<cell.ToJSON() string | function | undefined>] }]; tblJson: the table.ToJSON() string. */
function fakeApi({ rowSpecs, tblJson = JSON.stringify({ tblPr: {} }), touched = [] }) {
  const para = { GetClassType: () => 'paragraph', GetElementsCount: () => 0, GetText: () => 't', GetRange: () => ({ GetTextPr: () => null }), GetStyle: () => null, GetParaPr: () => null };
  const content = { GetElementsCount: () => 1, GetElement: () => para, GetText: () => 't' };
  const rows = rowSpecs.map(spec => {
    const cells = spec.cells.map(j => { const c = { GetContent: () => content }; if (j !== undefined) c.ToJSON = typeof j === 'function' ? j : () => j; return strict(c); });
    const row = { GetCellsCount: () => cells.length, GetCell: i => cells[i] };
    if (spec.height !== undefined) row.ToJSON = typeof spec.height === 'function' ? spec.height : () => spec.height;
    return strict(row);
  });
  const table = strict({ GetClassType: () => 'table', GetRowsCount: () => rows.length, GetRow: i => rows[i], ToJSON: typeof tblJson === 'function' ? tblJson : () => tblJson });
  const doc = {
    GetElementsCount: () => 1, GetElement: () => table,
    GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [],
    GetCurrentFootEndnote: () => null, GetAllTables: () => [table], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [],
  };
  return { GetDocument: () => doc, __touched: touched };
}
const runWith = (query, Api) => new vm.Script(`(function(Api){${query}})`).runInThisContext()(Api);
const runRaw = Api => runWith(PROPERTY_QUERY, Api);
const runQuery = Api => { const r = runRaw(Api); if (r && r.document) inflateTableDimensions(r.document); return r; };
const dimOf = result => result.document.tables[0].dimensions;

const ROW_ATLEAST_WORD = JSON.stringify({ type: 'tableRowPr', trHeight: { val: 900 } });
const ROW_EXACT = JSON.stringify({ type: 'tableRowPr', trHeight: { hRule: 'exact', val: 600 } });
const ROW_PLAIN = JSON.stringify({ type: 'tableRowPr' });
const good = () => fakeApi({
  rowSpecs: [
    { height: ROW_ATLEAST_WORD, cells: [cellJson(dxa(2000)), cellJson(dxa(3000)), cellJson(dxa(4000))] },
    { height: ROW_EXACT, cells: [cellJson(dxa(5000)), cellJson({ type: 'pct', w: 2500 })] },
    { height: ROW_PLAIN, cells: [cellJson(null)] },
  ],
  // GH #450 U2 (b): tblGrid is millimetres on the wire (the SAME unit the Bridge grid-sync handler's own readback converts) -- 35.277.../52.916.../70.555... mm round-trip to 2000/3000/4000 twips
  tblJson: JSON.stringify({ tblPr: { tblLayout: 'fixed' }, tblGrid: [2000 * 25.4 / 1440, 3000 * 25.4 / 1440, 4000 * 25.4 / 1440] }),
});

test('TRANSPORT: the RAW page result carries NO nested dimensions object -- only a JSON STRING; inflateTableDimensions restores table.dimensions and drops the string', () => {
  const t = runRaw(good()).document.tables[0];
  assert.equal(t.dimensions, undefined, 'a deep object must not cross the callCommand boundary');
  assert.equal(typeof t.dimensionsJson, 'string');
  const q = runQuery(good());
  assert.equal('dimensionsJson' in q.document.tables[0], false);
  assert.equal(typeof dimOf(q), 'object');
});

test('read: cell widths ({ type, w } kept as read, an absent tcW is null), row heights (an OMITTED hRule is atLeast, exact / auto kept, an absent trHeight is null), the layout', () => {
  const d = dimOf(runQuery(good()));
  assert.deepEqual(d.rows[0].cells, [{ width: dxa(2000) }, { width: dxa(3000) }, { width: dxa(4000) }]);
  assert.deepEqual(d.rows[1].cells, [{ width: dxa(5000) }, { width: { type: 'pct', w: 2500 } }]);
  assert.deepEqual(d.rows[2].cells, [{ width: null }]);
  assert.deepEqual(d.rows[0].height, { rule: 'atLeast', twips: 900 });
  assert.deepEqual(d.rows[1].height, { rule: 'exact', twips: 600 });
  assert.equal(d.rows[2].height, null);
  assert.equal(d.layout, 'fixed');
  // GH #450 U2 (b): the stored column grid, converted from millimetres to twips, +-1 twip tolerance via rounding
  assert.deepEqual(d.grid, [2000, 3000, 4000]);
});

test('PUBLIC ONLY: the read never touches the internal model -- the strict fake editor would throw on a Table / Row / Cell / Pr access', () => {
  const d = dimOf(runQuery(good()));
  assert.equal(typeof d, 'object', 'a read that tried an internal property would have named it UNOBSERVABLE (the throw is caught) -- no cell may be unobservable here');
  assert.ok(d.rows.every(r => !String(r.height).startsWith('UNOBSERVABLE') && r.cells.every(c => !String((c.width && c.width.type) === undefined ? c.width : '').startsWith('UNOBSERVABLE'))));
  assert.ok(Array.isArray(d.grid), 'GH #450 U2 (b): the grid read went through table.ToJSON() too, not an internal property');
});

test('read NEG: a row JSON of an UNRECOGNISED shape is NEVER read as absent -- a named UNOBSERVABLE (the row height read is a candidate, not measured)', () => {
  const mk = h => dimOf(runQuery(fakeApi({ rowSpecs: [{ height: h, cells: [cellJson(dxa(1))] }] }))).rows[0].height;
  assert.equal(mk(JSON.stringify({ something: 'else' })), 'UNOBSERVABLE:row-pr-shape');
  assert.equal(mk(JSON.stringify({ type: 'tableRowPr', trHeight: 'tall' })), 'UNOBSERVABLE:row-height-shape');
  assert.equal(mk(JSON.stringify({ type: 'tableRowPr', trHeight: { hRule: 'exact', val: 10.58 } })), 'UNOBSERVABLE:row-height-unit', 'a non-integer value is not twips');
  assert.equal(mk(JSON.stringify({ type: 'tableRowPr', trHeight: { hRule: 'weird', val: 5 } })), 'UNOBSERVABLE:row-height-rule');
  assert.equal(mk(undefined), 'UNOBSERVABLE:no-such-getter');
  assert.equal(mk(() => { throw new Error('boom'); }), 'UNOBSERVABLE:boom');
  assert.equal(mk(JSON.stringify(null)), 'UNOBSERVABLE:no-row-pr');
  assert.deepEqual(mk(JSON.stringify({ trPr: { trHeight: { hRule: 'atLeast', val: 5 } } })), { rule: 'atLeast', twips: 5 }, 'a nested trPr is also read');
});

test('read NEG: a cell JSON of another root / a malformed tcW / no ToJSON / a throwing ToJSON -- each a NAMED UNOBSERVABLE on that cell only; an unrecognised layout is named too', () => {
  const d = dimOf(runQuery(fakeApi({
    rowSpecs: [{ height: ROW_PLAIN, cells: [JSON.stringify({ shd: {} }), cellJson({ type: 'dxa', w: 'x' }), cellJson('wide'), undefined, () => { throw new Error('kaboom'); }, cellJson(dxa(7))] }],
    tblJson: JSON.stringify({ tblPr: { tblLayout: 'weird' } }),
  })));
  assert.deepEqual(d.rows[0].cells.map(c => c.width), ['UNOBSERVABLE:cell-pr-shape', 'UNOBSERVABLE:cell-width-shape', 'UNOBSERVABLE:cell-width-shape', 'UNOBSERVABLE:no-such-getter', 'UNOBSERVABLE:kaboom', dxa(7)]);
  assert.equal(d.layout, 'UNOBSERVABLE:layout-value');
  const mkLayout = j => dimOf(runQuery(fakeApi({ rowSpecs: [{ height: ROW_PLAIN, cells: [cellJson(dxa(1))] }], tblJson: j }))).layout;
  assert.equal(mkLayout(JSON.stringify({})), 'UNOBSERVABLE:no-tblPr');
  assert.equal(mkLayout(JSON.stringify({ tblPr: { tblLayout: { type: 'autofit' } } })), 'autofit');
  assert.equal(mkLayout(JSON.stringify({ tblPr: {} })), null, 'no tblLayout is a read ABSENT value');
});

test('read NEG: the stored grid (GH #450 U2 (b)) -- a malformed tblGrid entry/shape is a NAMED UNOBSERVABLE, an absent tblGrid is a read ABSENT null, a whole-table-json failure passes through unchanged', () => {
  const mkGrid = j => dimOf(runQuery(fakeApi({ rowSpecs: [{ height: ROW_PLAIN, cells: [cellJson(dxa(1))] }], tblJson: j }))).grid;
  assert.equal(mkGrid(JSON.stringify({ tblPr: {} })), null, 'no tblGrid is a read ABSENT value');
  assert.deepEqual(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [25.4, 50.8] })), [1440, 2880]);
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: 'nope' })), 'UNOBSERVABLE:grid-shape', 'not an array at all');
  // GH488 U11: 'x' fails even Number() coercion (NaN) -- still a named UNOBSERVABLE, now with the
  // raw entry's own type+value appended, so a live window can tell what shape actually arrived.
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [25.4, 'x'] })), 'UNOBSERVABLE:grid-value:string:x', 'a non-numeric entry, even after coercion');
  // GH488 U11 (zero LIVE finding): a NUMERIC string -- the suspected live /11 shape of
  // table.ToJSON().tblGrid -- now converts exactly like a number, the SAME coercion the Bridge's
  // own grid-sync readback (eoTableMmToTw(Number(stored[si]))) already uses on this same key.
  assert.deepEqual(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: ['25.4', '50.8'] })), [1440, 2880]);
  assert.deepEqual(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [25.4, '50.8'] })), [1440, 2880], 'a mixed number/numeric-string grid converts uniformly');
  // GH488 U13 (zero LIVE finding, two independent sources agreeing -- the bridge's own
  // publicGridFirst and the product verify path): the live /11's table.ToJSON().tblGrid entry is
  // { w, type: 'gridCol' }, and w is ALREADY twips, never millimetres -- no mm<->twips conversion.
  assert.deepEqual(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{ w: 1500, type: 'gridCol' }, { w: 1500, type: 'gridCol' }, { w: 1500, type: 'gridCol' }] })), [1500, 1500, 1500]);
  assert.deepEqual(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{ w: 2000, type: 'gridCol' }, 25.4] })), [2000, 1440], 'gridCol and the plain-mm shape may mix within one grid, each converted its own way');
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{ w: 'x', type: 'gridCol' }] })), 'UNOBSERVABLE:grid-value:object:{"w":"x","type":"gridCol"}:keys=["w","type"]', 'a non-numeric w on an otherwise gridCol-shaped entry is still a named UNOBSERVABLE, never a guessed value');
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{ type: 'gridCol' }] })), 'UNOBSERVABLE:grid-value:object:{"type":"gridCol"}:keys=["type"]', 'no w at all on a gridCol-shaped entry is still UNOBSERVABLE, not read as zero');
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{ w: 1500, type: 'other' }] })), 'UNOBSERVABLE:grid-value:object:{"w":1500,"type":"other"}:keys=["w","type"]', 'a type other than the MEASURED "gridCol" is never half-trusted, even with a plausible-looking w');
  // GH488 U12a (zero LIVE finding): an object entry's detail is now its OWN JSON.stringify
  // (bounded) PLUS its own key list, never the useless literal "[object Object]" String()
  // always gives -- diagnosis only, public ToJSON() only, no named field is read yet.
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{}] })), 'UNOBSERVABLE:grid-value:object:{}:keys=[]', 'an object entry is never coerced (Number({}) is NaN anyway, named explicitly, with its own shape and key list)');
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [{ w: 2000, u: 'mm100' }] })), 'UNOBSERVABLE:grid-value:object:{"w":2000,"u":"mm100"}:keys=["w","u"]', 'the object\'s own keys AND values reach the receipt, not just its type -- the next live window decides which key is real, nothing is read here');
  assert.equal(mkGrid(JSON.stringify({ tblPr: {}, tblGrid: [null] })), 'UNOBSERVABLE:grid-value:object:null', 'null is excluded from coercion -- Number(null) is 0, a silent wrong value this reader must not produce');
  const malformedRoot = dimOf(runQuery(fakeApi({ rowSpecs: [{ height: ROW_PLAIN, cells: [cellJson(dxa(1))] }], tblJson: JSON.stringify({ shd: {} }) })));
  assert.equal(malformedRoot.layout, 'UNOBSERVABLE:no-tblPr'); assert.equal(malformedRoot.grid, null, 'tblGrid does not live under tblPr, so a malformed tblPr alone does not block it');
  const throwingTbl = dimOf(runQuery(fakeApi({ rowSpecs: [{ height: ROW_PLAIN, cells: [cellJson(dxa(1))] }], tblJson: () => { throw new Error('tblboom'); } })));
  assert.equal(throwingTbl.layout, 'UNOBSERVABLE:tblboom'); assert.equal(throwingTbl.grid, 'UNOBSERVABLE:tblboom', 'a throwing table.ToJSON() names BOTH the layout and the grid read, from the SAME underlying failure');
});

test('read: the ToJSON walks are BOUNDED -- past the row budget a row height names the cap, never an unbounded walk', () => {
  const rowSpecs = Array.from({ length: 450 }, () => ({ height: ROW_PLAIN, cells: [cellJson(dxa(1))] }));
  const d = dimOf(runQuery(fakeApi({ rowSpecs })));
  assert.equal(d.rows.length, 450);
  assert.equal(d.rows[399].height, null);
  assert.equal(d.rows[400].height, 'UNOBSERVABLE:row-height-cap');
});

test('inflateTableDimensions: an unparseable string is NAMED, never dropped; a table without the string is untouched', () => {
  const doc = { tables: [{ rows: [], dimensionsJson: '{oops' }, { rows: [] }, { rows: [], dimensionsJson: JSON.stringify('UNOBSERVABLE:no-such-getter') }] };
  inflateTableDimensions(doc);
  assert.match(doc.tables[0].dimensions, /^UNOBSERVABLE:dimensions-json: /); assert.equal('dimensionsJson' in doc.tables[0], false);
  assert.equal('dimensions' in doc.tables[1], false);
  assert.equal(doc.tables[2].dimensions, 'UNOBSERVABLE:no-such-getter');
  assert.doesNotThrow(() => inflateTableDimensions(null));
});

test('OPT-IN: the default query reads NO dimensions; includeTableDimensions turns it on', () => {
  const off = runWith(propertyQuery(), good());
  assert.equal(off.document.tables[0].dimensionsJson, undefined);
  assert.equal(off.document.tables[0].dimensions, undefined);
  assert.equal(propertyQuery().includes('tblDimensionsOf'), false);
  assert.equal(typeof runWith(propertyQuery({ includeTableDimensions: true }), good()).document.tables[0].dimensionsJson, 'string');
});
