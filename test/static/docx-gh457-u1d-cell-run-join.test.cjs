'use strict';

/**
 * GH #457 U1d offline: the #452 table reader (src/server/docx-table-structure.cjs) joins the TEXT of adjacent RUNS of a cell paragraph, as the #456 body reader does since GH #457 U1c: a word split over runs (a bold part of a word, a soft hyphen element between runs) is ONE word, as the real
 * Euro Office / DS render draws it. Before this unit every run was joined with a space, so such a cell was UNPAIRED + TEXT_MISMATCH. The released structure of every cell whose runs carry their own spaces is unchanged (the capture's 11 tables read back identically).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const T = require('../../src/server/docx-table-structure.cjs');
const G = require('../../src/server/docx-table-render-geometry.cjs');

const run = t => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const cell = inner => `<w:tc><w:p>${inner}</w:p></w:tc>`;
const table = (...cells) => `<w:tbl><w:tr>${cells.join('')}</w:tr></w:tbl>`;
const text = (inner, extra = '') => T.readDocxTables(table(cell(inner)) + extra)[0].rows[0].cells[0].text;

test('a word split over RUNS is one word in the cell text; runs that carry their own spaces and paragraphs of a cell (joined with ONE space) are unchanged', () => {
  assert.equal(text(`${run('inter')}${run('na')}${run('tional ')}${run('word')}`), 'international word'); assert.equal(text(`${run('plain ')}${run('words')}`), 'plain words'); assert.equal(text(`${run('a')}${run(' b')}`), 'a b');
  const two = T.readDocxTables(`<w:tbl><w:tr><w:tc><w:p>${run('one')}</w:p><w:p>${run('two')}${run('three')}</w:p></w:tc></w:tr></w:tbl>`)[0].rows[0].cells[0]; assert.equal(two.text, 'one twothree');
});

test('what still SEPARATES words in a cell: a tab, a line break, the edge of a tracked change, a field character and a footnote reference; the soft hyphen ELEMENT between runs does not', () => {
  assert.equal(text(`${run('ab')}<w:r><w:tab/></w:r>${run('cd')}`), 'ab cd'); assert.equal(text(`${run('ab')}<w:r><w:br/></w:r>${run('cd')}`), 'ab cd');
  assert.equal(text(`${run('ab')}<w:ins w:id="1">${run('cd')}</w:ins>${run('ef')}`), 'ab cd ef'); assert.equal(text(`${run('ab')}<w:del w:id="2"><w:r><w:delText>xx</w:delText></w:r></w:del>${run('ef')}`), 'ab ef');
  assert.equal(text(`${run('ab')}<w:r><w:fldChar w:fldCharType="begin"/></w:r>${run('7')}<w:r><w:fldChar w:fldCharType="end"/></w:r>${run('cd')}`), 'ab 7 cd'); assert.equal(text(`${run('ab')}<w:r><w:footnoteReference w:id="1"/></w:r>${run('cd')}`), 'ab cd');
  assert.equal(text(`${run('inter')}<w:r><w:softHyphen/></w:r>${run('national')}`), 'international');
});

test('the structure is otherwise unchanged: the transient fields do not leak (no `cur` / `parts` on a cell), a nested table keeps its own cells and the holder its own paragraphs', () => {
  const t = T.readDocxTables(`<w:tbl><w:tr><w:tc><w:p>${run('hold')}${run('er')}</w:p><w:tbl><w:tr><w:tc><w:p>${run('in')}${run('ner')}</w:p></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl>`)[0];
  const c = t.rows[0].cells[0]; assert.deepEqual(Object.keys(c).sort(), ['cell', 'gridCol', 'gridSpan', 'nested', 'text', 'vMerge']); assert.equal(c.text, 'holder'); assert.equal(c.nested[0].rows[0].cells[0].text, 'inner'); assert.equal(T.fullText(c), 'holder inner');
});

test('PAIRING: a cell whose word is split over runs pairs with the render cell that draws it as ONE word (UNPAIRED + TEXT_MISMATCH before); a render that draws the pieces as consecutive words pairs through the U1c character-split rule (named), a different text does not pair', () => {
  const dt = T.readDocxTables(table(cell(`${run('inter')}${run('na')}${run('tional')}`), cell(run('x'))));
  const rc = (id, c0, ts, x0) => ({ id, r0: 0, c0, rowSpan: 1, colSpan: 1, bboxPt: [x0, 90, x0 + 100, 110], textLines: 1, words: ts.map(t => ({ text: t, bboxPt: [x0, 90, x0 + 30, 100] })) });
  const rt = ts => ({ id: 'p1-t0', source: 'RULED', rows: 1, cols: 2, confidence: 'HIGH', flags: [], bboxPt: [72, 90, 272, 110], colBoundaries: [{ ptX: 72 }, { ptX: 172 }, { ptX: 272 }], cells: [rc('a', 0, ts, 72), rc('b', 1, ['x'], 172)] });
  const pair = ts => G.pairDocxTables({ docxTables: dt, renderPages: [{ page: 1, tables: [rt(ts)], textColumns: [] }] }).tables[0];
  assert.equal(pair(['international']).status, 'PAIRED'); assert.deepEqual(pair(['international']).flags, []); const pieces = pair(['inter', 'na', 'tional']); assert.equal(pieces.status, 'PAIRED'); assert.deepEqual(pieces.flags, ['CELL_TOKEN_SPLIT_ACROSS_LINES']); assert.equal(pair(['inter', 'xx']).status, 'UNPAIRED');
});
