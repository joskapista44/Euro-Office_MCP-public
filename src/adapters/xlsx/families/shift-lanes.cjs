'use strict';

/**
 * R3c: the lane read-back the two shift families share -- structure.cjs (insert / delete rows and columns) and
 * delete-cells.cjs (delete cells, shifting up / left) -- which carried byte-identical copies: a cell address's row and
 * column, one sheet's cells, and where a mark's value (the step's anchor or witness) is now: every literal cell in its
 * column (a rows shift) or row (a columns shift).
 */

const { colNum } = require('../a1.cjs');
const { key } = require('../inventory.cjs');

const rowOf = a => Number(/\d+$/.exec(a)[0]);
const colOf = a => colNum(/^[A-Z]+/.exec(a)[0]);
const cellsOfSheet = (p, sheet) => Object.entries(p.cells).filter(([k]) => k.startsWith(key(sheet, ''))).map(([k, c]) => [k.slice(key(sheet, '').length), c]);
/** Where a mark's value (the anchor, the witness) is now: every literal cell in its column (shift 'up') / row ('left'). */
function laneHits(p, op, mark) {
  const rows = op.shift.axis === 'rows';
  return cellsOfSheet(p, op.shift.sheet).filter(([a, c]) => c.f === '' && String(c.v) === mark.value && (rows ? colOf(a) === mark.lane : rowOf(a) === mark.lane)).map(([a]) => (rows ? rowOf(a) : colOf(a)));
}
const anchorHits = (p, op) => laneHits(p, op, op.anchor);

module.exports = { rowOf, colOf, cellsOfSheet, laneHits, anchorHits };
