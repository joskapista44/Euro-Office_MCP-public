'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

/** GH #451 U2: the driver's per-cell `cellFormat` survives normalizeInventory (frozen, shape-checked); anything not a measured shape is a NAMED UNOBSERVABLE / null, never invented. */

const RED = { auto: false, r: 204, g: 0, b: 0 };
const GOOD = {
  borders: { top: null, bottom: { value: 'single', sz: 8, color: RED }, left: { value: 'single', sz: 8, color: RED }, right: null },
  shading: { val: 'clear', fill: { auto: false, r: 0, g: 153, b: 76 } },
  margins: { top: { type: 'dxa', w: 120 }, right: null, bottom: null, left: { type: 'dxa', w: 120 } },
};
const inv = cellFormat => normalizeInventory({
  html: '<table><tr><td>one</td></tr></table>',
  document: { tables: [{ rows: [[{ text: 'one', paragraphs: 1, simple: true, format: {}, ...(cellFormat === undefined ? {} : { cellFormat }) }]], gridCalc: null, format: {} }] },
});
const cellOf = i => i.document.tables[0].rows[0][0];

test('cellFormat: a measured shape is carried and frozen', () => {
  const c = cellOf(inv(GOOD));
  assert.deepEqual(c.cellFormat, GOOD);
  assert.ok(Object.isFrozen(c.cellFormat) && Object.isFrozen(c.cellFormat.borders) && Object.isFrozen(c.cellFormat.margins));
});

test('cellFormat: a NAMED UNOBSERVABLE string for the whole cell is carried as-is', () => {
  assert.equal(cellOf(inv('UNOBSERVABLE:cell-format-cap')).cellFormat, 'UNOBSERVABLE:cell-format-cap');
});

test('cellFormat: an unread field (absent) is null -- never a default empty format', () => {
  assert.equal(cellOf(inv(undefined)).cellFormat, null);
});

test('NEG: a malformed cellFormat (wrong type) is NAMED, not trusted', () => {
  for (const bad of [42, [], { borders: 'x' }, { borders: {}, shading: 5, margins: {} }]) {
    const f = cellOf(inv(bad)).cellFormat;
    assert.equal(typeof f, 'string', JSON.stringify(bad));
    assert.match(f, /^UNOBSERVABLE:/);
  }
});

test('per-field UNOBSERVABLE strings (a ToJSON sub-read that threw) survive', () => {
  const f = cellOf(inv({ ...GOOD, shading: 'UNOBSERVABLE:boom' })).cellFormat;
  assert.equal(f.shading, 'UNOBSERVABLE:boom');
  assert.deepEqual(f.borders, GOOD.borders);
});
