'use strict';

/**
 * GH #439 U3 (offline): the engine's ToJSON reads a STORED vertical align `top` of a SHAPE as `outside` (LIVE: maintainer's GH #440 round-9 probe, all three reference frames; center / bottom read correctly).
 * docx-shapes-read.cjs maps it back in ONE named function (liveVerticalAlignToStored) for the VERTICAL axis only; set_shape_position's verify sees the SAME (mapped) row and now judges the vertical align.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const { readShapesInto } = require('../../src/drivers/eurooffice/docx-shapes-read.cjs');

const ANCHOR = 'GH439U3 anchor';
const MM = 36000;

function liveRows(positionV, positionH = { relativeFrom: 'page', posOffset: 5 }) {
  const drawing = { GetClassType: () => 'shape', GetDocContent: () => ({ GetElement: () => ({ GetText: () => 'shape text\r\n' }) }), GetWidth: () => 40 * MM, GetHeight: () => 15 * MM,
    ToJSON: () => (typeof positionV === 'function' ? positionV() : JSON.stringify({ drawingType: 'anchor', wrapType: 'none', behindDoc: false, positionH, positionV })) };
  const para = (text, ds = []) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetAllDrawingObjects: () => ds });
  const doc = { GetAllShapes: () => [drawing], GetElementsCount: () => 2, GetElement: i => [para(ANCHOR), para('', [drawing])][i] };
  const info = {}; readShapesInto(doc, info);
  return info.shapes;
}

test('read: a vertical align the engine reads as `outside` is the STORED `top`, in every reference frame; center / bottom / an offset (no align) are untouched', () => {
  for (const rel of ['page', 'margin', 'paragraph']) {
    const r = liveRows({ relativeFrom: rel, align: 'outside' })[0];
    assert.equal(r.vAlign, 'top', `${rel}: outside -> top`); assert.equal(r.vRel, rel);
  }
  assert.equal(liveRows({ relativeFrom: 'page', align: 'center' })[0].vAlign, 'center');
  assert.equal(liveRows({ relativeFrom: 'page', align: 'bottom' })[0].vAlign, 'bottom');
  assert.equal(liveRows({ relativeFrom: 'page', align: 'top' })[0].vAlign, 'top', 'a value that is already top stays');
  const off = liveRows({ relativeFrom: 'page', posOffset: 1440000 })[0];
  assert.equal(off.vAlign, null); assert.equal(off.vOffset, 1440000);
});

test('read: ONLY the vertical axis is mapped -- a horizontal `outside` stays `outside`, an unrelated vertical value (`inside`) stays, and a failed ToJSON stays a NAMED gap on every field', () => {
  const r = liveRows({ relativeFrom: 'page', align: 'outside' }, { relativeFrom: 'page', align: 'outside' })[0];
  assert.equal(r.hAlign, 'outside'); assert.equal(r.vAlign, 'top');
  assert.equal(liveRows({ relativeFrom: 'page', align: 'inside' })[0].vAlign, 'inside');
  const bad = liveRows(() => { throw new Error('nope'); })[0];
  assert.match(String(bad.vAlign), /^UNOBSERVABLE:/); assert.match(String(bad.hAlign), /^UNOBSERVABLE:/);
});

// ---- the verify sees the SAME row ------------------------------------------------------------------

const obsOf = rows => ({ primary: normalizeInventory({ html: `<p>${ANCHOR}</p>`, document: { shapes: rows, charts: [] } }) });
const step = (vertical, horizontal = { relativeTo: 'page', offsetEmu: 1800000 }) => { const p = se.plan({ intent: 'set_shape_position', selector: { afterParagraph: ANCHOR }, horizontal, vertical }, 0); assert.equal(p.ok, true, p.detail); return p.operation; };

test('verify (set_shape_position): the vertical align is JUDGED on the mapped row -- a stored top that the engine reads as outside now PASSES, a wrong align / frame FAILS; the horizontal align stays unjudged (its alias is not measured)', () => {
  const after = obsOf(liveRows({ relativeFrom: 'page', align: 'outside' }, { relativeFrom: 'page', posOffset: 1800000 }));
  const before = obsOf(liveRows({ relativeFrom: 'page', posOffset: 1800000 }, { relativeFrom: 'page', posOffset: 1800000 }));
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', align: 'top' }), before, after).ok, true, 'top verified through the mapping');
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', align: 'center' }), before, after).ok, false, 'the stored top is not center');
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'margin', align: 'top' }), before, after).ok, false, 'the frame still has to match');
  const centerAfter = obsOf(liveRows({ relativeFrom: 'page', align: 'center' }, { relativeFrom: 'page', posOffset: 1800000 }));
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', align: 'center' }), before, centerAfter).ok, true);
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', align: 'bottom' }), before, centerAfter).ok, false);
  const hAfter = obsOf(liveRows({ relativeFrom: 'page', posOffset: 1 }, { relativeFrom: 'page', align: 'outside' }));
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', offsetEmu: 1 }, { relativeTo: 'page', align: 'left' }), before, hAfter).ok, true, 'a horizontal align is not judged on the read-back value');
});

test('verify (set_shape_position): the offset forms are unchanged -- an exact offset (within 1 EMU) passes, a wrong one fails', () => {
  const mk = vOff => obsOf(liveRows({ relativeFrom: 'page', posOffset: vOff }, { relativeFrom: 'page', posOffset: 1800000 }));
  const before = mk(0);
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', offsetEmu: 40 * MM }), before, mk(40 * MM)).ok, true);
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', offsetEmu: 40 * MM }), before, mk(40 * MM + 1)).ok, true);
  assert.equal(se.verifyPrimitive(step({ relativeTo: 'page', offsetEmu: 40 * MM }), before, mk(30 * MM)).ok, false);
});
