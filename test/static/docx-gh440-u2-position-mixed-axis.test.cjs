'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { classify, verifyPrimitive, resolve, preDispatchCheck, wholeTaskChecks } = require('../../src/adapters/docx/families/image.cjs');

/**
 * GH #440 U2 kor2 (a maintainer's LIVE finding #ref): a PROD run's "mixed" round
 * (horizontal column+offsetEmu, vertical margin+align) wrote and saved the CORRECT value (a maintainer's
 * own stored-XML read confirmed it), yet the receipt came back ok:false -- the harness itself did
 * not capture the full receipt, so the exact failing layer could not be named at the time.
 *
 * INVESTIGATION (offline, this card): a maintainer's own hypothesis was that classify()/verifyPrimitive()
 * might compare both axes AS IF they were the same form (both-offset or both-align), or read the
 * wrong one of vAlign/vOffset for a mixed row. Reproduced OFFLINE, hand-built rows matching
 * a maintainer's exact reported before/after state (seed: page+paragraph offset both axes; write: column+
 * offsetEmu horizontal, margin+align vertical; after: hRel:'column', hOffset:180000, vRel:
 * 'margin', vAlign:'top', hAlign:null, vOffset:null -- exactly as the stored XML read back):
 * classify() on the BEFORE row -> APPLY; classify() on the AFTER row -> SATISFIED; verifyPrimitive
 * -> ok:true. The pure comparison logic (positionMatches: each axis checked INDEPENDENTLY by
 * whether THAT axis's own op.hAlign/op.vAlign is null, never assuming both axes share one form)
 * is CORRECT for this exact scenario -- this file locks that in, both directions (H offset + V
 * align, AND H align + V offset), so it can never regress silently.
 *
 * WHAT THIS DOES NOT SETTLE (NEM-MÉRT, offline cannot reach it): whether the prod receipt_ok:false
 * came from a genuinely different in-session engine read (a timing/state discrepancy between the
 * IMMEDIATE post-write ToJSON() inside the SAME callCommand and the state after an actual save +
 * reopen -- a maintainer's own measurement shows the LATTER was correct) -- that requires a LIVE
 * diagnostic, which is why the harness (this same patch) now captures the FULL raw receipt on
 * every round, not just a derived boolean.
 */

const FLOATING_BASE = Object.freeze({
  index: 0, part: 'body', alt: null, title: null, placement: 'floating', wrap: 'square',
  widthEmu: 1143000, heightEmu: 914400, behindDoc: false,
  distT: null, distB: null, distL: null, distR: null,
  paragraph: 'mixed-axis host', paragraphIndex: null,
});
const row = over => Object.freeze({ ...FLOATING_BASE, ...over });
const primaryOf = r => Object.freeze({ document: { images: [r] }, blocks: [] });
const SELECTOR = Object.freeze({ paragraph: 'mixed-axis host', ordinal: 1 });

test('classify + verifyPrimitive: H offset + V align, APPLY then SATISFIED -- the two axes compared independently', () => {
  const before = row({ hRel: 'page', hAlign: null, hOffset: 70000, vRel: 'paragraph', vAlign: null, vOffset: 70000 });
  const after = row({ hRel: 'column', hAlign: null, hOffset: 180000, vRel: 'margin', vAlign: 'top', vOffset: null });
  const op = { id: 's0', intent: 'set_image_position', selector: SELECTOR, hRel: 'column', hAlign: null, hOffsetEmu: 180000, vRel: 'margin', vAlign: 'top', vOffsetEmu: null };

  const c1 = classify(primaryOf(before), op);
  assert.equal(c1.state, 'APPLY', JSON.stringify(c1));
  const c2 = classify(primaryOf(after), op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));

  const v = verifyPrimitive(op, { primary: primaryOf(before) }, { primary: primaryOf(after) });
  assert.equal(v.ok, true, JSON.stringify(v));

  const r = resolve(primaryOf(before), SELECTOR, { operation: op });
  assert.equal(r.ok, true);
  assert.equal(preDispatchCheck(op, r.target).ok, true);
  const checks = wholeTaskChecks(op, { primary: primaryOf(after) });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true, JSON.stringify(checks));
});

test('classify + verifyPrimitive: H align + V offset (the MIRROR mixed shape), APPLY then SATISFIED', () => {
  const before = row({ hRel: 'page', hAlign: null, hOffset: 70000, vRel: 'paragraph', vAlign: null, vOffset: 70000 });
  const after = row({ hRel: 'margin', hAlign: 'left', hOffset: null, vRel: 'page', vAlign: null, vOffset: 95000 });
  const op = { id: 's0', intent: 'set_image_position', selector: SELECTOR, hRel: 'margin', hAlign: 'left', hOffsetEmu: null, vRel: 'page', vAlign: null, vOffsetEmu: 95000 };

  const c1 = classify(primaryOf(before), op);
  assert.equal(c1.state, 'APPLY', JSON.stringify(c1));
  const c2 = classify(primaryOf(after), op);
  assert.equal(c2.state, 'SATISFIED', JSON.stringify(c2));

  const v = verifyPrimitive(op, { primary: primaryOf(before) }, { primary: primaryOf(after) });
  assert.equal(v.ok, true, JSON.stringify(v));
});

test('RED CONTROL: a mixed-shape AFTER row with the WRONG axis value is never SATISFIED / never ok', () => {
  const before = row({ hRel: 'page', hAlign: null, hOffset: 70000, vRel: 'paragraph', vAlign: null, vOffset: 70000 });
  // the vertical axis landed at a DIFFERENT offset than requested -- a genuine mismatch, not the prod finding
  const wrongAfter = row({ hRel: 'column', hAlign: null, hOffset: 180000, vRel: 'margin', vAlign: 'bottom', vOffset: null });
  const op = { id: 's0', intent: 'set_image_position', selector: SELECTOR, hRel: 'column', hAlign: null, hOffsetEmu: 180000, vRel: 'margin', vAlign: 'top', vOffsetEmu: null };

  const c = classify(primaryOf(wrongAfter), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c)); // not SATISFIED -- the align value differs
  const v = verifyPrimitive(op, { primary: primaryOf(before) }, { primary: primaryOf(wrongAfter) });
  assert.equal(v.ok, false, JSON.stringify(v));
});

test('a still-inline row refuses set_image_position NAMED, never a mixed-axis comparison attempt', () => {
  const inlineRow = row({ placement: 'inline', wrap: 'none', hRel: null, hAlign: null, hOffset: null, vRel: null, vAlign: null, vOffset: null });
  const op = { id: 's0', intent: 'set_image_position', selector: SELECTOR, hRel: 'column', hAlign: null, hOffsetEmu: 180000, vRel: 'margin', vAlign: 'top', vOffsetEmu: null };
  const c = classify(primaryOf(inlineRow), op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'image-position-requires-floating-source', JSON.stringify(c));
});
