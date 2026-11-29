'use strict';

/**
 * GH #466 U1-G9c (offline): set_z_order kind:'image' resolves its image through image.cjs targetRow (z-order.cjs targetRowFor), so the part-less ambiguity refusal of G9 / G9b covers it too -- ONE shared check, named on the
 * z-order family's OWN evidence path: image-selector-ambiguous-across-parts + parts / matchCount / hint (selector.index -- set_z_order takes no `part`) in failure.evidence, before any dispatch. One part only = today's resolution,
 * {index} is not part-less, kind:'shape' is untouched.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const z = require('../../src/adapters/docx/families/z-order.cjs');
const image = require('../../src/adapters/docx/families/image.cjs');
const W = require('../../src/server/write-tools.cjs');

const row = (index, part, paragraph = 'HDRA section one') => ({ index, part, paragraph, placement: 'floating', widthEmu: 10 + index, heightEmu: 20 + index });
const P = { document: { images: [row(0, 'body'), row(1, 'header:0:default'), row(2, 'header:1:default'), row(3, 'footer:0:default'), row(4, 'body', 'ONLY IN THE BODY')], sections: [{}, {}] } };
const ENR = { zOrder: { reconciled: true, imageByIndex: { 0: 5, 1: 6, 2: 7, 3: 8, 4: 9 }, shapeByIndex: {} } };
const op = (selector, extra = {}) => { const r = z.plan({ intent: 'set_z_order', kind: 'image', to: 'front', selector, ...extra }, 0); assert.equal(r.ok, true, r.detail); return r.operation; };
const failureOf = evidence => W.mapExecutionResult({ ok: false, execution: { appliedOperations: [{ operationId: 's0', status: 'FAILED', evidence: { stage: 'classification', state: 'FAIL_CLOSED', evidence } }] } }, { fileId: '1', task: { id: 't' } }, 'docx_execute_task').operations[0].failure;

for (const to of ['front', 'back']) {
  test(`set_z_order kind:image to:${to}: the part-less paragraph selector matching several parts is refused by name -- parts + matchCount + selector.index hint on the MAPPED receipt`, () => {
    const c = z.classify(P, op({ paragraph: 'HDRA section one' }, { to }), { enrichment: ENR });
    assert.equal(c.state, 'FAIL_CLOSED'); assert.equal(c.evidence.reason, 'image-selector-ambiguous-across-parts', 'the reason is the image family\'s own, not a z-order-image-image-... concatenation');
    const f = failureOf(c.evidence);
    assert.equal(f.stage, 'CLASSIFICATION'); assert.equal(f.reason, 'image-selector-ambiguous-across-parts');
    assert.deepEqual(f.evidence.parts.slice().sort(), ['body', 'footer:0:default', 'header:0:default', 'header:1:default']); assert.equal(f.evidence.matchCount, 4);
    assert.match(f.evidence.hint, /selector\.index/); assert.doesNotMatch(f.evidence.hint, /selector\.part/, 'set_z_order takes no `part`: the hint names the way that EXISTS');
    // resolve() (the executor's own call) refuses with the named ambiguity, never a first-hit target
    const r = z.resolve(P, op({ paragraph: 'HDRA section one' }, { to }).selector, { operation: op({ paragraph: 'HDRA section one' }, { to }), enrichment: ENR });
    assert.deepEqual([r.ok, r.ambiguity], [false, 'IMAGE_SELECTOR_AMBIGUOUS_ACROSS_PARTS']);
  });
}

test('one part only: today\'s resolution and classification; an {index} selector is not part-less; the verify path names an ambiguous BEFORE instead of picking a first hit', () => {
  const one = z.classify(P, op({ paragraph: 'ONLY IN THE BODY' }), { enrichment: ENR });
  assert.notEqual(one.state, 'FAIL_CLOSED', JSON.stringify(one)); assert.equal(one.state, 'SATISFIED', 'index 4 already holds the highest relativeHeight (9) -> the family\'s own SATISFIED, unchanged');
  const lower = z.classify(P, op({ paragraph: 'ONLY IN THE BODY' }), { enrichment: { zOrder: { ...ENR.zOrder, imageByIndex: { 0: 5, 1: 6, 2: 7, 3: 8, 4: 3 } } } }); assert.equal(lower.state, 'APPLY', 'one part, not yet at the front: APPLY as before');
  const byIndex = z.classify(P, op({ index: 1 }), { enrichment: ENR }); assert.notEqual(byIndex.state, 'FAIL_CLOSED'); assert.equal(byIndex.state, 'APPLY');
  const v = z.verifyPrimitive(op({ paragraph: 'HDRA section one' }), { primary: P }, { primary: P });
  assert.deepEqual([v.ok, v.evidence.reason, v.evidence.identityReason], [false, 'z-order-verify-identity-unconfirmed', 'before-image-selector-ambiguous-across-parts']);
});

test('kind:shape is untouched: a shape step never reaches the image ambiguity check, whatever the image rows hold', () => {
  const s = z.plan({ intent: 'set_z_order', kind: 'shape', to: 'front', selector: { afterParagraph: 'HDRA section one' } }, 0);
  assert.equal(s.ok, true, s.detail);
  const c = z.classify(P, s.operation, { enrichment: ENR });
  assert.notEqual(c.evidence && c.evidence.reason, 'image-selector-ambiguous-across-parts');
  assert.match(String(c.evidence.reason), /^z-order-shape-/, 'the shape family answers on its own');
});

test('NO NEW ADDRESSING: set_z_order still refuses a `part`; the other image intents keep their own hint; the check is ONE place (image.cjs targetRow) -- no copy in z-order.cjs', () => {
  assert.equal(z.plan({ intent: 'set_z_order', kind: 'image', to: 'front', selector: { paragraph: 'x', part: 'header', section: 0 } }, 0).ok, false);
  assert.match(image.ambiguityHint('set_image_size'), /selector\.part/); assert.match(image.ambiguityHint('delete_image'), /selector\.index/); assert.match(image.ambiguityHint('set_z_order'), /selector\.index/);
  const zsrc = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'z-order.cjs'), 'utf8');
  assert.equal(zsrc.includes("'image-selector-ambiguous-across-parts'"), true, 'z-order recognises the image family\'s reason');
  assert.equal(/norm\(r\.paragraph\) === want/.test(zsrc), false, 'no second paragraph-match loop in z-order.cjs');
  const isrc = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'image.cjs'), 'utf8');
  assert.equal(isrc.split("'image-selector-ambiguous-across-parts'").length - 1, 1, 'the reason is produced in exactly ONE place');
});
