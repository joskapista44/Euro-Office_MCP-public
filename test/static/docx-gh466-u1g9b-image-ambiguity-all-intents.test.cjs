'use strict';

/**
 * GH #466 U1-G9b (offline): the part-less image selector that matches images in MORE THAN ONE part is refused BY NAME for EVERY image intent that resolves a paragraph selector through
 * families/image.cjs targetRow (set_image_size / set_image_position since G9; now also set_image_wrap, set_image_wrap_distances, delete_image, replace_image) -- one shared check, setter BEFORE.
 * Only the refusal: no `part` addressing is added to the four intents. One part only = the previous resolution; an {index} selector and a NAMED `part` (the GH #296 assertion) are not part-less.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const image = require('../../src/adapters/docx/families/image.cjs');
const W = require('../../src/server/write-tools.cjs');

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const DIST = { leftEmu: 1, topEmu: 2, rightEmu: 3, bottomEmu: 4 };
const STEPS = Object.freeze({
  set_image_size: { intent: 'set_image_size', widthEmu: 1000000, heightEmu: 500000 },
  set_image_position: { intent: 'set_image_position', horizontal: { relativeTo: 'page', offsetEmu: 914400 }, vertical: { relativeTo: 'page', offsetEmu: 457200 } },
  set_image_wrap: { intent: 'set_image_wrap', wrap: 'square' },
  set_image_wrap_distances: { intent: 'set_image_wrap_distances', distances: DIST },
  delete_image: { intent: 'delete_image' },
  replace_image: { intent: 'replace_image', source: PNG },
});
const opOf = (intent, selector) => { const r = image.plan({ ...STEPS[intent], selector }, 0); assert.equal(r.ok, true, `${intent} ${JSON.stringify(selector)}: ${r.detail}`); return r.operation; };

const row = (index, part, paragraph = 'HDRA section one') => ({ index, part, paragraph, placement: 'inline', widthEmu: 10 + index, heightEmu: 20 + index });
const MULTI = { document: { images: [row(0, 'body'), row(1, 'header:0:default'), row(2, 'header:1:default'), row(3, 'footer:0:default'), row(4, 'body', 'ONLY IN THE BODY')], sections: [{}, {}] } };
const failureOf = evidence => W.mapExecutionResult({ ok: false, execution: { appliedOperations: [{ operationId: 's0', status: 'FAILED', evidence: { stage: 'classification', state: 'FAIL_CLOSED', evidence } }] } }, { fileId: '1', task: { id: 't' } }, 'docx_execute_task').operations[0].failure;

for (const intent of Object.keys(STEPS)) {
  test(`${intent}: the part-less paragraph selector matching several parts is refused by name (parts + matchCount + hint, on the MAPPED receipt); one part resolves as before; index and a named part are not part-less`, () => {
    const amb = image.classify(MULTI, opOf(intent, { paragraph: 'HDRA section one' }), {});
    assert.equal(amb.state, 'FAIL_CLOSED'); assert.equal(amb.evidence.reason, 'image-selector-ambiguous-across-parts');
    const f = failureOf(amb.evidence);
    assert.equal(f.stage, 'CLASSIFICATION'); assert.equal(f.reason, 'image-selector-ambiguous-across-parts');
    assert.deepEqual(f.evidence.parts.slice().sort(), ['body', 'footer:0:default', 'header:0:default', 'header:1:default'], 'the receipt names WHICH parts matched');
    assert.equal(f.evidence.matchCount, 4);
    assert.match(f.evidence.hint, intent === 'set_image_size' || intent === 'set_image_position' ? /selector\.part/ : /selector\.index/, 'the way out is intent-true: `part` only where it exists, `index` elsewhere');
    // one part only: the previous resolution, unchanged (the planned op reaches the target row)
    const one = image.targetRow(MULTI, opOf(intent, { paragraph: 'ONLY IN THE BODY' })); assert.equal(one.ok, true); assert.equal(one.row.index, 4);
    // an {index} selector never asks which part
    const byIndex = image.targetRow(MULTI, opOf(intent, { index: 1 })); assert.equal(byIndex.ok, true); assert.equal(byIndex.row.index, 1);
  });
}

test('NO NEW ADDRESSING: the four intents still refuse a scope-object `part` (only set_image_size / set_image_position take it); the part ASSERTION of delete / replace keeps the previous path', () => {
  for (const i of ['set_image_wrap', 'set_image_wrap_distances']) assert.equal(image.plan({ ...STEPS[i], selector: { paragraph: 'x', part: 'header', section: 0 } }, 0).ok, false, `${i}: no part scope`);
  for (const i of ['delete_image', 'replace_image']) {
    const asserted = opOf(i, { paragraph: 'HDRA section one', part: 'body' });
    const t = image.targetRow(MULTI, asserted);
    assert.equal(t.ok, true, `${i}: a NAMED part assertion is not part-less -- it is checked against the picked row, as before`); assert.equal(t.row.index, 0);
  }
});

test('MUTATION GUARD (structural): the refusal sits in ONE place -- the shared targetRow -- and covers INTENTS; no per-intent copy', () => {
  const src = require('node:fs').readFileSync(require('node:path').join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'image.cjs'), 'utf8');
  assert.equal(src.split("'image-selector-ambiguous-across-parts'").length - 1, 1, 'the reason string is produced in exactly ONE place (no per-intent copy)');
  assert.match(src, /!scoped && op\.selector\.part === undefined && \(INTENTS\.includes\(op\.intent\) \|\| \(op\.intent === 'set_z_order' && op\.kind === 'image'\)\)/); // G9c widened the SAME single check to set_z_order kind:image
});

test('THRESHOLD: exactly TWO parts already refuse; several images of the SAME host text inside ONE part are not a part ambiguity (the ordinal still picks)', () => {
  const two = { document: { images: [row(0, 'body'), row(1, 'header:0:default')], sections: [{}] } };
  const same = { document: { images: [row(0, 'body'), row(1, 'body')], sections: [{}] } };
  for (const intent of Object.keys(STEPS)) {
    const a = image.targetRow(two, opOf(intent, { paragraph: 'HDRA section one' }));
    assert.deepEqual([a.ok, a.reason, a.matchCount, a.parts.slice().sort()], [false, 'image-selector-ambiguous-across-parts', 2, ['body', 'header:0:default']], `${intent}: two parts`);
    const b = image.targetRow(same, opOf(intent, { paragraph: 'HDRA section one', ordinal: 2 }));
    assert.deepEqual([b.ok, b.row.index], [true, 1], `${intent}: one part, two images -> the ordinal picks (unchanged)`);
  }
});
