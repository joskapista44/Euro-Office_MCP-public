'use strict';

/**
 * GH #466 U1-G2 (offline): resize_shape / resize_chart take the size in EMU (widthEmu + heightEmu, additive) beside the whole-millimetre pair (unchanged).
 * Exactly ONE unit per step; both units / a half pair are refused by name; the EMU range is the millimetre range in EMU; the readback is the EMU.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const se = require('../../src/adapters/docx/families/shape-edit.cjs');
const ce = require('../../src/adapters/docx/families/chart-edit.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');

const SEL = { afterParagraph: 'x' };
const FAMILIES = [['resize_shape', se, 1, 400], ['resize_chart', ce, 10, 400]];
const plan = (fam, intent, extra) => fam.plan({ intent, selector: SEL, ...extra }, 0);

for (const [intent, fam, minMm, maxMm] of FAMILIES) {
  test(`${intent}: the mm pair is UNCHANGED (whole mm -> mm * 36000 EMU), the EMU pair passes through EXACTLY (a non-whole-mm size is kept)`, () => {
    const a = plan(fam, intent, { widthMm: minMm, heightMm: maxMm }); assert.equal(a.ok, true); assert.deepEqual([a.operation.widthEmu, a.operation.heightEmu], [minMm * 36000, maxMm * 36000]);
    const b = plan(fam, intent, { widthEmu: 1800001, heightEmu: 900001 }); assert.equal(b.ok, true); assert.deepEqual([b.operation.widthEmu, b.operation.heightEmu], [1800001, 900001]);
    assert.equal(b.operation.widthEmu % 36000 === 0, false);
  });

  test(`${intent}: NEG -- both units in one step is refused BY NAME (also a mixed widthMm + heightEmu), never "the later wins"`, () => {
    for (const extra of [{ widthMm: 50, heightMm: 20, widthEmu: 1800000, heightEmu: 720000 }, { widthMm: 50, heightEmu: 720000 }, { widthMm: 50, heightMm: 20, widthEmu: 1800000 }]) {
      const r = plan(fam, intent, extra); assert.equal(r.ok, false, JSON.stringify(extra)); assert.match(r.detail, /ONE unit/); assert.match(r.detail, new RegExp(intent));
    }
  });

  test(`${intent}: NEG -- a half pair, a non-integer, a string and an out-of-range EMU are refused with the range in EMU`, () => {
    const lo = minMm * 36000; const hi = maxMm * 36000;
    for (const extra of [{ widthEmu: lo }, { heightEmu: lo }, { widthEmu: lo - 1, heightEmu: lo }, { widthEmu: lo, heightEmu: hi + 1 }, { widthEmu: 1.5e6, heightEmu: 1.5e6 + 0.5 }, { widthEmu: '1800000', heightEmu: 900000 }, { widthEmu: null, heightEmu: null }]) {
      const r = plan(fam, intent, extra); assert.equal(r.ok, false, JSON.stringify(extra)); assert.match(r.detail, new RegExp(`${lo}\\.\\.${hi}`));
    }
    assert.equal(plan(fam, intent, { widthEmu: lo, heightEmu: hi }).ok, true, 'both range ends are valid');
    assert.equal(plan(fam, intent, {}).ok, false, 'no size at all');
    assert.equal(plan(fam, intent, { widthMm: 50 }).ok, false, 'a half mm pair (the original contract)');
  });

  test(`${intent}: an unknown extra key is still field-unsupported (the allowed set grew by exactly the two EMU keys)`, () => {
    const r = plan(fam, intent, { widthEmu: 1800000, heightEmu: 900000, zIndex: 3 }); assert.equal(r.ok, false); assert.match(r.detail, /field-unsupported: step 0 \(resize_(shape|chart)\)\.zIndex/);
  });
}

test('the published schema: the EMU keys exist (integer, the EMU range of 1..400 mm), the mm keys stay, only intent + selector are required, the constraint carries the one-unit rule', () => {
  for (const intent of ['resize_shape', 'resize_chart']) {
    const s = D.DOCX_STEP_SCHEMAS_ALL[intent]; assert.deepEqual(Object.keys(s.properties).sort(), ['heightEmu', 'heightMm', 'id', 'intent', 'selector', 'widthEmu', 'widthMm']);
    assert.deepEqual([s.properties.widthEmu.type, s.properties.widthEmu.minimum, s.properties.widthEmu.maximum], ['integer', 36000, 14400000]); assert.deepEqual(s.properties.widthMm, { type: 'integer', minimum: 1, maximum: 400 });
    assert.deepEqual(s.required, ['intent', 'selector']); assert.match(s.description, /ONE unit/);
    const c = D.DOCX_CONSTRAINTS_ALL[intent];
    assert.equal(c({ widthMm: 5, heightMm: 5 }), null); assert.equal(c({ widthEmu: 360000, heightEmu: 360000 }), null);
    assert.match(c({ widthMm: 5, widthEmu: 360000 }), /not both/); assert.match(c({ widthEmu: 360000 }), /both widthMm \+ heightMm OR both widthEmu \+ heightEmu/); assert.match(c({}), /needs both/);
  }
});

test('the request validator refuses both units / a half pair BEFORE any dispatch, and accepts an EMU-only step', () => {
  const v = step => D.validateDocxWriteRequest({ fileId: '1', task: { steps: [{ selector: SEL, ...step }] } });
  for (const intent of ['resize_shape', 'resize_chart']) {
    assert.equal(v({ intent, widthEmu: 1800001, heightEmu: 900001 }).ok, true, `${intent} EMU only`);
    assert.equal(v({ intent, widthMm: 50, heightMm: 20 }).ok, true, `${intent} mm only (unchanged)`);
    const both = v({ intent, widthMm: 50, heightMm: 20, widthEmu: 1800000, heightEmu: 720000 }); assert.equal(both.ok, false); assert.match(JSON.stringify(both), /ONE unit|not both/);
    assert.equal(v({ intent, widthEmu: 1800001 }).ok, false);
  }
});

test('readback in EMU: resize_chart now has an extractor (live-verify), resize_shape unchanged', () => {
  const l1 = (id, fam) => ({ verdict: 'PASS', evidence: { ok: true, evidence: fam, operationId: id } });
  for (const intent of ['resize_shape', 'resize_chart']) {
    const o = R.applyReadback({ ok: true, operations: [{ id: 's0', status: 'APPLIED' }] }, { execution: { primitiveVerification: [l1('s0', { anchor: 'x', widthEmu: 1800001, heightEmu: 900001 })] } }, { task: { steps: [{ intent }] } }).operations[0];
    assert.deepEqual([o.readback, o.readbackSource], [{ widthEmu: 1800001, heightEmu: 900001 }, 'live-verify'], intent);
  }
});

test('readback EMU fields are INTEGERS: engine floating-point noise (1800001.0000000002) is rounded, an exact integer stays, non-EMU fields and non-numbers are untouched', () => {
  const l1 = (id, fam) => ({ verdict: 'PASS', evidence: { ok: true, evidence: fam, operationId: id } });
  const rb = (intent, fam) => R.applyReadback({ ok: true, operations: [{ id: 's0', status: 'APPLIED' }] }, { execution: { primitiveVerification: [l1('s0', fam)] } }, { task: { steps: [{ intent }] } }).operations[0].readback;
  for (const intent of ['resize_shape', 'resize_chart', 'set_image_size']) {
    assert.deepEqual(rb(intent, { widthEmu: 1800001.0000000002, heightEmu: 900001 }), { widthEmu: 1800001, heightEmu: 900001 }, intent);
    assert.deepEqual(rb(intent, { widthEmu: 3000001, heightEmu: 1800000.9999999998 }), { widthEmu: 3000001, heightEmu: 1800001 }, intent);
    assert.deepEqual(rb(intent, { widthEmu: 1800000, heightEmu: 900000 }), { widthEmu: 1800000, heightEmu: 900000 }, `${intent}: an exact integer is unchanged`);
  }
  assert.deepEqual(rb('set_shape_position', { hRel: 'page', hAlign: 'left', hOffset: 100.0000000001, vRel: 'paragraph', vAlign: 'top', vOffset: 5 }), { hRel: 'page', hAlign: 'left', hOffset: 100, vRel: 'paragraph', vAlign: 'top', vOffset: 5 });
  assert.deepEqual(rb('set_textbox_layout', { lIns: 91440.0000000001, tIns: 2, rIns: 3, bIns: 4, bodyAnchor: 'ctr' }), { lIns: 91440, tIns: 2, rIns: 3, bIns: 4, bodyAnchor: 'ctr' });
  assert.equal(rb('resize_shape', { widthEmu: 'UNOBSERVABLE:x', heightEmu: 5 }).widthEmu, 'UNOBSERVABLE:x', 'a non-number is not turned into a number');
  assert.equal(rb('format_text', { text: 't', format: { spacing: 1.5 }, observed: { spacing: 1.5 } }).spacing, 1.5, 'a non-EMU readback field is NOT rounded');
});
