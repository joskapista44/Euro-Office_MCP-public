'use strict';

/**
 * GH #501: copy_sheet of a sheet hosting a conditional format of ANY type the reader reads in full (xlCellValue,
 * xlAboveAverageCondition, xlTop10, xlUniqueValues) -- the gate `xlsx-copy-conditional-type-not-measured-for-copy` was
 * "everything except xlExpression". Offline, the product WRITE tool with the fake XLSX editor; the LIVE referee is
 * test/live/xlsx-gh501-copy-sheet-cf-types-product.live.cjs (per type: the copy hosts the same rule on the NEW sheet).
 * xlColorScale / xlDatabar / xlIconSets are NOT released here: the reader cannot observe them, so the rules axis is
 * incomplete and the copy is refused earlier, named (the last test pins that).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const W = require('../../src/server/write-tools.cjs');
const sheets = require('../../src/adapters/xlsx/families/sheets.cjs');
const deps = require('../../src/adapters/xlsx/dependencies.cjs');
const { copyMatches } = require('../../src/adapters/xlsx/sheet-copy.cjs');
const { harness, req } = require('../fakes/write-wiring.cjs');
const { createStore } = require('../fakes/fake-xlsx-driver.cjs');

const J = x => JSON.stringify(x);
const RT935 = '9.3.5|euro-office-bridge-v1/9.3.5.0/16';
const rule = (type, extra = {}) => ({ kind: 'conditional', type, range: 'A1:A3', formula: '', formula2: '', ...extra });
const RULES = Object.freeze({
  xlCellValue: rule('xlCellValue', { operator: 'xlGreater', formula: '5' }),
  xlAboveAverageCondition: rule('xlAboveAverageCondition'),
  xlTop10: rule('xlTop10'),
  xlUniqueValues: rule('xlUniqueValues'),
  xlExpression: rule('xlExpression', { formula: 'A1>1' }),
  xlColorScale: rule('xlColorScale', { look: '[1,2]', cfvos: [{ type: 'xlConditionValueLowestValue', value: null }, { type: 'xlConditionValueFormula', value: '$B$1' }, { type: 'xlConditionValueHighestValue', value: null }] }),
  xlDatabar: rule('xlDatabar', { look: '[3]', cfvos: [{ type: 'xlConditionValueLowestValue', value: null }, { type: 'xlConditionValueHighestValue', value: null }] }),
  xlIconSets: rule('xlIconSets', { look: '["i"]', cfvos: [{ type: 'xlConditionValuePercent', value: '0' }, { type: 'xlConditionValuePercent', value: '33' }] }),
});
const book = r => [{ name: 'Src', cells: { A1: { v: 1 }, A2: { v: 7 }, A3: { v: 9 } }, rules: r ? [r] : [] }, { name: 'Other', cells: { A1: { v: 'o' } } }];
const mk = r => harness({ store: createStore(book(r)), script: { runtime: RT935 } });
const cp = () => ({ intent: 'copy_sheet', id: 's', sheet: 'Src', name: 'Cp' });
const statuses = r => (r.operations || []).map(o => o.status);

test('GH501 the released type list: all eight conditional types, each one the reader reads in full', () => {
  assert.deepEqual([...sheets.COPY_MEASURED_CF_TYPES], ['xlExpression', 'xlCellValue', 'xlAboveAverageCondition', 'xlTop10', 'xlUniqueValues', 'xlColorScale', 'xlDatabar', 'xlIconSets']);
  for (const t of sheets.COPY_MEASURED_CF_TYPES) assert.ok(deps.MEASURED_CF_TYPES.includes(t), `${t} is a type the reader reads in full`);
});

for (const type of ['xlCellValue', 'xlAboveAverageCondition', 'xlTop10', 'xlUniqueValues', 'xlExpression', 'xlColorScale', 'xlDatabar', 'xlIconSets']) {
  test(`GH501 copy_sheet with a ${type} rule: APPLIED, the copy hosts the same rule, the source is untouched, a retry is SATISFIED with 0 dispatch`, async () => {
    const h = mk(RULES[type]);
    const r = await h.tool.handler(req([cp()]));
    assert.equal(r.ok, true, J(r).slice(0, 500));
    assert.deepEqual(statuses(r), ['APPLIED']);
    const copy = h.store.durable.find(x => x.name === 'Cp');
    assert.equal(copy.rules.length, 1);
    assert.deepEqual([copy.rules[0].type, copy.rules[0].operator, copy.rules[0].range], [type, RULES[type].operator, 'A1:A3']);
    assert.deepEqual(h.store.durable.find(x => x.name === 'Src').rules, [RULES[type]], 'the source rule is untouched');
    const d0 = h.calls().dispatch;
    const again = await h.tool.handler(req([cp()]));
    assert.deepEqual([again.ok, statuses(again), h.calls().dispatch - d0], [true, ['SATISFIED'], 0]);
  });
}

test('GH501 a copy that DROPS the rule is NOT accepted (the L1 proof catches a type the engine does not carry over)', async () => {
  const h = harness({ store: createStore(book(RULES.xlCellValue)), script: { runtime: RT935, fault: 'copy-drops-rule' } });
  const r = await h.tool.handler(req([cp()]));
  assert.notDeepEqual(statuses(r), ['APPLIED'], J(r).slice(0, 400));
});

test('GH501 copyMatches compares the xlCellValue OPERATOR: same range/formula with another operator is a difference (RED on the old comparator)', () => {
  const rs = { kind: 'conditional', type: 'xlCellValue', operator: 'xlGreater', range: 'A1:A3', formula: '5', formula2: '' };
  const obs = copyOp => ({ cells: {}, sheets: [{ name: 'Src' }, { name: 'Cp' }], objects: { Src: { charts: [], pivots: [], names: [] }, Cp: { charts: [], pivots: [], names: [] } }, rules: { complete: true, bySheet: { Src: [rs], Cp: [{ ...rs, ...copyOp }] } } });
  assert.deepEqual(copyMatches(obs({}), 'Src', 'Cp').diffs.filter(d => d.change === 'rules'), []);
  assert.equal(copyMatches(obs({ operator: 'xlLess' }), 'Src', 'Cp').diffs.some(d => d.change === 'rules'), true);
});

test('GH501 a colour scale / data bar / icon set on ANOTHER sheet does not block copying a sheet that has none', async () => {
  for (const type of ['xlColorScale', 'xlDatabar', 'xlIconSets']) {
    const b = book(RULES.xlExpression);
    b[1].rules = [RULES[type]];
    const h = harness({ store: createStore(b), script: { runtime: RT935 } });
    const r = await h.tool.handler(req([cp()]));
    assert.deepEqual([r.ok, statuses(r)], [true, ['APPLIED']], `${type}: ${J(r).slice(0, 300)}`);
    assert.deepEqual(h.store.durable.find(x => x.name === 'Other').rules, [RULES[type]], `${type}: the other sheet's rule is unchanged`);
  }
});

test('GH501 NEG: a reader that did NOT observe the rules (rules axis incomplete) still refuses BEFORE any write', async () => {
  const h = harness({ store: createStore(book(RULES.xlColorScale)), script: { runtime: RT935, conditionalFault: [{ type: 'xlColorScale', appliesTo: 'Src!$A$1:$A$3', formula1: null, formula2: null }] } });
  const before = J(h.store.durable);
  const r = await h.tool.handler(req([cp()]));
  assert.equal(r.ok, false);
  assert.equal(h.calls().dispatch, 0);
  assert.equal(J(h.store.durable), before);
});

test('GH501 copyMatches compares thresholds and looks: another stop value / type / colour set on the copy is a difference; a self-referencing formula stop is renamed, not a difference', () => {
  const src = { kind: 'conditional', type: 'xlColorScale', range: 'A1:A3', formula: '', formula2: '', look: '[1,2]', cfvos: [{ type: 'xlConditionValueLowestValue', value: null }, { type: 'xlConditionValueFormula', value: '$B$1' }] };
  const obs = cp => ({ cells: {}, sheets: [{ name: 'Src' }, { name: 'Cp' }], objects: { Src: { charts: [], pivots: [], names: [] }, Cp: { charts: [], pivots: [], names: [] } }, rules: { complete: true, bySheet: { Src: [src], Cp: [{ ...src, ...cp }] } } });
  const rulesDiff = o => copyMatches(o, 'Src', 'Cp').diffs.some(d => d.change === 'rules');
  assert.equal(rulesDiff(obs({})), false, 'POS: identical');
  const selfSrc = { ...src, cfvos: [src.cfvos[0], { type: 'xlConditionValueFormula', value: 'Src!$B$1' }] };
  const obsSelf = v => ({ ...obs({}), rules: { complete: true, bySheet: { Src: [selfSrc], Cp: [{ ...selfSrc, cfvos: [src.cfvos[0], { type: 'xlConditionValueFormula', value: v }] }] } } });
  assert.equal(rulesDiff(obsSelf('Cp!$B$1')), false, 'POS: an explicit self-reference follows the copy');
  assert.equal(rulesDiff(obsSelf('Src!$B$1')), true, 'NEG: an explicit self-reference left on the SOURCE sheet');
  assert.equal(rulesDiff(obs({ cfvos: [src.cfvos[0], { type: 'xlConditionValueFormula', value: 'Other!$B$1' }] })), true, 'NEG: another sheet');
  assert.equal(rulesDiff(obs({ cfvos: [src.cfvos[0], { type: 'xlConditionValuePercent', value: '50' }] })), true, 'NEG: another stop type');
  assert.equal(rulesDiff(obs({ cfvos: [src.cfvos[0]] })), true, 'NEG: a stop dropped');
  assert.equal(rulesDiff(obs({ look: '[9,9]' })), true, 'NEG: other colours / icons / appearance');
});
