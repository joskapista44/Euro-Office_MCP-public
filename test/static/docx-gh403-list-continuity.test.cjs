'use strict';

/**
 * GH #403 U2: offline-only checks on test/live/docx-gh403-list-continuity.live.cjs -- the file
 * itself needs a real DS session and is NOT run here. Following the mandatory lesson from GH
 * #385/#393, RE-STATED explicitly for this card (the exact gap GH #401's own patch left open):
 * every round step this harness builds is sent through the product's OWN pre-dispatch validation
 * here, offline, before any LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh403-list-continuity.live.cjs';
const skip = needsPrivate('test/live/docx-gh403-list-continuity.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

/**
 * setupBody builds list A's continued portion (item4/item5) by REUSING the SAME numA JS
 * reference across the break paragraph -- never re-deriving it by text. This is the card's own
 * central construction; a regression here would silently stop testing the continuity shape at
 * all (item4/item5 would get a fresh numId each, no longer "continued").
 */
test('setupBody reuses the SAME numA reference for list A across the break paragraph', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  const createNumberingCalls = [...body.matchAll(/CreateNumbering\(/g)].length;
  assert.equal(createNumberingCalls, 3, 'exactly three CreateNumbering calls: list A, list B (restart), list C (witness) -- item4/item5 must NOT create a fourth');
  const breakIdx = body.indexOf(JSON.stringify(h.P_BREAK));
  const a4Idx = body.indexOf(JSON.stringify(h.P_A4));
  const a4NumAIdx = body.indexOf('numA.GetLevel(0)', a4Idx);
  assert.ok(breakIdx > -1 && a4Idx > -1 && a4NumAIdx > -1);
  assert.ok(breakIdx < a4Idx, 'the break paragraph must be built before item 4 (the continued portion)');
  assert.ok(a4NumAIdx > a4Idx, 'item 4 must call numA.GetLevel(...) -- the SAME list-A numbering reference, not a new CreateNumbering');
});

test('setupBody leaves P_A_NEWITEM un-listed (no SetNumbering call on it) -- it is the ROUND_INSERT_NEW_ITEM target', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  const newItemIdx = body.indexOf(JSON.stringify(h.P_A_NEWITEM));
  assert.ok(newItemIdx > -1);
  // the paragraph is created via the shared `para(text)` helper (no SetNumbering call site at all
  // for this specific text -- unlike every other listed paragraph, each of which has its own
  // `SetNumbering(...)` call immediately after its own `para(...)` call).
  const nextSetNumbering = body.indexOf('SetNumbering', newItemIdx);
  const nextPara = body.indexOf('para(', newItemIdx + 1);
  assert.ok(nextPara > -1, 'there must be a following paragraph (list B) after the new item');
  assert.ok(nextSetNumbering === -1 || nextSetNumbering > nextPara, 'no SetNumbering call must follow P_A_NEWITEM before the next para() call');
});

test('numPrOccurrencesIn: extracts ilvl/numId per paragraph from document.xml, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body>'
    + '<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="5"/></w:numPr></w:pPr><w:r><w:t>listed</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>plain</w:t></w:r></w:p>'
    + '</w:body>';
  const rows = h.numPrOccurrencesIn(xml);
  assert.equal(rows.length, 2);
  assert.deepEqual(rows[0], { text: 'listed', hasNumPr: true, ilvl: 1, numId: 5 });
  assert.deepEqual(rows[1], { text: 'plain', hasNumPr: false, ilvl: null, numId: null });
  // NEG. KONTROLL: no <w:p> at all -> empty array, never a throw.
  assert.deepEqual(h.numPrOccurrencesIn('<w:body></w:body>'), []);
});

test('numberingDefinitionsIn: counts abstractNum/num definitions, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:numbering>'
    + '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"/></w:abstractNum>'
    + '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"/></w:abstractNum>'
    + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    + '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
    + '</w:numbering>';
  assert.deepEqual(h.numberingDefinitionsIn(xml), { abstractNumCount: 2, numCount: 2 });
  assert.deepEqual(h.numberingDefinitionsIn('<w:numbering></w:numbering>'), { abstractNumCount: 0, numCount: 0 });
});

test('roundOutcomeFailures flags ok:false or found:false in callResult/callResult1/callResult2, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  assert.deepEqual(h.roundOutcomeFailures({ callResult1: { ok: true }, callResult2: { ok: false } }).length, 1);
});

test('applyListStep / rewriteStep / deleteStep / setListLevelStep produce the CONFIRMED step shapes', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.applyListStep('x', 'numbered', 1), { intent: 'apply_list', selector: { text: 'x' }, type: 'numbered', level: 1 });
  assert.deepEqual(h.rewriteStep('x', 'y'), { intent: 'rewrite_paragraph', selector: { text: 'x' }, text: 'y' });
  assert.deepEqual(h.deleteStep('x', 'b', 'a'), { intent: 'delete_paragraph', selector: { text: 'x', before: 'b', after: 'a' } });
  assert.deepEqual(h.setListLevelStep('x', 2), { intent: 'set_list_level', selector: { text: 'x' }, level: 2 });
});

/**
 * The mandatory lesson, applied here (the exact gap GH #401's own patch left open): every round
 * step this harness sends to the product is itself sent through the product's OWN pre-dispatch
 * validation, offline, GREEN on the harness's own step-builders; RED controls reproduce plausible
 * wrong shapes for each of the four intents and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['apply_list (anchor)', [h.applyListStep(h.P_A5, 'numbered', 1)]],
    ['apply_list (chained, two-step task)', [h.applyListStep(h.P_A5, 'numbered', 1), h.applyListStep(h.P_A_NEWITEM, 'numbered', 1)]],
    ['rewrite_paragraph', [h.rewriteStep(h.P_A2, 'x')]],
    ['delete_paragraph', [h.deleteStep(h.P_A4, h.P_BREAK.slice(0, 20), h.P_A5.slice(0, 20))]],
    ['set_list_level', [h.setListLevelStep(h.P_A4, 2)]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same four intents are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // apply_list with an out-of-range level (0-8 only) -- the SAME shape ROUND_RED_CONTROL itself sends.
  const badLevel = await validationStage([h.applyListStep(h.P_C1, 'numbered', 20)]);
  assert.equal(badLevel.stage, 'PRE_DISPATCH');
  // apply_list with an invalid type (bullet|numbered only).
  const badType = await validationStage([{ intent: 'apply_list', selector: { text: h.P_C1 }, type: 'roman', level: 0 }]);
  assert.equal(badType.stage, 'PRE_DISPATCH');
  // rewrite_paragraph with the selector as a bare string instead of { text }.
  const bareSelector = await validationStage([{ intent: 'rewrite_paragraph', selector: h.P_A2, text: 'x' }]);
  assert.equal(bareSelector.stage, 'PRE_DISPATCH');
  // delete_paragraph without before/after (both REQUIRED on the text branch).
  const noNeighbours = await validationStage([{ intent: 'delete_paragraph', selector: { text: h.P_A4 } }]);
  assert.equal(noNeighbours.stage, 'PRE_DISPATCH');
  // set_list_level with a non-integer level.
  const badSetLevel = await validationStage([{ intent: 'set_list_level', selector: { text: h.P_A4 }, level: 'two' }]);
  assert.equal(badSetLevel.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_A1', 'P_A2', 'P_A3', 'P_BREAK', 'P_A4', 'P_A5', 'P_A_NEWITEM', 'P_B1', 'P_B2', 'P_C1', 'P_C2'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});
