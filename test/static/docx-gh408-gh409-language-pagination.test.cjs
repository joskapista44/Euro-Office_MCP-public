'use strict';

/**
 * GH #408 (language/noProof) + GH #409 (pagination: keepNext/keepLines/widowControl/
 * pageBreakBefore) U2: offline-only checks on test/live/docx-gh408-gh409-language-pagination.live.cjs
 * -- the file itself needs a real DS session and is NOT run here. The mandatory lesson from
 * GH #385/#393/#401/#403/#404/#405/#406/#407 (RE-STATED explicitly by this card): every round step
 * this harness builds is sent through the product's OWN pre-dispatch validation here, offline,
 * before any LIVE run.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh408-gh409-language-pagination.live.cjs';
const skip = needsPrivate('test/live/docx-gh408-gh409-language-pagination.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / discoveryBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.discoveryBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

test('setupBody uses the CONFIRMED SetLanguage call (via run.GetRange().GetTextPr()) on the en-US and de-DE runs', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /GetRange\(\)\.GetTextPr\(\)/);
  assert.match(body, /SetLanguage\('en-US'\)/);
  assert.match(body, /SetLanguage\('de-DE'\)/);
});

test('setupBody uses the CONFIRMED pagination setters (via p.GetParaPr()), each on its own dedicated paragraph', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /GetParaPr\(\)/);
  assert.match(body, /SetKeepNext\(true\)/);
  assert.match(body, /SetKeepLines\(true\)/);
  assert.match(body, /SetWidowControl\(false\)/);
  assert.match(body, /SetPageBreakBefore\(true\)/);
});

test('setupBody tries the noProof exploratory candidates in sequence, never a single assumed call', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  for (const name of h.NOPROOF_CANDIDATES) assert.ok(body.includes(name), `noProof candidate "${name}" must appear`);
  assert.match(body, /no-such-method/);
});

test('discoveryBody enumerates off a REAL ApiTextPr instance, filtering for proof/spell-like names', { skip }, () => {
  const h = require(HARNESS);
  const body = h.discoveryBody();
  assert.match(body, /Api\.CreateParagraph\(\)/);
  assert.match(body, /GetRange\(\)\.GetTextPr\(\)/);
  assert.match(body, /getOwnPropertyNames\(Object\.getPrototypeOf\(/);
  assert.match(body, /\/proof\/i/);
  assert.match(body, /\/spell\/i/);
});

test('storedParasIn: extracts pPr pagination flags (presence + widowControl value) and per-run lang/noProof, POZ+NEG on synthetic XML', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body>'
    + '<w:p><w:pPr><w:keepNext/><w:keepLines/><w:pageBreakBefore/><w:widowControl w:val="false"/></w:pPr>'
    + '<w:r><w:rPr><w:lang w:val="de-DE"/><w:noProof/></w:rPr><w:t>a</w:t></w:r>'
    + '<w:r><w:t>b</w:t></w:r>'
    + '</w:p>'
    + '<w:p><w:r><w:t>plain</w:t></w:r></w:p>'
    + '</w:body>';
  const paras = h.storedParasIn(xml);
  assert.equal(paras.length, 2);
  assert.equal(paras[0].text, 'ab');
  assert.equal(paras[0].pPr.keepNext, true);
  assert.equal(paras[0].pPr.keepLines, true);
  assert.equal(paras[0].pPr.pageBreakBefore, true);
  assert.equal(paras[0].pPr.widowControlPresent, true);
  assert.equal(paras[0].pPr.widowControlVal, 'false');
  assert.equal(paras[0].runs[0].lang, 'de-DE');
  assert.equal(paras[0].runs[0].noProof, true);
  assert.equal(paras[0].runs[1].lang, null);
  assert.equal(paras[0].runs[1].noProof, false);
  assert.equal(paras[1].pPr.keepNext, false);
  assert.equal(paras[1].pPr.widowControlPresent, false);
  assert.equal(paras[1].pPr.widowControlVal, null);
  // NEG. KONTROLL: no <w:p> at all -> empty array, never a throw.
  assert.deepEqual(h.storedParasIn('<w:body></w:body>'), []);
});

test('findParaByText: locates a paragraph by its own concatenated run text, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const paras = h.storedParasIn('<w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body>');
  const found = h.findParaByText(paras, 'b');
  assert.ok(found);
  assert.equal(found.text, 'b');
  assert.equal(h.findParaByText(paras, 'nonexistent'), null);
});

/**
 * roundOutcomeFailures() checks ok:false/found:false, receipt.code===REFUSED_SHAPE /
 * receipt.stage===PRE_DISPATCH, POZ+NEG on both axes independently -- the GH #403 reviewer's own
 * refinement, carried forward from GH #404/#405/#406/#407.
 */
test('roundOutcomeFailures flags ok:false/found:false AND receipt.code===REFUSED_SHAPE / receipt.stage===PRE_DISPATCH, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  const refusedReceipt = { code: 'REFUSED_SHAPE', stage: 'PRE_DISPATCH' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: refusedReceipt }), [refusedReceipt]);
  const cleanReceipt = { code: 'OK', stage: 'RUNTIME' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: cleanReceipt }), []);
  assert.deepEqual(h.roundOutcomeFailures({ receipt1: cleanReceipt, receipt2: refusedReceipt }), [refusedReceipt]);
});

test('rewriteStep / formatTextStep / insertAfterStep produce the CONFIRMED step shapes', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.rewriteStep('x', 'y'), { intent: 'rewrite_paragraph', selector: { text: 'x' }, text: 'y' });
  assert.deepEqual(h.formatTextStep('x', { bold: true }), { intent: 'format_text', selector: { text: 'x' }, format: { bold: true } });
  assert.deepEqual(h.insertAfterStep('x', 'y'), { intent: 'insert_paragraph_after', selector: { text: 'x' }, text: 'y' });
});

/**
 * The mandatory lesson, applied from the start here (per the card's own explicit re-statement):
 * every round step this harness sends to the product passes the product's OWN pre-dispatch
 * validation, offline, GREEN on the harness's own step-builders; RED controls reproduce plausible
 * wrong shapes for each of the three intents used here and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN)', { skip }, async () => {
  const h = require(HARNESS);
  const cases = [
    ['rewrite_paragraph', [h.rewriteStep(h.P_MIXED, h.P_MIXED_NEW)]],
    ['format_text (bold)', [h.formatTextStep(h.P_NOPROOF, { bold: true })]],
    ['format_text (pageBreakBefore)', [h.formatTextStep(h.P_WITNESS, { pageBreakBefore: true })]],
    ['insert_paragraph_after', [h.insertAfterStep(h.P_KEEPNEXT, h.P_KEEPNEXT_NEW_SIBLING)]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: plausible wrong shapes for the same three intents, plus an invalid language tag, are refused pre-dispatch', { skip }, async () => {
  const h = require(HARNESS);
  // rewrite_paragraph without a selector.
  const noSelector = await validationStage([{ intent: 'rewrite_paragraph', text: 'x' }]);
  assert.equal(noSelector.stage, 'PRE_DISPATCH');
  // format_text with an unknown format key (noProof is NOT a KNOWN_KEY -- U1's own finding).
  const unknownKey = await validationStage([h.formatTextStep(h.P_NOPROOF, { noProof: true })]);
  assert.equal(unknownKey.stage, 'PRE_DISPATCH');
  // format_text with an invalid-looking language tag (U1's own LANGUAGE_PATTERN finding).
  const badLanguage = await validationStage([h.formatTextStep(h.P_WITNESS, { language: 'not-a-lang-code' })]);
  assert.equal(badLanguage.stage, 'PRE_DISPATCH');
  // format_text pagination flag sent as a non-boolean (U1's own PAGINATION_KEYS finding).
  const badPagination = await validationStage([h.formatTextStep(h.P_PAGEBREAK, { pageBreakBefore: 'yes' })]);
  assert.equal(badPagination.stage, 'PRE_DISPATCH');
  // insert_paragraph_after without text.
  const noText = await validationStage([{ intent: 'insert_paragraph_after', selector: { text: h.P_KEEPNEXT } }]);
  assert.equal(noText.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_EN', 'P_MIXED_PLAIN', 'P_MIXED_DE', 'P_MIXED', 'P_MIXED_NEW', 'P_NOPROOF',
    'P_KEEPNEXT', 'P_KEEPNEXT_NEW_SIBLING', 'P_KEEPLINES', 'P_WIDOW_FALSE', 'P_PAGEBREAK',
    'P_PAGEBREAK_NEW', 'P_WITNESS'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});
