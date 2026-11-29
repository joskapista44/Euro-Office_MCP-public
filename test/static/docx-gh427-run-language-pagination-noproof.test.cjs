'use strict';

/**
 * GH #427 U1: offline-only checks on
 * test/live/docx-gh427-run-language-pagination-noproof.live.cjs -- the file itself needs a real DS
 * session and is NOT run here. The mandatory lesson from GH #385/#393/#401/#403/#404/#405/#406/
 * #407/#408/#409/#412 (RE-STATED explicitly by this card): every round step this harness builds is
 * sent through the product's OWN pre-dispatch validation here, offline, before any LIVE run.
 *
 * v2 (review fix): every assertion below that touches the (a)/(b) measurement now checks the
 * PRODUCT step shape (`format_text`), never the raw engine setter call -- matching the harness's
 * own v2 fix (the card's acceptance is about the product intent, not the engine).
 *
 * v3 (fix, from a LIVE run on v2): two reader bugs, found by a LIVE run on prod, not by this file
 * -- (1) `storedParasIn`'s pagination fields must read the tag's own `w:val`, never mere presence
 * (a `<w:keepNext w:val="false"/>` tag IS present); (2) the language round's selector must be the
 * TARGET RUN's own text alone, never a combined multi-run paragraph text (which pulled the
 * NEIGHBOR run into the same write). Both are re-tested below with the EXACT shapes the LIVE run
 * surfaced.
 *
 * v4 (fix, from a LIVE run on v3 that confirmed the PRODUCT CODE correct but found two FURTHER
 * harness bugs): (1) v3's OWN fix was itself wrong -- `format_text`'s `selector.text` always names
 * the PARENT PARAGRAPH; a run inside it is targeted via the separate `matchText` field
 * (`formatTextMatchStep`), and the resulting `ok:false, code:OPERATION_FAILED` receipt had slipped
 * past `roundOutcomeFailures` (neither `REFUSED_SHAPE` nor `PRE_DISPATCH`) -- now caught by a
 * `receipt.ok === false` check. (2) the noProof injection round's FINDINGS now report each run's
 * OWN value by name (a new neighbor run added to the fixture), never an aggregate boolean.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh427-run-language-pagination-noproof.live.cjs';
const skip = needsPrivate('test/live/docx-gh427-run-language-pagination-noproof.live.cjs');

/** Same discriminator GH #385's own offline test established: a shape REFUSED pre-dispatch never
 * reaches the (throwing) driver, so stage stays 'PRE_DISPATCH'; a shape-VALID step advances to
 * 'RUNTIME' readiness before the throw would even matter. */
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached: a shape-valid step fails later, at RUNTIME readiness, not here'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('setupBody / noProofInjectSetupBody / discoveryBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.noProofInjectSetupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.discoveryBody()}})`));
});

test('noProofInjectSetupBody builds BOTH the injection target run and a never-injected neighbor run, in the SAME paragraph (v4 fix)', { skip }, () => {
  const h = require(HARNESS);
  const body = h.noProofInjectSetupBody();
  assert.ok(body.includes(JSON.stringify(h.P_NOPROOF_INJECT_TARGET)), 'the target run text must appear');
  assert.ok(body.includes(JSON.stringify(h.P_NOPROOF_INJECT_NEIGHBOR)), 'the neighbor run text must appear');
  assert.match(body, /Api\.CreateParagraph\(\)/);
  // exactly ONE paragraph is pushed -- both runs belong to it, not two separate paragraphs.
  assert.equal((body.match(/doc\.Push\(/g) || []).length, 1);
});

test('setupBody only SEEDS the engine state (en-US language, each pagination flag seeded to the OPPOSITE of what a later product write will ask for) -- it never measures the card\'s own question itself', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /GetRange\(\)\.GetTextPr\(\)/);
  assert.match(body, /SetLanguage\('en-US'\)/);
  assert.match(body, /anchorKeepNextSetRet/);
  // keepNext/keepLines/pageBreakBefore seeded to TRUE (so a later product OFF-write has something
  // real to transition); widowControl seeded to FALSE (REVERSED -- its ON direction is the
  // non-degenerate one, per formatting.cjs's own "widowControl alapbol BE van").
  assert.match(body, /'SetKeepNext',\s*true\)/);
  assert.match(body, /'SetKeepLines',\s*true\)/);
  assert.match(body, /'SetPageBreakBefore',\s*true\)/);
  assert.match(body, /'SetWidowControl',\s*false\)/);
  // and NOT the opposite seed direction for any of the four (that would make BOTH directions
  // degenerate on the SAME flag).
  assert.ok(!/'SetKeepNext',\s*false\)/.test(body));
  assert.ok(!/'SetKeepLines',\s*false\)/.test(body));
  assert.ok(!/'SetPageBreakBefore',\s*false\)/.test(body));
  assert.ok(!/'SetWidowControl',\s*true\)/.test(body));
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

test('attrNamesOf: every w:*="..." attribute name on a tag, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.attrNamesOf('<w:lang w:val="en-US"/>'), ['val']);
  assert.deepEqual(h.attrNamesOf('<w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/>'), ['val', 'eastAsia', 'bidi']);
  // NEG. KONTROLL: null/empty input -> empty array, never a throw.
  assert.deepEqual(h.attrNamesOf(null), []);
  assert.deepEqual(h.attrNamesOf(''), []);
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

/**
 * v3: the EXACT shape a LIVE run on prod found -- a pagination flag's own `w:val="false"` tag IS
 * present, and a presence-only reader reports it as `true`. This reproduces that bug on a synthetic
 * fixture and proves the fixed reader distinguishes it from every other case: bare tag (OOXML's own
 * default-true shorthand), `w:val="true"`, and the tag's full absence.
 */
test('storedParasIn: a pagination flag\'s w:val decides its boolean -- an explicit w:val="false" tag (PRESENT, but false) must read as false, not true (the exact v2 LIVE-run bug)', { skip }, () => {
  const h = require(HARNESS);
  const para = text => `<w:body><w:p><w:pPr>${text}</w:pPr><w:r><w:t>x</w:t></w:r></w:p></w:body>`;
  for (const tag of ['keepNext', 'keepLines', 'pageBreakBefore']) {
    const explicitFalse = h.storedParasIn(para(`<w:${tag} w:val="false"/>`))[0];
    assert.equal(explicitFalse.pPr[tag], false, `${tag} w:val="false" must read as false`);
    assert.equal(explicitFalse.pPr[`${tag}Present`], true, `${tag} w:val="false" is still PRESENT`);
    assert.equal(explicitFalse.pPr[`${tag}Val`], 'false', `${tag} must report the raw val`);

    const explicitZero = h.storedParasIn(para(`<w:${tag} w:val="0"/>`))[0];
    assert.equal(explicitZero.pPr[tag], false, `${tag} w:val="0" must also read as false`);

    const bareTrue = h.storedParasIn(para(`<w:${tag}/>`))[0];
    assert.equal(bareTrue.pPr[tag], true, `${tag} bare tag (no w:val) is OOXML's own default-true`);
    assert.equal(bareTrue.pPr[`${tag}Val`], null, `${tag} bare tag carries no val`);

    const explicitTrue = h.storedParasIn(para(`<w:${tag} w:val="true"/>`))[0];
    assert.equal(explicitTrue.pPr[tag], true, `${tag} w:val="true" must read as true`);

    const absent = h.storedParasIn(para(''))[0];
    assert.equal(absent.pPr[tag], false, `${tag} fully absent must read as false`);
    assert.equal(absent.pPr[`${tag}Present`], false, `${tag} fully absent is NOT present`);
  }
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
 * v3: `findRunByText` locates a SINGLE run by its OWN exact text, scanning every paragraph -- the
 * fix for the v2 language-round bug (a selector/lookup built from a MULTI-RUN paragraph's combined
 * text matched the whole paragraph, not the one run it meant). POZ across two different paragraphs
 * (not just two runs in one), and the exact run object (with its own `lang`) is returned, not just
 * a boolean.
 */
test('findRunByText: locates a single run by its own exact text across every paragraph, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const xml = '<w:body>'
    + '<w:p><w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>target</w:t></w:r><w:r><w:t>neighbor</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>other paragraph</w:t></w:r></w:p>'
    + '</w:body>';
  const paras = h.storedParasIn(xml);
  const targetHit = h.findRunByText(paras, 'target');
  assert.ok(targetHit);
  assert.equal(targetHit.run.text, 'target');
  assert.equal(targetHit.run.lang, 'en-US');
  assert.equal(targetHit.para, paras[0]);

  const neighborHit = h.findRunByText(paras, 'neighbor');
  assert.ok(neighborHit);
  assert.equal(neighborHit.para, paras[0]);
  // the combined paragraph text ("targetneighbor") must NEVER match a lookup for either run alone.
  assert.equal(h.findRunByText(paras, 'targetneighbor'), null);
  assert.equal(h.findRunByText(paras, 'nonexistent'), null);
});

test('injectNoProofXml: inserts <w:noProof/> into the matched run only -- open/close rPr, self-closing rPr, no-rPr, already-present, and the run-not-found NEG', { skip }, () => {
  const h = require(HARNESS);
  const withOpenClose = '<w:body><w:p><w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>target</w:t></w:r></w:p></w:body>';
  const out1 = h.injectNoProofXml(withOpenClose, 'target');
  assert.match(out1, /<w:rPr><w:b w:val="1"\/><w:noProof\/><\/w:rPr>/);

  const withSelfClose = '<w:body><w:p><w:r><w:rPr/><w:t>target2</w:t></w:r></w:p></w:body>';
  const out2 = h.injectNoProofXml(withSelfClose, 'target2');
  assert.match(out2, /<w:rPr><w:noProof\/><\/w:rPr>/);

  const withNoRpr = '<w:body><w:p><w:r><w:t>target3</w:t></w:r></w:p></w:body>';
  const out3 = h.injectNoProofXml(withNoRpr, 'target3');
  assert.match(out3, /<w:r><w:rPr><w:noProof\/><\/w:rPr><w:t>target3<\/w:t>/);

  const alreadyPresent = '<w:body><w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>target4</w:t></w:r></w:p></w:body>';
  assert.equal(h.injectNoProofXml(alreadyPresent, 'target4'), alreadyPresent);

  // NEG. KONTROLL: no run with the given text -> throws, never silently no-ops.
  assert.throws(() => h.injectNoProofXml(withOpenClose, 'nonexistent'), /no run with text/);

  // a SECOND run elsewhere with the same rPr shape is NOT touched -- only the text-matched run is.
  const two = '<w:body><w:p><w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>other</w:t></w:r><w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>target5</w:t></w:r></w:p></w:body>';
  const out5 = h.injectNoProofXml(two, 'target5');
  const paras = h.storedParasIn(out5);
  assert.equal(paras[0].runs[0].noProof, false);
  assert.equal(paras[0].runs[1].noProof, true);
});

/**
 * roundOutcomeFailures() checks ok:false/found:false, receipt.ok===false, receipt.code===
 * REFUSED_SHAPE / receipt.stage===PRE_DISPATCH, POZ+NEG on every axis independently -- the GH #403
 * reviewer's own refinement, carried forward through GH #408/#409/#412, EXTENDED in v4 (found by a
 * LIVE run on prod): a receipt can be `ok:false` with a RUNTIME failure code/status (e.g.
 * `OPERATION_FAILED`/`['FAILED']`) that is neither REFUSED_SHAPE nor PRE_DISPATCH -- the exact
 * shape a LIVE run surfaced on the v3 language round, reproduced here verbatim.
 */
test('roundOutcomeFailures flags ok:false/found:false AND receipt.code===REFUSED_SHAPE / receipt.stage===PRE_DISPATCH / receipt.ok===false, POZ+NEG', { skip }, () => {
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
  // v4: the EXACT shape a LIVE run found -- ok:false, but neither REFUSED_SHAPE nor PRE_DISPATCH.
  const runtimeFailedReceipt = { ok: false, code: 'OPERATION_FAILED', reason: 'operation s0: format-target-not_found', statuses: ['FAILED'] };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: runtimeFailedReceipt }), [runtimeFailedReceipt]);
  // NEG: an ok:true receipt with a non-APPLIED status (e.g. idempotence's SATISFIED no-op) must NOT be flagged.
  const satisfiedReceipt = { ok: true, code: 'OK', statuses: ['SATISFIED'] };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true }, receipt: satisfiedReceipt }), []);
});

test('formatTextStep / formatTextMatchStep / insertAfterStep / insertBeforeStep produce the CONFIRMED step shapes', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.formatTextStep('x', { bold: true }), { intent: 'format_text', selector: { text: 'x' }, format: { bold: true } });
  assert.deepEqual(h.formatTextMatchStep('whole paragraph', 'one run', { language: 'de-DE' }),
    { intent: 'format_text', selector: { text: 'whole paragraph' }, matchText: 'one run', format: { language: 'de-DE' } });
  assert.deepEqual(h.insertAfterStep('x', 'y'), { intent: 'insert_paragraph_after', selector: { text: 'x' }, text: 'y' });
  assert.deepEqual(h.insertBeforeStep('x', 'y'), { intent: 'insert_paragraph_before', selector: { text: 'x' }, text: 'y' });
});

test('P_LANG_PARAGRAPH is exactly the concatenation storedParasIn would compute for that paragraph\'s own text', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.P_LANG_PARAGRAPH, `${h.P_LANG_TARGET}${h.P_LANG_NEIGHBOR}`);
});

/**
 * The mandatory lesson, applied from the start here (per the card's own explicit re-statement):
 * every round step this harness sends to the product passes the product's OWN pre-dispatch
 * validation, offline, GREEN on the harness's own step-builders; RED controls reproduce plausible
 * wrong shapes for each intent used here and must still be refused.
 */
test('every round step passes the product pre-dispatch validation (GREEN), including the 8-step pagination batch and the language step, BOTH through format_text (v2 review fix)', { skip }, async () => {
  const h = require(HARNESS);
  const paginationSteps = [
    h.formatTextStep(h.P_KN_PLAIN, { keepNext: true }),
    h.formatTextStep(h.P_KN_SEEDED_ON, { keepNext: false }),
    h.formatTextStep(h.P_KL_PLAIN, { keepLines: true }),
    h.formatTextStep(h.P_KL_SEEDED_ON, { keepLines: false }),
    h.formatTextStep(h.P_PB_PLAIN, { pageBreakBefore: true }),
    h.formatTextStep(h.P_PB_SEEDED_ON, { pageBreakBefore: false }),
    h.formatTextStep(h.P_WC_SEEDED_OFF, { widowControl: true }),
    h.formatTextStep(h.P_WC_PLAIN, { widowControl: false }),
  ];
  const cases = [
    ['pagination 8-step batch', paginationSteps],
    ['format_text (language de-DE) on the TARGET RUN via matchText, paragraph as selector (v4 fix)', [h.formatTextMatchStep(h.P_LANG_PARAGRAPH, h.P_LANG_TARGET, { language: 'de-DE' })]],
    ['insert_paragraph_after', [h.insertAfterStep(h.P_ANCHOR, h.P_ANCHOR_AFTER_SIBLING)]],
    ['insert_paragraph_before', [h.insertBeforeStep(h.P_ANCHOR, h.P_ANCHOR_BEFORE_SIBLING)]],
  ];
  for (const [label, steps] of cases) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
});

test('RED CONTROL: a pagination flag sent as a non-boolean is refused pre-dispatch (formatting.cjs: "a real boolean only, never coerced")', { skip }, async () => {
  const h = require(HARNESS);
  const badPagination = await validationStage([h.formatTextStep(h.P_RED_PAGINATION, { pageBreakBefore: 'yes' })]);
  assert.equal(badPagination.stage, 'PRE_DISPATCH');
  const badPagination2 = await validationStage([h.formatTextStep(h.P_RED_PAGINATION, { widowControl: 1 })]);
  assert.equal(badPagination2.stage, 'PRE_DISPATCH');
  // insert_paragraph_before without text.
  const noText = await validationStage([{ intent: 'insert_paragraph_before', selector: { text: h.P_ANCHOR } }]);
  assert.equal(noText.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_LANG_TARGET', 'P_LANG_NEIGHBOR', 'P_LANG_PARAGRAPH', 'P_KN_PLAIN', 'P_KN_SEEDED_ON',
    'P_KL_PLAIN', 'P_KL_SEEDED_ON', 'P_PB_PLAIN', 'P_PB_SEEDED_ON', 'P_WC_SEEDED_OFF', 'P_WC_PLAIN',
    'P_ANCHOR_PLAIN', 'P_ANCHOR_DE', 'P_ANCHOR', 'P_ANCHOR_AFTER_SIBLING', 'P_ANCHOR_BEFORE_SIBLING',
    'P_NOPROOF_DISCOVERY', 'P_NOPROOF_INJECT_TARGET', 'P_NOPROOF_INJECT_NEIGHBOR', 'P_WITNESS', 'P_RED_PAGINATION'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});

test('WRITES_VIA is selectable without rewriting the call site (v2 review point 4): EURO_DOCX_WRITE_VIA_BIN gates between the in-process handler and the registered docx_execute_task binary path', { skip }, () => {
  const src = require('node:fs').readFileSync(require.resolve(HARNESS), 'utf8');
  assert.match(src, /EURO_DOCX_WRITE_VIA_BIN/);
  assert.match(src, /docx_execute_task/);
  assert.match(src, /gateLib\.productProcess/);
});
