'use strict';

/**
 * GH #401 (section page numbering) + GH #402 (header/footer PAGE/NUMPAGES) U2: offline-only
 * checks on test/live/docx-gh401-gh402-page-numbering.live.cjs -- the file itself needs a real DS
 * session and is NOT run here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');
const { createDocxWriteTool } = require('../../src/server/docx-write-tools.cjs');
const { createSessionGate } = require('../../src/server/session-gate.cjs');

const HARNESS = '../live/docx-gh401-gh402-page-numbering.live.cjs';
const skip = needsPrivate('test/live/docx-gh401-gh402-page-numbering.live.cjs');

test('setupBody / discoveryBody / updateAllFieldsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.discoveryBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
});

/**
 * The card's own build-order hazard, generalised from the #397 v2 lesson (the TOC built before
 * its headings existed) and the confirmed section-break-insert.cjs mechanics: section 0's own
 * content (headers/footers/activation) must be built BEFORE doc.CreateSection() is called, and the
 * section-1 body paragraph (whose own GetSection() resolves section 1) must be pushed AFTER.
 */
test('setupBody builds section 0 fully, then CreateSection(), then pushes the section-1 body paragraph', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  const s0DefaultFooterIdx = body.indexOf(JSON.stringify(h.P_S0_DEFAULT_FTR));
  const createSectionIdx = body.indexOf('doc.CreateSection(bodyS0)');
  const s1BodyPushIdx = body.indexOf(JSON.stringify(h.P_S1_BODY_TEXT));
  const sec1GetSectionIdx = body.indexOf('bodyS1.GetSection()');
  assert.ok(s0DefaultFooterIdx > -1 && createSectionIdx > -1 && s1BodyPushIdx > -1 && sec1GetSectionIdx > -1, 'all four markers must be present');
  assert.ok(s0DefaultFooterIdx < createSectionIdx, 'section 0 content must be built before CreateSection()');
  assert.ok(createSectionIdx < s1BodyPushIdx, 'CreateSection() must run before the section-1 body paragraph is pushed');
  assert.ok(s1BodyPushIdx < sec1GetSectionIdx, 'the section-1 body paragraph must be pushed before its own GetSection() is read');
});

/**
 * The confirmed header-footer.cjs write sequence: activation (SetTitlePage/SetEvenAndOddHdrFtr)
 * comes AFTER the part already holds its content, never before -- "content before activation".
 */
test('setupBody activates title/even-odd AFTER section 0\'s own header/footer content is built, not before', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  // the FIRST AddPageNumber() call belongs to section 0's own footer-building (section 1's own
  // AddPageNumber() call, built AFTER activation, intentionally comes LATER in the script -- so the
  // check anchors on the FIRST occurrence, section 0's own content, not the globally-last one).
  const firstHfBuildIdx = body.indexOf('AddPageNumber()');
  const titleActivateIdx = body.indexOf('SetTitlePage(true)');
  const evenActivateIdx = body.indexOf('SetEvenAndOddHdrFtr(true)');
  assert.ok(firstHfBuildIdx > -1 && titleActivateIdx > -1 && evenActivateIdx > -1);
  assert.ok(titleActivateIdx > firstHfBuildIdx, 'title-page activation must come after section 0\'s header/footer content is built');
  assert.ok(evenActivateIdx > firstHfBuildIdx, 'even/odd activation must come after section 0\'s header/footer content is built');
  // and activation must come BEFORE section 1 is even created -- it is section 0's own flag.
  const createSectionIdx = body.indexOf('doc.CreateSection(bodyS0)');
  assert.ok(titleActivateIdx < createSectionIdx && evenActivateIdx < createSectionIdx, 'activation is section 0\'s own step, before CreateSection()');
});

/**
 * Every header/footer-builder call site in setupBody() must produce a UNIQUE generated-script
 * variable/result-key per section -- a collision (section 0 and section 1 both using e.g.
 * `footer_default`/`result.footer_default`) would be a `let` redeclaration SyntaxError in the
 * SAME generated function scope. This is exactly the bug class this file's own helper function
 * (hfBuildStatement, taking a `secPrefix`) was built to avoid.
 */
test('setupBody never redeclares a header/footer-builder variable across section 0 and section 1', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  const declared = [...body.matchAll(/\blet\s+([A-Za-z0-9_]+)P\s*=\s*null;/g)].map(m => m[1]);
  assert.ok(declared.length >= 8, `expected at least 8 header/footer-builder declarations (6 for section 0 + 2 for section 1), got ${declared.length}`);
  assert.equal(new Set(declared).size, declared.length, `every header/footer-builder variable name must be declared exactly once -- duplicates: ${declared.filter((v, i) => declared.indexOf(v) !== i).join(', ')}`);
  // every one of the generated vm.Script()s above already proves this doesn't throw at parse time
  // (a duplicate `let` in the SAME function scope is a SyntaxError) -- this test additionally names
  // WHICH variables would collide, if it ever regresses.
});

test('discoveryBody enumerates a real ApiSection instance\'s own prototype, filtering for number/format/roman/pgNum-like names', { skip }, () => {
  const h = require(HARNESS);
  const body = h.discoveryBody();
  assert.match(body, /doc\.GetFinalSection\(\)/, 'must get a real section instance to enumerate from');
  assert.match(body, /getOwnPropertyNames\(Object\.getPrototypeOf\(/, 'must enumerate the prototype, not the instance\'s own properties');
  assert.match(body, /\/num\/i/);
  assert.match(body, /\/fmt\/i/);
  assert.match(body, /\/roman\/i/);
  assert.match(body, /\/pgnum\/i/);
});

test('updateAllFieldsBody calls UpdateAllFields with the confirmed an internal branch argument, reused from GH #397/#398', { skip }, () => {
  const h = require(HARNESS);
  assert.match(h.updateAllFieldsBody(), /UpdateAllFields\(false\)/);
});

/**
 * roundOutcomeFailures() reused verbatim from the GH #398 v2 / GH #399-#400 lesson (an ok:false
 * call result must be treated as not-measured, same as found:false). Covered here with synthetic
 * shapes, POZ+NEG.
 */
test('roundOutcomeFailures flags ok:false or found:false in callResult/callResult1/callResult2, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), []);
  assert.deepEqual(h.roundOutcomeFailures({}), []);
  assert.deepEqual(h.roundOutcomeFailures({ callResult: { ok: true, found: true } }), []);
  const thrown = { ok: false, error: 'boom' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown]);
  const notFound = { ok: true, found: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: notFound }), [notFound]);
  assert.deepEqual(h.roundOutcomeFailures({ callResult1: { ok: true }, callResult2: { ok: true } }), []);
});

test('setPageSetupStep / editFooterStep produce the CONFIRMED step shapes (section {index,of}, margins / paragraph {index,of})', { skip }, () => {
  const h = require(HARNESS);
  const ps = h.setPageSetupStep(1, 2, { top: 1, right: 2, bottom: 3, left: 4 });
  assert.deepEqual(ps, { intent: 'set_page_setup', section: { index: 1, of: 2 }, margins: { top: 1, right: 2, bottom: 3, left: 4 } });
  // measured LIVE: the default part is addressed by OMITTING variant ('default' is refused pre-dispatch)
  const ef = h.editFooterStep(1, 2, 'default', 0, 1, 'x');
  assert.deepEqual(ef, { intent: 'edit_footer', section: { index: 1, of: 2 }, paragraph: { index: 0, of: 1 }, text: 'x' });
  assert.equal(h.editFooterStep(0, 2, 'even', 0, 1, 'x').variant, 'even');
});

// The product's own pre-dispatch validation runs BEFORE any driver is touched: a throwing createDriver
// discriminates 'shape accepted' (stage moves past PRE_DISPATCH) from 'shape refused' (stage stays PRE_DISPATCH).
function validationStage(steps) {
  const tool = createDocxWriteTool({ configSource: null, gate: createSessionGate(), createDriver: () => { throw new Error('must not be reached'); } });
  return tool.handler({ fileId: '1', task: { id: 't', steps } });
}

test('every write step passes the product pre-dispatch validation; RED: variant "default" is refused', { skip }, async () => {
  const h = require(HARNESS);
  for (const [label, steps] of [
    ['set_page_setup margins', [h.setPageSetupStep(1, 2, { top: 1001, right: 1102, bottom: 1203, left: 1304 })]],
    ['edit_footer default part', [h.editFooterStep(1, 2, 'default', 0, 1, 'x')]],
  ]) {
    const r = await validationStage(steps);
    assert.notEqual(r.stage, 'PRE_DISPATCH', `${label}: refused pre-dispatch (code=${r.code}, reason=${r.reason})`);
  }
  const red = await validationStage([{ intent: 'edit_footer', section: { index: 1, of: 2 }, variant: 'default', paragraph: { index: 0, of: 1 }, text: 'x' }]);
  assert.equal(red.stage, 'PRE_DISPATCH');
});

test('every fixture label/text constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_S0_DEFAULT_HDR', 'P_S0_DEFAULT_FTR', 'P_S0_TITLE_HDR', 'P_S0_TITLE_FTR',
    'P_S0_EVEN_HDR', 'P_S0_EVEN_FTR', 'P_S0_BODY_TEXT', 'P_S1_DEFAULT_HDR', 'P_S1_DEFAULT_FTR',
    'P_S1_BODY_TEXT'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/text must be distinct');
});
