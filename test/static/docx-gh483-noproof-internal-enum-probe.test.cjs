'use strict';

/**
 * GH #483 U2a: offline-only checks on test/live/docx-gh483-noproof-internal-enum-probe.live.cjs --
 * the harness itself needs a real DS session and is NOT run here. Coverage: the module loads
 * cleanly, the raw callCommand bodies parse as valid JS (vm.Script syntax check, wrapped in a
 * function the SAME way the sibling GH #482 static test already does -- they only ever run inside
 * the DS Builder sandbox, never here), and the enumeration LOGIC itself (name-matching, the
 * depth-2 own-field walk, "call vs. name-only") run against FAKE hosts via `new Function`, the
 * SAME convention test/acceptance/gh377-docx-edit-delete-note.test.cjs already uses for
 * notes.cjs's own command bodies.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh483-noproof-internal-enum-probe.live.cjs';
const GH427 = '../live/docx-gh427-run-language-pagination-noproof.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh483-noproof-internal-enum-probe.live.cjs',
  'test/live/docx-gh427-run-language-pagination-noproof.live.cjs',
);

test('the harness module loads cleanly -- every require it makes resolves', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('the harness exports the full set it promises (no silent rename)', { skip }, () => {
  const h = require(HARNESS);
  for (const k of ['main', 'enumBody', 'injectReadBodyWith', 'ENUM_HELPER_JS', 'P_ENUM_TARGET']) {
    assert.ok(Object.prototype.hasOwnProperty.call(h, k), `missing export: ${k}`);
  }
});

test('the harness reuses GH #427\'s own noProofInjectSetupBody/injectNoProofXml -- never reimplements the injection fixture', { skip }, () => {
  const src = require('node:fs').readFileSync(require.resolve(HARNESS), 'utf8');
  assert.match(src, /gh427\.noProofInjectSetupBody\(\)/);
  assert.match(src, /gh427\.injectNoProofXml\(/);
  // negative: it does not re-declare its OWN raw-injection helper (would be a silent duplicate)
  assert.equal(/function injectNoProofXml/.test(src), false);
});

// ---- raw callCommand bodies parse as valid JS (vm.Script syntax check) --------------------------

test('enumBody() parses as valid JS', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.enumBody()}})`));
});

test('injectReadBodyWith() parses as valid JS', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.injectReadBodyWith('a', 'b')}})`));
});

// ---- the enumeration LOGIC itself, run against FAKE hosts via `new Function` --------------------

/** a fake ApiTextPr-shaped host: ONE matched method on its OWN prototype (`GetNoProof`, never
 * called by ROUND_ENUM's own body -- name only), and ONE nested object field (`_wrapped`) whose
 * OWN prototype carries a differently-named matched field (`spellCheckFlag`) -- proving the
 * depth-2 walk finds a match that is NOT at the top level. */
function fakeTextPrHost() {
  function Wrapped() {}
  Wrapped.prototype.spellCheckFlag = undefined;
  const wrapped = new Wrapped();
  wrapped.spellCheckFlag = true;
  function TextPr() {}
  TextPr.prototype.GetNoProof = function () { return 'SHOULD-NOT-BE-CALLED'; };
  const host = new TextPr();
  host._wrapped = wrapped;
  host.plainField = 'irrelevant';
  return host;
}

test('ROUND_ENUM logic (enumBody, run offline against a fake Api): finds the top-level prototype match by NAME only (never calls it), and finds the depth-2 nested match', { skip }, () => {
  const h = require(HARNESS);
  const calls = [];
  const run = { GetClassType: () => 'run', pr: fakeTextPrHost(), AddText: t => calls.push(`add-text:${t}`), GetRange: () => ({ GetTextPr: () => run.pr }) };
  const Api = {
    GetDocument: () => ({ Push: () => calls.push('push') }),
    CreateParagraph: () => ({ AddElement: () => calls.push('add-el') }),
    CreateRun: () => run,
  };
  const outcome = new Function('Api', `${h.enumBody()}`)(Api);
  assert.equal(outcome.ok, true, JSON.stringify(outcome));
  const tp = outcome.result.apiTextPr;
  assert.ok(tp.matchedTopLevel.includes('GetNoProof'), JSON.stringify(tp.matchedTopLevel));
  const topVal = tp.topLevelValues.find(x => x.name === 'GetNoProof');
  assert.equal(topVal.read.kind, 'function-not-called', 'ROUND_ENUM must never CALL a matched method, only name it');
  const nested = tp.nested.find(n => n.field === '_wrapped');
  assert.ok(nested, 'the depth-2 walk must find the nested _wrapped field');
  assert.ok(nested.matched.includes('spellCheckFlag'));
});

/** a fake run-pair host for ROUND_INJECT: the TARGET run's TextPr has a matched method that
 * returns a REAL value when called; the NEIGHBOR run's TextPr has the SAME-named method
 * returning a DIFFERENT value -- proving the POS/NEG side-by-side read actually discriminates. */
function fakeRunPair(targetText, neighborText) {
  function mkRun(text, noProofVal) {
    function TextPr() {}
    TextPr.prototype.GetNoProof = function () { return noProofVal; };
    const tp = new TextPr();
    const run = { GetClassType: () => 'run', GetText: () => text, GetRange: () => ({ GetTextPr: () => tp }) };
    return run;
  }
  const target = mkRun(targetText, true);
  const neighbor = mkRun(neighborText, false);
  const para = { GetClassType: () => 'paragraph', GetElementsCount: () => 2, GetElement: i => [target, neighbor][i] };
  const doc = { GetElementsCount: () => 1, GetElement: () => para };
  return { Api: { GetDocument: () => doc } };
}

test('ROUND_INJECT logic (injectReadBodyWith, run offline against a fake Api): finds BOTH runs by their OWN text and CALLS the matched method, reading DIFFERENT values for target vs neighbor', { skip }, () => {
  const h = require(HARNESS);
  const { Api } = fakeRunPair('t', 'n');
  const outcome = new Function('Api', h.injectReadBodyWith('t', 'n'))(Api);
  assert.equal(outcome.ok, true, JSON.stringify(outcome));
  const targetTp = outcome.result.target.apiTextPr;
  const neighborTp = outcome.result.neighbor.apiTextPr;
  const targetVal = targetTp.topLevelValues.find(x => x.name === 'GetNoProof');
  const neighborVal = neighborTp.topLevelValues.find(x => x.name === 'GetNoProof');
  assert.equal(targetVal.read.kind, 'called');
  assert.equal(targetVal.read.value, 'true');
  assert.equal(neighborVal.read.value, 'false');
  assert.notEqual(targetVal.read.value, neighborVal.read.value, 'the whole point of the POS/NEG pair: the two values must be able to differ');
});

test('ROUND_INJECT logic: a run that is NOT found reports run-not-found, never a guessed empty match list', { skip }, () => {
  const h = require(HARNESS);
  const { Api } = fakeRunPair('t', 'n');
  const outcome = new Function('Api', h.injectReadBodyWith('does-not-exist', 'n'))(Api);
  assert.equal(outcome.ok, true, JSON.stringify(outcome));
  assert.equal(outcome.result.target.error, 'run-not-found');
});
