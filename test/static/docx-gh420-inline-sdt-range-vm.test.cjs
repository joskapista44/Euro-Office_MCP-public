'use strict';

/**
 * GH #420 (LIVE finding, round 7, prod /7): a control-only paragraph (its one and only element
 * an inlineLvlSdt) has NEITHER GetContent NOR GetText (round 6's GetContent() guess was wrong --
 * that accessor belongs to a block-level control / table cell / shape). The MEASURED accessor is
 * the control's own GetRange(), called with NO ARGUMENTS -- it returns the control's full-text
 * range, and that range's GetText() matched the control's whole text exactly (GetRange(0, n) was
 * separately measured to be off by one at the far end and is never used). This is OFFLINE
 * coverage of round 7's fix (paragraph-lookup.cjs's inlineSdtContentRangeOf, used both directly
 * and via text.cjs's own exactRange fallback) against a scripted fake matching that MEASURED
 * shape (never a real DS): the REAL text.cjs commandBody runs via vm, the same pattern
 * test/static/gh311-312-docx-paragraph-lookup-vm.test.cjs already uses for the plain-run case.
 *
 * GH #420 U2 round 15 (the round 15 design decision): round 12's guard means classify() never
 * actually lets a control-bearing dispatch reach commandBody for most shapes any more -- these
 * tests call commandBody DIRECTLY (bypassing classify), so they still probe "what commandBody's
 * own algorithm does against this shape", now including round 15's own early, control-preserving
 * branch. The fake below gained the control's own child run (GetElementsCount/GetElement/
 * ClearContent/AddText) and GetLock() -- round 15's branch, unlike round 7's fix, needs to see
 * INSIDE the control, not just its whole-text range.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const text = require('../../src/adapters/docx/families/text.cjs');

/** A paragraph whose ONLY element is an inline content control, modeled on the round-7 LIVE
 * measurement: the control exposes GetRange() with NO arguments (returning its own full-text
 * range), and NEITHER GetContent NOR GetText -- a caller that tries either of those correctly
 * sees `typeof ... !== 'function'` and skips it, never a thrown exception standing in for an
 * absent method. The paragraph-level GetRange() is modeled the same way round 5 measured it:
 * present, but never addressable (the SAME shape a genuinely-unaddressable range presents to a
 * caller checking `r && r.GetText() === text`), so every caller here reaches the inline-control
 * fallback, never an accidental pass through the plain path.
 *
 * GH #420 U2 round 15: `runElements` models the control's OWN children -- by default exactly one
 * plain text run (so the control's whole-range text and its one run's text are the SAME backing
 * `sdtText`, the same way a real engine's whole-control range reflects its run's content), the
 * shape round 15's new branch requires to even attempt the ClearContent+AddText primitive. Pass
 * `runElements: []` to model the round-7-era fake's OWN gap (no child elements modeled at all) for
 * the tests that specifically probe round 15's own run-shape refusal; pass `lock` to probe the
 * content-locked refusal. */
function editorWithInlineSdtControl(initialText, { runElements = 'default', lock = null } = {}) {
  let sdtText = initialText;
  const textPrOf = {};
  const makeWholeRange = () => ({
    GetText: () => sdtText,
    GetTextPr: () => textPrOf,
    SetTextPr: pr => (pr === textPrOf ? true : null),
    AddText: (t, pos) => {
      if (pos !== 'before') return false;
      sdtText = t + sdtText;
      return true;
    },
    Delete: () => { sdtText = ''; return true; },
  });
  const run = {
    GetClassType: () => 'run',
    GetText: () => sdtText,
    ClearContent: () => { sdtText = ''; return true; },
    AddText: t => { sdtText += t; return true; },
  };
  const children = runElements === 'default' ? [run] : runElements;
  const sdtElement = {
    GetClassType: () => 'inlineLvlSdt',
    GetRange: () => makeWholeRange(),
    GetLock: () => lock,
    GetElementsCount: () => children.length,
    GetElement: i => children[i],
  };
  const paragraph = {
    GetClassType: () => 'paragraph',
    GetText: () => sdtText,
    GetElementsCount: () => 1,
    GetElement: () => sdtElement,
    GetRange: () => ({ GetText: () => '\u0000UNREACHABLE\u0000' }),
    GetParaPr: () => null,
  };
  const doc = { GetElementsCount: () => 1, GetElement: () => paragraph };
  return { Api: { GetDocument: () => doc }, getSdtText: () => sdtText };
}

function rewriteOn(initialText, oldText, newText, opts) {
  const e = editorWithInlineSdtControl(initialText, opts);
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const body = text.commandBody(oldText, newText);
  const outcome = vm.runInContext(`(function(){ ${body} })()`, sandbox);
  return { outcome, sdtText: e.getSdtText() };
}

/*
 * SUPERSEDED by GH #420 U2 round 15 (the round 15 design decision): this exact shape -- a
 * paragraph whose SOLE content is one plain, unlocked rich-text inline control -- is now caught
 * by round 15's OWN early branch in commandBody, BEFORE the old unitRangeOf/exactRange dance this
 * test used to document a (named, but still mutating) rollback failure for. The control-
 * preserving ClearContent+AddText primitive now runs instead, and succeeds cleanly: no
 * concatenation, no partial rollback, no mutated-but-not-rolled-back state. The OLD gap this test
 * used to pin (AddText('before') on a whole-control range leaves it mutated when the rollback's
 * own re-lookup also fails) is now UNREACHABLE for this shape specifically -- it would still
 * apply to any OTHER path that still uses the destructive dance against a control (there is none,
 * by construction: every control this paragraph-enumeration sees takes round 15's branch or
 * refuses before reaching AddText at all).
 */
test('GH #420 U2 round 15: the control-preserving primitive (ClearContent+AddText on the control\'s own run) succeeds cleanly for this exact shape -- no longer the old mutate-without-rollback gap', () => {
  const { outcome, sdtText } = rewriteOn('GH420 control text', 'GH420 control text', 'GH420 REWRITTEN');
  assert.equal(outcome, 'ok');
  assert.equal(sdtText, 'GH420 REWRITTEN', 'the control\'s own run was cleared and re-added in place -- never the old prepend-then-fail-to-relocate dance');
});

test('GH #420 U2 round 15, RED CONTROL: the round-7-era fake (no child elements modeled on the control at all) is refused by the new run-shape check, zero mutation -- never silently treated as "no run, nothing to preserve"', () => {
  const { outcome, sdtText } = rewriteOn('GH420 control text', 'GH420 control text', 'GH420 REWRITTEN', { runElements: [] });
  assert.equal(outcome, 'rewrite-live-control-run-shape-unsupported');
  assert.equal(sdtText, 'GH420 control text', 'unchanged -- the run-shape check runs BEFORE ClearContent, so nothing was ever mutated');
});

test('GH #420 U2 round 15, RED CONTROL: a content-locked control (sdtContentLocked) is refused, zero mutation, even though the shape is otherwise eligible', () => {
  const { outcome, sdtText } = rewriteOn('GH420 control text', 'GH420 control text', 'GH420 REWRITTEN', { lock: 'sdtContentLocked' });
  assert.equal(outcome, 'rewrite-live-control-content-locked');
  assert.equal(sdtText, 'GH420 control text');
});

test('NEG: a genuine text divergence (the target is not actually in the control) still refuses, at the paragraph-text gate above unitRangeOf -- never a guessed match', () => {
  const { outcome, sdtText } = rewriteOn('GH420 control text', 'does not exist', 'GH420 REWRITTEN');
  assert.equal(outcome, 'rewrite-live-paragraph-not-found', 'unitOf() itself finds no paragraph whose text contains this unit -- refused before unitRangeOf/exactRange are ever reached');
  assert.equal(sdtText, 'GH420 control text', 'unchanged -- no mutation attempted on a refusal');
});

test('NEG (round 17): a target that is only PART of the control\'s own text matches NO control live, AND this fake has no plain-run element at the paragraph level (GetElementsCount is 1, the control only) -- refused by round 17\'s own terminal reason, never a guessed partial range and never the old unconditional fallthrough to the generic dance round 16 used (that fallthrough is gone: it was never reliable for a control-bearing paragraph, which is exactly the live finding round 17 responds to)', () => {
  const { outcome, sdtText } = rewriteOn('Prefix MIDDLE Suffix', 'MIDDLE', 'REPLACED-WORD');
  assert.equal(outcome, 'rewrite-live-control-paragraph-unresolved-target', 'neither the plain-run primitive (no run element exists on this fake\'s paragraph to search) nor the whole-paragraph split (targetText is not the full paragraph text) resolves this shape -- refused, named, before any mutating call; on a REAL paragraph with a genuine plain run holding this text, round 17\'s plain-run primitive is what resolves it instead (see test/acceptance/gh420-rewrite-content-control-preserve.test.cjs for that coverage, and the live harness\'s own PARTIAL_TEXT probe for the live proof)');
  assert.equal(sdtText, 'Prefix MIDDLE Suffix', 'unchanged -- no mutation attempted on a refusal');
});

test('GH #420 U2 round 15: a whole-control delete (empty replacement) is explicitly OUT OF SCOPE for the control-preserving branch -- refused, named, zero mutation, never the old silent range.Delete()', () => {
  const { outcome, sdtText } = rewriteOn('GH420 control text', 'GH420 control text', '');
  assert.equal(outcome, 'rewrite-live-control-empty-replacement-unsupported', 'the round 15 design decision only covers a NON-empty replacement -- emptying a control\'s content is a different operation this round does not implement, and the new branch refuses it by name rather than falling through to the old, unprotected range.Delete() path');
  assert.equal(sdtText, 'GH420 control text', 'unchanged -- this is the one behavioural difference from before round 15: a whole-control empty-replacement rewrite used to silently empty the control via the old destructive path (reachable only when classify\'s own guard was bypassed, as these direct commandBody tests do); it now refuses instead');
});

/**
 * GH #420 U2 round 17 (the round's own live finding): a paragraph with a PLAIN run on each side
 * of the control, modeled on the live fixture (mixedTextPlusControlSetupBody) that produced the
 * DISPATCHED_OUTCOME_UNKNOWN result this round responds to. Direct paragraph children only --
 * elementsOf(paragraph) never sees the control's OWN inner run, exactly like the real engine (a
 * control's children are only visible via its own GetElementsCount/GetElement, never the
 * paragraph's).
 */
// r24 (a LIVE finding, round r23's own follow-up): `supportsCreateRun` ('yes' | 'no-api' |
// 'create-throws' | 'addelement-throws') drives whether/how `Api.CreateRun`/`paragraph.AddElement`
// behave, so the split primitive's own NEW run-creation path (control at a paragraph edge, one
// side with no run at all) can be exercised offline both ways -- backward compatible: every
// pre-existing caller omits this option and gets the SAME 'yes' behaviour as before this round.
// `ghostPrefix`/`ghostSuffix` model text that CONTRIBUTES to paragraph.GetText() without any
// backing 'run'-classified element at all (e.g. a tab/break/bookmark the real engine's run
// classification does not recognise) -- the ONLY shape under which the whole-paragraph-split
// branch can be entered (targetText === the full text) while BOTH beforeRuns and afterRuns stay
// empty, which is what the split's own 'no-anchor-run' refusal is actually guarding against.
function editorWithMixedTextAndControl({ prefix = '', controlText = '', suffix = '', lock = null, supportsCreateRun = 'yes', ghostPrefix = '', ghostSuffix = '', createdRunAddTextFails = false } = {}) {
  let prefixText = prefix;
  let ctrlText = controlText;
  let suffixText = suffix;
  // a per-run formatting TAG (never a real TextPr object -- this fixture only proves WHICH run's
  // own tag a created run ends up carrying, never the engine's real property shape) so a test can
  // assert the created run cloned the correct SOURCE anchor's own formatting, not a default.
  const makeRun = (getSet, textPrTag) => ({
    GetClassType: () => 'run',
    GetText: () => getSet.get(),
    ClearContent: () => { getSet.set(''); return true; },
    AddText: t => { getSet.set(t); return true; },
    GetRange: () => ({ GetTextPr: () => textPrTag }),
    SetTextPr: pr => { getSet.setTextPr(pr); return true; },
  });
  const prefixRun = makeRun({ get: () => prefixText, set: v => { prefixText = v; }, setTextPr: () => {} }, 'PREFIX_PR');
  const suffixRun = makeRun({ get: () => suffixText, set: v => { suffixText = v; }, setTextPr: () => {} }, 'SUFFIX_PR');
  const controlRun = makeRun({ get: () => ctrlText, set: v => { ctrlText = v; }, setTextPr: () => {} }, 'CONTROL_PR');
  const makeWholeControlRange = () => ({ GetText: () => ctrlText });
  // r25 (a LIVE finding): the real engine hands back a FRESH wrapper object on every single
  // GetElement() call, never the SAME reference twice for the same underlying element -- this
  // fixture modeled the opposite (a cached array lookup) until now, which is exactly why it
  // stayed green offline while the real engine's cross-call object-identity comparisons
  // (beforeRuns/afterRuns/controlIdx, pre-r25) always saw an empty match. freshWrapperOf makes a
  // shallow copy of an object literal whose own methods all close over the SAME shared state (the
  // get/set closures above, never copied) -- identical behaviour, a different top-level
  // reference, every call.
  const freshWrapperOf = original => ({ ...original });
  const sdtElement = {
    GetClassType: () => 'inlineLvlSdt',
    GetRange: () => makeWholeControlRange(),
    GetLock: () => lock,
    GetElementsCount: () => 1,
    GetElement: () => freshWrapperOf(controlRun),
  };
  const children = [];
  if (prefix !== '') children.push(prefixRun);
  children.push(sdtElement);
  if (suffix !== '') children.push(suffixRun);
  const createdRuns = [];
  // computed from the LIVE `children` array (not the fixed prefix/ctrl/suffix closures) so a run
  // this round's own code creates and inserts is reflected immediately, the same as a real
  // engine's own GetText() would see it right after AddElement.
  const textOfChild = c => (c.GetClassType() === 'run' ? String(c.GetText() || '') : String(c.GetRange().GetText() || ''));
  const currentChildrenText = () => children.map(textOfChild).join('');
  const paragraph = {
    GetClassType: () => 'paragraph',
    // r22 DIAG2 LIVE finding: the real engine's paragraph.GetText() carries a trailing \r\n (the
    // paragraph mark) that this fixture did not model -- offline stayed green while the live
    // whole-paragraph split primitive refused on EVERY real document (targetText === paragraphFullText
    // never matched). Modeled here so a regression on the fix is caught offline, not only live.
    GetText: () => `${ghostPrefix}${currentChildrenText()}${ghostSuffix}\r\n`,
    GetElementsCount: () => children.length,
    // r25: a FRESH wrapper per call -- see freshWrapperOf's own comment, above.
    GetElement: i => (children[i] ? freshWrapperOf(children[i]) : children[i]),
    GetRange: () => ({ GetText: () => '\u0000UNREACHABLE\u0000' }),
    GetParaPr: () => null,
    AddElement: (el, idx) => {
      if (supportsCreateRun === 'addelement-throws') throw new Error('AddElement unavailable (fixture)');
      children.splice(idx, 0, el);
    },
    RemoveElement: idx => { children.splice(idx, 1); },
  };
  const doc = { GetElementsCount: () => 1, GetElement: () => paragraph };
  const api = { GetDocument: () => doc };
  if (supportsCreateRun === 'yes' || supportsCreateRun === 'addelement-throws') {
    api.CreateRun = () => {
      let own = '';
      let ownPr = null;
      const created = makeRun({ get: () => own, set: v => { own = v; }, setTextPr: pr => { ownPr = pr; } }, null);
      created.GetRange = () => ({ GetTextPr: () => ownPr });
      // r25: forces the CREATED run's own write to fail AFTER a genuine insertion, so the
      // rollback path (removeCreatedRunAt, index-tracked -- never a post-mutation
      // elementsOf(paragraph) identity search) gets exercised at all; no pre-existing test did.
      if (createdRunAddTextFails) created.AddText = () => false;
      createdRuns.push(created);
      return created;
    };
  } else if (supportsCreateRun === 'create-throws') {
    api.CreateRun = () => { throw new Error('CreateRun unavailable (fixture)'); };
  }
  // supportsCreateRun === 'no-api': Api.CreateRun is simply never defined -- the SAME shape a
  // pre-r24 engine (one this capability was never measured against) would present.
  return {
    Api: api,
    // r24: derived from the CURRENT children, by position relative to the control -- not the
    // fixed prefix/ctrl/suffix closures, which never see a run this round's own code creates and
    // inserts (that text lives entirely inside the created run's own closure until this reads it
    // back from the paragraph, exactly as a real re-read after AddElement would).
    getState: () => {
      const idx = children.findIndex(c => c.GetClassType() === 'inlineLvlSdt');
      const before = children.slice(0, idx).filter(c => c.GetClassType() === 'run').map(c => c.GetText()).join('');
      const after = children.slice(idx + 1).filter(c => c.GetClassType() === 'run').map(c => c.GetText()).join('');
      return { prefix: before, control: ctrlText, suffix: after };
    },
    getElements: () => children.map(c => ({ kind: c.GetClassType(), text: c.GetClassType() === 'run' ? c.GetText() : null })),
    createdRunCount: () => createdRuns.length,
  };
}

function rewriteOnMixed(fixtureOpts, oldText, newText) {
  const e = editorWithMixedTextAndControl(fixtureOpts);
  const sandbox = { Api: e.Api };
  vm.createContext(sandbox);
  const body = text.commandBody(oldText, newText);
  const outcome = vm.runInContext(`(function(){ ${body} })()`, sandbox);
  // r24: elements/createdRunCount added so the new run-creation path's tests can assert WHERE a
  // created run landed and that nothing was created on a refused/unaffected attempt -- every
  // pre-r24 test destructures only {outcome, state} and is unaffected by these extra fields.
  return { outcome, state: e.getState(), elements: e.getElements(), createdRunCount: e.createdRunCount() };
}

test('GH #420 U2 round 17 case (b): the target is the PLAIN prefix text, entirely within one run -- rewritten in place, the control\'s own text untouched, never routed through the control\'s ClearContent/AddText', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'NAME-FIELD', suffix: ', welcome.' }, 'Dear ', 'Hello, ');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Hello, ', control: 'NAME-FIELD', suffix: ', welcome.' }, 'only the prefix run changed; the control and the suffix run are byte-identical to before');
});

test('GH #420 U2 round 17 case (b): the target is a SUBSTRING in the middle of the plain prefix run (not the whole run) -- the surrounding local text in that SAME run is preserved, not just the matched span', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear SIR OR MADAM, ', controlText: 'NAME-FIELD', suffix: '' }, 'SIR OR MADAM', 'Customer');
  assert.equal(outcome, 'ok');
  assert.equal(state.prefix, 'Dear Customer, ', 'the run\'s own text outside the matched span survives, prepended/appended around the replacement');
  assert.equal(state.control, 'NAME-FIELD', 'the control, never touched, is unchanged');
});

test('GH #420 U2 round 17 case (b): the target is the PLAIN suffix text -- resolved the SAME way, on the run AFTER the control', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: '', controlText: 'NAME-FIELD', suffix: ', welcome.' }, ', welcome.', ', good to see you.');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: '', control: 'NAME-FIELD', suffix: ', good to see you.' });
});

// r25 (a LIVE finding): these two tests predate r24/r25 (round 17), but were vacuously green
// against the OLD fixture, which cached and returned the SAME wrapper object on every
// GetElement() call -- a shape the real engine never presents. Since the fixture now hands back
// a FRESH wrapper per call (freshWrapperOf, above), these are the regression tests that actually
// prove controlIdx/beforeRuns/afterRuns resolve correctly across the multiple elementsOf(paragraph)
// calls the whole-paragraph-split branch makes -- confirmed RED without the r25 fix (both fail
// with rewrite-live-whole-paragraph-split-no-anchor-run, byte-for-byte the live-observed defect),
// GREEN with it.
test('GH #420 U2 round 17 case (c): the target is the WHOLE paragraph\'s own text (plain prefix + the control\'s text) -- splittable because the control\'s OWN text appears exactly once in the replacement, so the field\'s content survives unchanged while only the prefix changes', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'NAME-FIELD', suffix: '' }, 'Dear NAME-FIELD', 'Hello NAME-FIELD');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Hello ', control: 'NAME-FIELD', suffix: '' }, 'the control\'s own run was never cleared/re-added -- only the prefix run changed, and the control text in the FINAL document is still byte-identical to the original');
});

test('GH #420 U2 round 17 case (c): both a prefix AND a suffix run exist -- both are rewritten, the control\'s own text stays in place between them, unchanged', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'NAME-FIELD', suffix: ', welcome.' }, 'Dear NAME-FIELD, welcome.', 'Hi NAME-FIELD, glad you are here.');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Hi ', control: 'NAME-FIELD', suffix: ', glad you are here.' });
});

test('NEG (round 17) case (c): the replacement does not preserve the control\'s own text anywhere -- NOT splittable, refused by name, zero mutation on either side', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'NAME-FIELD', suffix: '' }, 'Dear NAME-FIELD', 'Hello there');
  assert.equal(outcome, 'rewrite-live-control-paragraph-unresolved-target', 'the whole-paragraph target does not match any plain-run-only substring either (it includes the control\'s own text), so it falls through to the terminal refusal -- never a guess at where the field\'s text should land in a replacement that does not contain it');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'NAME-FIELD', suffix: '' }, 'unchanged -- refused before any run is touched');
});

test('NEG (round 17) case (c): the control\'s own text occurs TWICE in the replacement -- ambiguous which occurrence marks the field\'s own position, refused rather than guessed', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '' }, 'Dear X', 'X and X again');
  assert.equal(outcome, 'rewrite-live-control-paragraph-unresolved-target');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: '' });
});

// r24 (a LIVE finding, round r23's own follow-up): round 17's case (c) split assumed BOTH sides
// already had a run to write into -- a control sitting at a paragraph EDGE (no run on one side)
// was refused outright, even when the missing side's own new text is empty. This block is the
// edge-handling fix's own RED/GREEN coverage: a new run is created (cloned from the SURVIVING
// side's own formatting) only when that edge's new text is non-empty; otherwise the old refusal
// still covers it (no spurious run ever created for an empty side).

test('r24 GREEN: control at the paragraph START (no prefix run) -- the replacement needs ONLY suffix text (empty prefix) -- still resolved WITHOUT creating any run, same as before this round', () => {
  const { outcome, state, createdRunCount } = rewriteOnMixed({ prefix: '', controlText: 'X', suffix: ' end.' }, 'X end.', 'X close.');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: '', control: 'X', suffix: ' close.' });
  assert.equal(createdRunCount, 0, 'the prefix side needed no text, so no run should be created for it');
});

test('r24 GREEN: control at the paragraph END (no suffix run) -- the replacement needs ONLY prefix text (empty suffix) -- still resolved WITHOUT creating any run', () => {
  const { outcome, state, createdRunCount } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '' }, 'Dear X', 'Hello X');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Hello ', control: 'X', suffix: '' });
  assert.equal(createdRunCount, 0);
});

test('r24 GREEN: control at the paragraph END (no suffix run) -- the replacement DOES need new suffix text -- a run is created after the control, cloned from the PREFIX run\'s own formatting (the only existing anchor)', () => {
  const { outcome, state, elements, createdRunCount } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '' }, 'Dear X', 'Dear X, welcome.');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: ', welcome.' }, 'the control\'s own text is untouched; the new suffix text lands on the created run');
  assert.equal(createdRunCount, 1);
  assert.deepEqual(elements, [
    { kind: 'run', text: 'Dear ' },
    { kind: 'inlineLvlSdt', text: null },
    { kind: 'run', text: ', welcome.' },
  ], 'the created run is inserted directly AFTER the control, not appended somewhere else in the paragraph');
});

test('r24 GREEN: control at the paragraph START (no prefix run) -- the replacement DOES need new prefix text -- a run is created before the control, cloned from the SUFFIX run\'s own formatting', () => {
  const { outcome, state, elements, createdRunCount } = rewriteOnMixed({ prefix: '', controlText: 'X', suffix: ' end.' }, 'X end.', 'Hi X end.');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Hi ', control: 'X', suffix: ' end.' });
  assert.equal(createdRunCount, 1);
  assert.deepEqual(elements, [
    { kind: 'run', text: 'Hi ' },
    { kind: 'inlineLvlSdt', text: null },
    { kind: 'run', text: ' end.' },
  ], 'the created run is inserted directly BEFORE the control');
});

test('NEG (r24): neither side has ANY run at all, and the replacement needs text on both sides -- refused by the pre-existing no-anchor-run reason, since no formatting source exists to clone from on EITHER side', () => {
  // this shape is reachable ONLY via ghost text (see the fixture's own comment): with a genuine
  // run on either side, that side's own text would make paragraphFullText !== controlText, and
  // the EARLIER literal-control-match branch (matchingControls.length === 1) would intercept
  // before this code is ever reached -- confirmed by construction, not just by observation, since
  // every other variant of this scenario I tried landed in that branch instead of this one.
  const { outcome, state, createdRunCount } = rewriteOnMixed({ prefix: '', controlText: 'X', suffix: '', ghostPrefix: 'Hi ', ghostSuffix: ' bye' }, 'Hi X bye', 'Hello X world');
  assert.equal(outcome, 'rewrite-live-whole-paragraph-split-no-anchor-run');
  assert.deepEqual(state, { prefix: '', control: 'X', suffix: '' }, 'refused before any run is touched or created');
  assert.equal(createdRunCount, 0);
});

test('NEG (r24): a run IS needed on the missing side, but Api.CreateRun does not exist on this engine -- refused by name, zero mutation on either side', () => {
  const { outcome, state, createdRunCount } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '', supportsCreateRun: 'no-api' }, 'Dear X', 'Dear X, welcome.');
  assert.equal(outcome, 'rewrite-live-whole-paragraph-split-create-run-unsupported');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: '' }, 'the existing prefix run is untouched -- the creation check runs before any write');
  assert.equal(createdRunCount, 0);
});

test('NEG (r24): Api.CreateRun exists but throws -- refused by the distinct create-run-failed reason, zero mutation', () => {
  const { outcome, state, createdRunCount } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '', supportsCreateRun: 'create-throws' }, 'Dear X', 'Dear X, welcome.');
  assert.equal(outcome, 'rewrite-live-whole-paragraph-split-create-run-failed');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: '' });
  assert.equal(createdRunCount, 0);
});

test('NEG (r24): Api.CreateRun succeeds but paragraph.AddElement throws -- a DIFFERENT, dedicated reason from create-run-failed, since AddElement is itself the first mutating call on this path (the same ClearContent/AddText-is-the-mutating-call class) and is therefore excluded from REWRITE_NO_WRITE_REASONS', () => {
  const { outcome, state, createdRunCount } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '', supportsCreateRun: 'addelement-throws' }, 'Dear X', 'Dear X, welcome.');
  assert.equal(outcome, 'rewrite-live-whole-paragraph-split-create-run-insert-failed');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: '' }, 'this fixture\'s own AddElement throws before splicing the run into children, so nothing changed -- but the PRODUCT code cannot know that about a real engine, which is exactly why this reason is excluded from the no-write set rather than assumed safe');
  assert.equal(createdRunCount, 1, 'Api.CreateRun itself was called and returned a run object before AddElement threw -- this counts creation ATTEMPTS, not successful insertions');
});

test('static: rewrite-live-whole-paragraph-split-create-run-insert-failed is NOT in REWRITE_NO_WRITE_REASONS -- AddElement throwing is the mutating call itself, not a pre-mutation guard', () => {
  assert.equal(text.REWRITE_NO_WRITE_REASONS.includes('rewrite-live-whole-paragraph-split-create-run-insert-failed'), false);
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes('rewrite-live-whole-paragraph-split-create-run-unsupported'), 'the capability check itself, genuinely pre-mutation, stays included');
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes('rewrite-live-whole-paragraph-split-create-run-failed'), 'Api.CreateRun() itself failing, also genuinely pre-mutation, stays included');
});

// r25: no pre-existing test forced a FAILURE after a run was successfully created and inserted --
// so removeCreatedRunAt's own rollback path (index-tracked, never a post-mutation
// elementsOf(paragraph) identity search) had zero coverage. This one does: the created suffix
// run's own AddText fails on the write attempt, AFTER AddElement already spliced it in.
test('r25: a created run whose OWN write then fails is REMOVED on rollback (by its tracked insertion index, never a post-mutation identity search) -- the paragraph ends up with no trace of it, and the prefix run (the first write, which DID succeed) is restored to its ORIGINAL text, not left mutated', () => {
  const { outcome, state, elements, createdRunCount } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '', createdRunAddTextFails: true }, 'Dear X', 'Dear X, welcome.');
  assert.equal(outcome, 'rewrite-live-whole-paragraph-split-suffix-failed-rolled-back');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: '' }, 'both the prefix run\'s text AND the paragraph\'s own element list are back to the original seed');
  assert.deepEqual(elements, [
    { kind: 'run', text: 'Dear ' },
    { kind: 'inlineLvlSdt', text: null },
  ], 'the created run is GONE from the paragraph entirely, not left behind empty or dangling');
  assert.equal(createdRunCount, 1, 'the creation attempt itself happened once, before the write that failed');
});

// r25: the symmetric half of the same fix -- a CREATED prefix run (not suffix), whose own write
// is the FIRST one attempted (prefix always writes before suffix), fails immediately. The
// pre-existing suffix run was never touched at all (suffixDone/suffixCreated both false) and
// must stay completely untouched by rollback, not restored to anything.
test('r25: the SAME rollback, mirrored onto the prefix side -- a created prefix run\'s own write fails first, is removed; the pre-existing, never-reached suffix run is left byte-untouched', () => {
  const { outcome, state, elements, createdRunCount } = rewriteOnMixed({ prefix: '', controlText: 'X', suffix: ' end.', createdRunAddTextFails: true }, 'X end.', 'Hi X end.');
  assert.equal(outcome, 'rewrite-live-whole-paragraph-split-prefix-failed-rolled-back');
  assert.deepEqual(state, { prefix: '', control: 'X', suffix: ' end.' }, 'the created prefix run is gone, and the suffix run (never reached) is exactly the seed');
  assert.deepEqual(elements, [
    { kind: 'inlineLvlSdt', text: null },
    { kind: 'run', text: ' end.' },
  ], 'back to the original two-element shape -- no leftover created run');
  assert.equal(createdRunCount, 1);
});

// r25 harness point (4) (a LIVE finding): a contains:true selector hands commandBody the
// LITERAL substring as targetText (lower()'s own comment) -- exactParagraphOf's own fallback
// already tries a CONTAINS search, but collapsed "absent everywhere" and "found, but ambiguous
// within one paragraph" into the SAME rewrite-live-paragraph-not-found, even though the
// paragraph genuinely exists and was found. Named apart now.
test('r25: the target span appears TWICE in the plain prefix before a control -- named rewrite-live-target-text-ambiguous-within-paragraph (not the misleading paragraph-not-found), zero mutation', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'span text span text outside the control ', controlText: 'X', suffix: '' }, 'span text', 'REPLACED');
  assert.equal(outcome, 'rewrite-live-target-text-ambiguous-within-paragraph');
  assert.deepEqual(state, { prefix: 'span text span text outside the control ', control: 'X', suffix: '' }, 'unchanged -- refused before any run is touched');
});

test('static: rewrite-live-target-text-ambiguous-within-paragraph IS in REWRITE_NO_WRITE_REASONS -- the SAME pre-mutation lookup check as its sibling, never a mutating call reached first', () => {
  assert.ok(text.REWRITE_NO_WRITE_REASONS.includes('rewrite-live-target-text-ambiguous-within-paragraph'));
});

test('r25 NEG CONTROL: a target that genuinely does not exist anywhere (not a within-paragraph duplicate) still refuses the ORIGINAL rewrite-live-paragraph-not-found -- the new check does not widen to cover a different cause', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear ', controlText: 'X', suffix: '' }, 'this text is nowhere in the document', 'REPLACED');
  assert.equal(outcome, 'rewrite-live-paragraph-not-found');
  assert.deepEqual(state, { prefix: 'Dear ', control: 'X', suffix: '' });
});

test('r25 NEG CONTROL: the target appears ONCE, uniquely, in the plain prefix -- resolved normally (plain-run primitive, case (b)), never misread as ambiguous', () => {
  const { outcome, state } = rewriteOnMixed({ prefix: 'Dear unique span here', controlText: 'X', suffix: '' }, 'unique span', 'REPLACED span');
  assert.equal(outcome, 'ok');
  assert.deepEqual(state, { prefix: 'Dear REPLACED span here', control: 'X', suffix: '' });
});
