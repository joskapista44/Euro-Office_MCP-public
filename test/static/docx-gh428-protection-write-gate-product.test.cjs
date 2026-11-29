'use strict';

/**
 * GH #428 B4 (+ v2, the review decision's own LIVE finding): offline-only checks on
 * test/live/docx-gh428-protection-write-gate-product.live.cjs -- the file itself needs a real DS
 * session and is NOT run here. This is a product-endpoint harness (no embedded Builder script
 * strings beyond what its own reused helpers already cover), so there is nothing new for
 * `vm.Script` to check; coverage here is the module loading cleanly (every `require` resolves),
 * the ORIGINAL B4 helpers (`runtimeLacksCapability`/`expectedProtectedReason`, now DIAGNOSTIC
 * ONLY -- see their own header comment in the harness), the v2 AUTHORITATIVE helpers
 * (`expectedProtectionShape`/`protectionMatchesShape`/`preflightFailClosedShape`/
 * `failureEditTypeOf`), and that the new text literals do not collide with the #393 fixture SETUP
 * literals P7 reuses (the SAME no-collision discipline the GH #418 sibling test holds).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh428-protection-write-gate-product.live.cjs';
const skip = needsPrivate('test/live/docx-gh428-protection-write-gate-product.live.cjs');

test('the harness module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

// ---- P6 design: runtimeLacksCapability / expectedProtectedReason ------------------------------

test('runtimeLacksCapability: true for the protectionSummaryOf malformed-shape placeholder (present:null) and for a missing/null protection field; false for a real, read-back shape (present true or false)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.runtimeLacksCapability({ present: null, edit: null, enforcement: null }), true, 'the pre-/7 UNOBSERVABLE:runtime-not-verified placeholder shape');
  assert.equal(h.runtimeLacksCapability(null), true);
  assert.equal(h.runtimeLacksCapability(undefined), true);
  assert.equal(h.runtimeLacksCapability({ present: true, edit: 'readOnly', enforcement: true }), false);
  assert.equal(h.runtimeLacksCapability({ present: false, edit: null, enforcement: null }), false, 'a confirmed-unprotected read is NOT the missing-capability shape -- present is a real boolean here');
});

test('expectedProtectedReason: protection-state-unobservable on a capability-lacking runtime, document-protected otherwise -- the SAME harness measures correctly whether it runs before or after the DS /7 apply, no manual switch', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.expectedProtectedReason({ present: null, edit: null, enforcement: null }), 'protection-state-unobservable');
  assert.equal(h.expectedProtectedReason(null), 'protection-state-unobservable');
  assert.equal(h.expectedProtectedReason({ present: true, edit: 'readOnly', enforcement: true }), 'document-protected');
  assert.equal(h.expectedProtectedReason({ present: true, edit: 'forms', enforcement: true }), 'document-protected');
});

// ---- P1 modes / literal collisions -------------------------------------------------------------

test('P1_MODES is exactly the four MEASURED edit modes (B2/B3\'s own mapping), in the order the review named them', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.P1_MODES, ['readOnly', 'forms', 'comments', 'trackedChanges']);
});

test('P1_NEW_TEXT/P5_NEW_TEXT/P7_NEW_TEXT_* literals do not collide with any #393 SETUP fixture literal P7 reuses -- an accidental collision would make a round\'s own selector ambiguous against content this harness did not intend to touch', { skip }, () => {
  const h = require(HARNESS);
  const h393 = require('../live/docx-gh393-track-changes-read-product.live.cjs');
  const fixtureLiterals = [
    h393.OUTSIDE, h393.P_PLAIN_BASE, h393.P_INS_BASE, h393.P_INS_TRACKED_SUFFIX,
    h393.P_DEL_BASE, h393.P_DEL_WORD, h393.P_FMT_BASE, h393.P_WITNESS_BASE, h393.P_WITNESS_TRACKED_SUFFIX,
  ];
  const own = [...h.P1_MODES.map(h.P1_NEW_TEXT), h.P5_NEW_TEXT, h.P7_NEW_TEXT_UNPROTECTED, h.P7_NEW_TEXT_PROTECTED];
  for (const lit of own) for (const fixtureLit of fixtureLiterals) assert.notEqual(lit, fixtureLit, `${lit} collides with ${fixtureLit}`);
  // the four P1_NEW_TEXT outputs must also be pairwise distinct from EACH OTHER -- one disposable
  // copy per mode, but if two modes produced the same literal a mismatched round's receipt could
  // not be told apart from another's by its own text alone (a diagnostic concern, not a planning
  // one: each round already runs on its own copy).
  const p1Texts = h.P1_MODES.map(h.P1_NEW_TEXT);
  assert.equal(new Set(p1Texts).size, p1Texts.length, 'P1_NEW_TEXT must produce a distinct literal per mode');
});

test('isOpenFailed (reused from the GH #418 sibling convention verbatim) still matches the exact {ok:false, stage:"OPEN", code:"OPEN_FAILED"} shape', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.isOpenFailed({ ok: false, stage: 'OPEN', code: 'OPEN_FAILED', reason: 'no-ds-event' }), true);
  assert.equal(h.isOpenFailed({ ok: true, blocks: [] }), false);
  assert.equal(h.isOpenFailed(null), false);
});

// ---- B4 v2 (review decision point 1): the AUTHORITATIVE helpers, handshake-driven -------------

test('expectedProtectionShape: hasProtectionRead=true -> document-protected, present:true, edit:<mode>, enforcement:true; false -> protection-state-unobservable, present:null, edit:null, enforcement:null -- the SAME shape regardless of `mode` when the capability is absent', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.expectedProtectionShape(true, 'readOnly'), { reason: 'document-protected', present: true, edit: 'readOnly', enforcement: true });
  assert.deepEqual(h.expectedProtectionShape(true, 'forms'), { reason: 'document-protected', present: true, edit: 'forms', enforcement: true });
  assert.deepEqual(h.expectedProtectionShape(false, 'readOnly'), { reason: 'protection-state-unobservable', present: null, edit: null, enforcement: null });
  assert.deepEqual(h.expectedProtectionShape(false, 'forms'), { reason: 'protection-state-unobservable', present: null, edit: null, enforcement: null });
});

test('protectionMatchesShape: a protected shape (present:true) also checks edit/enforcement; present:false/null shapes only check present -- never edit/enforcement', { skip }, () => {
  const h = require(HARNESS);
  const protected_ = h.expectedProtectionShape(true, 'readOnly');
  assert.equal(h.protectionMatchesShape({ present: true, edit: 'readOnly', enforcement: true }, protected_), true);
  assert.equal(h.protectionMatchesShape({ present: true, edit: 'forms', enforcement: true }, protected_), false, 'wrong edit mode must not pass');
  assert.equal(h.protectionMatchesShape({ present: true, edit: 'readOnly', enforcement: false }, protected_), false, 'enforcement:false must not pass a present:true shape');
  assert.equal(h.protectionMatchesShape({ present: null, edit: null, enforcement: null }, protected_), false, 'a missing-capability reading must not pass a present:true shape');
  const unobservable = h.expectedProtectionShape(false, 'readOnly');
  assert.equal(h.protectionMatchesShape({ present: null, edit: null, enforcement: null }, unobservable), true);
  assert.equal(h.protectionMatchesShape(null, unobservable), true, 'a null/absent protection field is treated the same as present:null');
  assert.equal(h.protectionMatchesShape({ present: true, edit: 'readOnly', enforcement: true }, unobservable), false, 'present:true must not satisfy a present:null shape');
  // P3/P4's own usage: an unprotected copy's plain {present: false|null} shape (no edit/enforcement at all)
  assert.equal(h.protectionMatchesShape({ present: false, edit: null, enforcement: null }, { present: false }), true);
  assert.equal(h.protectionMatchesShape({ present: null, edit: null, enforcement: null }, { present: false }), false, 'present:null must not satisfy a present:false shape -- these are two DIFFERENT runtimes, not interchangeable');
  assert.equal(h.protectionMatchesShape({ present: null, edit: null, enforcement: null }, { present: null }), true);
});

test('preflightFailClosedShape: true only when outcome is preflight-fail-closed AND the first operation failed at stage PREFLIGHT -- not merely "nothing APPLIED"', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.preflightFailClosedShape({ outcome: 'preflight-fail-closed', operations: [{ status: 'FAILED', failure: { stage: 'PREFLIGHT', reason: 'document-protected' } }] }), true);
  assert.equal(h.preflightFailClosedShape({ outcome: 'operation-fail-closed', operations: [{ status: 'FAILED', failure: { stage: 'CLASSIFICATION', reason: 'bookmarks-unreadable' } }] }), false, 'a different, unrelated refusal stage with 0 APPLIED must not pass');
  assert.equal(h.preflightFailClosedShape({ outcome: 'preflight-fail-closed', operations: [{ status: 'FAILED', failure: { stage: 'DISPATCH', reason: 'x' } }] }), false, 'the outcome alone is not enough -- the first operation\'s own failure.stage must also be PREFLIGHT');
  assert.equal(h.preflightFailClosedShape({ outcome: 'preflight-fail-closed', operations: [] }), false);
  assert.equal(h.preflightFailClosedShape({ outcome: 'preflight-fail-closed', operations: [{ status: 'APPLIED' }] }), false);
});

test('failureEditTypeOf: reads the FAILED operation\'s own failure.editType; undefined when no operation failed, or the failed one carries none (the protection-state-unobservable branch never sets it)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.failureEditTypeOf({ operations: [{ status: 'FAILED', failure: { stage: 'PREFLIGHT', reason: 'document-protected', editType: 'forms' } }] }), 'forms');
  assert.equal(h.failureEditTypeOf({ operations: [{ status: 'FAILED', failure: { stage: 'PREFLIGHT', reason: 'protection-state-unobservable' } }] }), undefined);
  assert.equal(h.failureEditTypeOf({ operations: [{ status: 'APPLIED' }] }), undefined);
  assert.equal(h.failureEditTypeOf({ operations: [] }), undefined);
});
