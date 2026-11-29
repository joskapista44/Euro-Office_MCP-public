'use strict';

/**
 * GH #481 U2b (parent #370): note-numbering-write.cjs's own classify/resolve/verifyPrimitive/
 * verifyPreservation, called DIRECTLY against hand-built fake `primary` observations -- not
 * through the full fake-docx-driver/executor acceptance harness (that would need
 * test/fakes/fake-docx-driver.cjs extended with a noteNumbering simulation, a separate, larger
 * task not done in this round). This file proves the family's OWN contract: SATISFIED only when
 * the live read already matches every requested field, APPLY otherwise, verifyPrimitive true only
 * when the state moved from not-matching to matching, verifyPreservation false on any change to an
 * unrequested axis, and a NAMED FAIL_CLOSED (never a guessed match) when the Bridge READ reports
 * 'UNAVAILABLE:<reason>'.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/note-numbering-write.cjs');

const nn = (footnote, endnote) => ({ footnote, endnote });
const sec = (footnote, endnote) => ({ noteNumbering: nn(footnote, endnote) });
// GH #481 U2c: classify()/resolve() check primary.internalGate.notesNumberingWriteBridge FIRST
// (the review-corrected pattern image.cjs's own classifyGroupChild() already uses) -- gate ON by
// default here so the EXISTING classify/resolve contract tests below still exercise the SAME
// logic as before; the gate-OFF behavior gets its own dedicated tests.
const primaryOf = (sections, internalGate = { notesNumberingWriteBridge: true }) => ({ document: { sections }, internalGate });
const UNAVAILABLE = 'UNAVAILABLE:runtime-not-verified';
const FN_A = { numFmt: 'decimal', numStart: 1, numRestart: 'continuous', pos: 'pageBottom' };
const FN_B = { numFmt: 'lowerRoman', numStart: 3, numRestart: 'eachSect', pos: 'beneathText' };
const EN_A = { numFmt: 'decimal', numStart: 1, numRestart: 'continuous', pos: 'docEnd' };

function planStep(fields, overrides = {}) {
  const step = { intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', ...fields, ...overrides };
  const p = fam.plan(step, 0);
  assert.equal(p.ok, true, p.detail);
  return p.operation;
}

test('plan: scope/kind/field validation (the pre-existing refusal-shape contract, unchanged by U2b)', () => {
  assert.equal(fam.plan({ intent: 'set_note_numbering', scope: 'section', kind: 'footnote', numFmt: 'decimal' }, 0).ok, false, 'missing sectionIndex');
  assert.equal(fam.plan({ intent: 'set_note_numbering', scope: 'document', sectionIndex: 0, kind: 'footnote', numFmt: 'decimal' }, 0).ok, false, 'document scope with sectionIndex');
  assert.equal(fam.plan({ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', pos: 'docEnd' }, 0).ok, false, 'footnote with endnote-only pos');
  assert.equal(fam.plan({ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: 'ordinalText' }, 0).ok, false, 'unsupported numFmt');
  const ok = fam.plan({ intent: 'set_note_numbering', scope: 'section', sectionIndex: 0, kind: 'footnote', numFmt: 'decimal' }, 0);
  assert.equal(ok.ok, true); assert.equal(ok.operation.preservationMode, 'PRIMITIVE_INTEGRAL');
});

test('classify, section scope: SATISFIED only when the live read already matches every requested field', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const matching = primaryOf([sec(FN_B, EN_A)]);
  const notMatching = primaryOf([sec(FN_A, EN_A)]);
  assert.equal(fam.classify(matching, op).state, 'SATISFIED');
  assert.equal(fam.classify(notMatching, op).state, 'APPLY');
});

test('classify, document scope: SATISFIED only when EVERY section matches -- one straggler is APPLY, not a false SATISFIED', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 }, { scope: 'document', sectionIndex: undefined });
  const allMatch = primaryOf([sec(FN_B, EN_A), sec(FN_B, EN_A)]);
  const oneStraggler = primaryOf([sec(FN_B, EN_A), sec(FN_A, EN_A)]);
  assert.equal(fam.classify(allMatch, op).state, 'SATISFIED');
  assert.equal(fam.classify(oneStraggler, op).state, 'APPLY');
});

test('classify: an UNAVAILABLE Bridge READ is a NAMED FAIL_CLOSED, never a guessed match', () => {
  const op = planStep({ numFmt: 'decimal' });
  const unavailable = primaryOf([sec(UNAVAILABLE, EN_A)]);
  const c = fam.classify(unavailable, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.match(c.evidence.reason, /note-numbering-unobservable:runtime-not-verified/);
});

test('classify: an out-of-range sectionIndex is FAIL_CLOSED, named', () => {
  const op = planStep({ numFmt: 'decimal' }, { sectionIndex: 5 });
  const c = fam.classify(primaryOf([sec(FN_A, EN_A)]), op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'section-index-out-of-range');
});

test('resolve: unresolved/unobservable ambiguity codes, and a well-formed target otherwise', () => {
  const op = planStep({ numFmt: 'decimal' });
  const r1 = fam.resolve(primaryOf([sec(FN_A, EN_A)]), op.selector, { operation: op });
  assert.equal(r1.ok, true); assert.equal(r1.target.scope, 'section'); assert.equal(r1.target.sectionIndex, 0);
  const r2 = fam.resolve(primaryOf([sec(UNAVAILABLE, EN_A)]), op.selector, { operation: op });
  assert.equal(r2.ok, false); assert.match(r2.ambiguity, /^NOTE_NUMBERING_UNOBSERVABLE:/);
  const r3 = fam.resolve({ document: {}, internalGate: { notesNumberingWriteBridge: true } }, op.selector, { operation: op });
  assert.equal(r3.ok, false); assert.equal(r3.ambiguity, 'SECTIONS_UNREADABLE');
});

test('verifyPrimitive: true ONLY when the state moved from not-matching (before) to matching (after) -- the SAME idempotent-retry shape page-setup.cjs uses', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const before = { primary: primaryOf([sec(FN_A, EN_A)]) };
  const after = { primary: primaryOf([sec(FN_B, EN_A)]) };
  assert.equal(fam.verifyPrimitive(op, before, after).ok, true);
  // a retry where it ALREADY matched before (classify would have returned SATISFIED, zero dispatch) --
  // verifyPrimitive is not even reached on that path, but the function itself is honest either way:
  const alreadyMatched = { primary: primaryOf([sec(FN_B, EN_A)]) };
  assert.equal(fam.verifyPrimitive(op, alreadyMatched, alreadyMatched).ok, false, 'before already matched -- this is not evidence the write did anything');
  // after is unavailable -- never a false PASS
  const afterUnavailable = { primary: primaryOf([sec(UNAVAILABLE, EN_A)]) };
  assert.equal(fam.verifyPrimitive(op, before, afterUnavailable).ok, false);
});

test('verifyPrimitive: a failure names its reason + detail (GH #481 U2c, LIVE finding #ref) -- read-unavailable, already-matched-before-write, and target-mismatch are each distinguishable, and a PASS carries neither key', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const before = { primary: primaryOf([sec(FN_A, EN_A)]) };
  const ok = fam.verifyPrimitive(op, before, { primary: primaryOf([sec(FN_B, EN_A)]) });
  assert.equal(ok.ok, true);
  assert.equal(ok.evidence.reason, undefined); assert.equal(ok.evidence.detail, undefined);

  const unavailable = fam.verifyPrimitive(op, before, { primary: primaryOf([sec(UNAVAILABLE, EN_A)]) });
  assert.equal(unavailable.ok, false);
  assert.equal(unavailable.evidence.reason, 'notes-numbering-read-unavailable');
  assert.match(unavailable.evidence.detail, /after\.unavailable=runtime-not-verified/);

  const alreadyMatched = fam.verifyPrimitive(op, { primary: primaryOf([sec(FN_B, EN_A)]) }, { primary: primaryOf([sec(FN_B, EN_A)]) });
  assert.equal(alreadyMatched.ok, false);
  assert.equal(alreadyMatched.evidence.reason, 'notes-numbering-already-matched-before-write');
  assert.match(alreadyMatched.evidence.detail, /before\.done=true/);

  const mismatch = fam.verifyPrimitive(op, before, { primary: primaryOf([sec(FN_A, EN_A)]) }); // the write never landed at all
  assert.equal(mismatch.ok, false);
  assert.equal(mismatch.evidence.reason, 'notes-numbering-target-mismatch');
  assert.match(mismatch.evidence.detail, /requested=\{"numFmt":"lowerRoman","numStart":3\}/);
  assert.match(mismatch.evidence.detail, /observedAfterPresent=\[true\]/, 'the field IS present in the fresh read -- just not matching, distinguishable from an unpopulated field');
  assert.match(mismatch.evidence.detail, /rawTypeAfter=\[\{"outer":"object","kind":"object"\}\]/);
});

test('verifyPrimitive: the GH #481 U2c LIVE shape -- sec.noteNumbering ENTIRELY absent, not even an UNAVAILABLE string -- reads as target-mismatch (unavailable=none), and rawTypeAfter now names the outer key as "undefined", distinguishing it from a present-but-wrong-shaped field', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const before = { primary: primaryOf([sec(FN_A, EN_A)]) };
  const noFieldAtAll = { primary: primaryOf([{ /* no noteNumbering key at all -- the exact LIVE shape */ }]) };
  const r = fam.verifyPrimitive(op, before, noFieldAtAll);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.afterUnavailable, null, 'matches the LIVE report: after.unavailable=none');
  assert.equal(r.evidence.reason, 'notes-numbering-target-mismatch');
  assert.match(r.evidence.detail, /observedAfter=\[null\]/);
  assert.match(r.evidence.detail, /rawTypeAfter=\[\{"outer":"undefined","kind":"undefined"\}\]/);
});

test('verifyPreservation, section scope: false if ANY other section OR the same section\'s other kind changed; true otherwise', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const before = { primary: primaryOf([sec(FN_A, EN_A), sec(FN_A, EN_A)]) };
  const cleanAfter = { primary: primaryOf([sec(FN_B, EN_A), sec(FN_A, EN_A)]) };
  assert.equal(fam.verifyPreservation(op, before, cleanAfter).ok, true);
  const otherSectionChanged = { primary: primaryOf([sec(FN_B, EN_A), sec(FN_B, EN_A)]) };
  assert.equal(fam.verifyPreservation(op, before, otherSectionChanged).ok, false, 'section 1 should not have changed');
  const ownOtherKindChanged = { primary: primaryOf([sec(FN_B, FN_B), sec(FN_A, EN_A)]) };
  assert.equal(fam.verifyPreservation(op, before, ownOtherKindChanged).ok, false, 'the endnote on section 0 should not have changed by a footnote write');
});

test('verifyPreservation, document scope: the OTHER kind on every section must stay unchanged -- the TARGETED kind changing everywhere is the intended effect, not a preservation violation', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 }, { scope: 'document', sectionIndex: undefined });
  const before = { primary: primaryOf([sec(FN_A, EN_A), sec(FN_A, EN_A)]) };
  const expectedAfter = { primary: primaryOf([sec(FN_B, EN_A), sec(FN_B, EN_A)]) }; // footnote changed on BOTH sections, endnote untouched
  assert.equal(fam.verifyPreservation(op, before, expectedAfter).ok, true);
  const endnoteAlsoChanged = { primary: primaryOf([sec(FN_B, FN_B), sec(FN_B, EN_A)]) };
  assert.equal(fam.verifyPreservation(op, before, endnoteAlsoChanged).ok, false, 'the endnote must not have changed by a footnote-only document write');
});

test('verifyPreservation: a failure names its reason + detail (GH #481 U2c, LIVE finding #ref) -- other-section-changed vs body-changed are distinguishable, a PASS carries neither key', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const before = { primary: primaryOf([sec(FN_A, EN_A), sec(FN_A, EN_A)]) };
  const ok = fam.verifyPreservation(op, before, { primary: primaryOf([sec(FN_B, EN_A), sec(FN_A, EN_A)]) });
  assert.equal(ok.ok, true);
  assert.equal(ok.evidence.reason, undefined); assert.equal(ok.evidence.detail, undefined);

  const otherSectionChanged = fam.verifyPreservation(op, before, { primary: primaryOf([sec(FN_B, EN_A), sec(FN_B, EN_A)]) });
  assert.equal(otherSectionChanged.ok, false);
  assert.equal(otherSectionChanged.evidence.reason, 'notes-numbering-other-section-changed');
  assert.match(otherSectionChanged.evidence.detail, /otherFieldsUnchanged=false/);
});

test('classify: the WRITE runtime gate is checked FIRST, before any target-matching work -- missing/false gate is a named FAIL_CLOSED even when the live read would otherwise already match', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const matchingButGateOff = primaryOf([sec(FN_B, EN_A)], { notesNumberingWriteBridge: false });
  const c1 = fam.classify(matchingButGateOff, op);
  assert.equal(c1.state, 'FAIL_CLOSED');
  assert.equal(c1.evidence.reason, 'gh481-notes-numbering-write-runtime-not-proven');
  const noGateKeyAtAll = primaryOf([sec(FN_B, EN_A)], {});
  assert.equal(fam.classify(noGateKeyAtAll, op).evidence.reason, 'gh481-notes-numbering-write-runtime-not-proven');
  const noInternalGateAtAll = { document: { sections: [sec(FN_B, EN_A)] } };
  assert.equal(fam.classify(noInternalGateAtAll, op).evidence.reason, 'gh481-notes-numbering-write-runtime-not-proven');
});

test('resolve: the WRITE runtime gate is checked FIRST -- gate-off ambiguity code, before the live-read ok/unavailable checks', () => {
  const op = planStep({ numFmt: 'decimal' });
  const gateOff = primaryOf([sec(FN_A, EN_A)], { notesNumberingWriteBridge: false });
  const r = fam.resolve(gateOff, op.selector, { operation: op });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'GH481_NOTES_NUMBERING_WRITE_RUNTIME_NOT_PROVEN');
  // gate-off takes priority even over an otherwise-unobservable read, or an out-of-range section
  const gateOffAndUnavailable = primaryOf([sec(UNAVAILABLE, EN_A)], { notesNumberingWriteBridge: false });
  assert.equal(fam.resolve(gateOffAndUnavailable, op.selector, { operation: op }).ambiguity, 'GH481_NOTES_NUMBERING_WRITE_RUNTIME_NOT_PROVEN');
});

test('wholeTaskChecks: ok mirrors noteNumberingState.done, and carries the unobservable reason when present', () => {
  const op = planStep({ numFmt: 'lowerRoman', numStart: 3 });
  const okCheck = fam.wholeTaskChecks(op, { primary: primaryOf([sec(FN_B, EN_A)]) });
  assert.equal(okCheck[0].ok, true);
  const failCheck = fam.wholeTaskChecks(op, { primary: primaryOf([sec(UNAVAILABLE, EN_A)]) });
  assert.equal(failCheck[0].ok, false);
  assert.match(failCheck[0].detail, /unobservable: runtime-not-verified/);
});
