'use strict';

/**
 * GH488 U2 (parent #370/#426): image-alt-text-write.cjs's own classify/resolve/verifyPrimitive/
 * verifyPreservation, called DIRECTLY against hand-built fake `primary` observations -- not
 * through the full fake-docx-driver/executor acceptance harness, the SAME scope limit GH #481
 * U2b's own note-numbering family test states (that would need test/fakes/fake-docx-driver.cjs
 * extended, a separate, larger task). This file proves the family's OWN contract: SATISFIED only
 * when the live read already matches every requested field, APPLY otherwise, verifyPrimitive true
 * only when the state moved from not-matching to matching, verifyPreservation false on any change
 * to an unrequested axis, and a NAMED FAIL_CLOSED (never a guessed match) when the runtime gate is
 * off or the field is UNOBSERVABLE.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/image-alt-text-write.cjs');

const img = (index, alt, title) => ({ index, alt, title });
// GH488 U2 (the SAME review-corrected order note-numbering-write.cjs's own classify() uses): the
// gate is ON by default here so the EXISTING classify/resolve contract tests below still exercise
// the SAME logic as before; the gate-OFF behavior gets its own dedicated tests.
const primaryOf = (images, internalGate = { imageAltTitleWriteBridge: true }) => ({ document: { images }, internalGate });
const UNAVAILABLE = 'UNOBSERVABLE:toJSON-threw';

function planStep(fields, overrides = {}) {
  const step = { intent: 'set_image_alt_text', image: 0, ...fields, ...overrides };
  const p = fam.plan(step, 0);
  assert.equal(p.ok, true, p.detail);
  return p.operation;
}

test('plan: image/field validation (bad-args shape contract)', () => {
  assert.equal(fam.plan({ intent: 'set_image_alt_text', image: 0 }, 0).ok, false, 'neither alt nor title');
  assert.equal(fam.plan({ intent: 'set_image_alt_text', image: -1, alt: 'x' }, 0).ok, false, 'negative image');
  assert.equal(fam.plan({ intent: 'set_image_alt_text', image: 0.5, alt: 'x' }, 0).ok, false, 'non-integer image');
  assert.equal(fam.plan({ intent: 'set_image_alt_text', image: 0, alt: 42 }, 0).ok, false, 'alt must be a string');
  assert.equal(fam.plan({ intent: 'set_image_alt_text', image: 0, alt: 'x', extra: 1 }, 0).ok, false, 'unsupported field');
  const ok = fam.plan({ intent: 'set_image_alt_text', image: 0, alt: 'x' }, 0);
  assert.equal(ok.ok, true); assert.equal(ok.operation.preservationMode, 'PRIMITIVE_INTEGRAL');
  assert.equal(fam.plan({ intent: 'set_note_numbering', image: 0, alt: 'x' }, 0).ok, false, 'wrong intent');
});

test('classify: SATISFIED only when the live read already matches every requested field', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const matching = primaryOf([img(0, 'NEW ALT', 'old title')]);
  const notMatching = primaryOf([img(0, 'old alt', 'old title')]);
  assert.equal(fam.classify(matching, op).state, 'SATISFIED');
  assert.equal(fam.classify(notMatching, op).state, 'APPLY');
});

test('classify: both fields requested -- SATISFIED requires BOTH to match, not just one', () => {
  const op = planStep({ alt: 'NEW ALT', title: 'NEW TITLE' });
  const bothMatch = primaryOf([img(0, 'NEW ALT', 'NEW TITLE')]);
  const onlyAltMatches = primaryOf([img(0, 'NEW ALT', 'old title')]);
  assert.equal(fam.classify(bothMatch, op).state, 'SATISFIED');
  assert.equal(fam.classify(onlyAltMatches, op).state, 'APPLY');
});

test('classify: an UNOBSERVABLE field is a NAMED FAIL_CLOSED, never a guessed match', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const unavailable = primaryOf([img(0, UNAVAILABLE, UNAVAILABLE)]);
  const c = fam.classify(unavailable, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.match(c.evidence.reason, /image-alttitle-unobservable:toJSON-threw/);
});

test('classify: an UNOBSERVABLE title does NOT block an alt-only request -- only REQUESTED fields are checked for unobservability', () => {
  const op = planStep({ alt: 'NEW ALT' }); // title not requested
  const titleUnavailableOnly = primaryOf([img(0, 'old alt', UNAVAILABLE)]);
  assert.equal(fam.classify(titleUnavailableOnly, op).state, 'APPLY', 'alt is observable and does not match -- APPLY, not FAIL_CLOSED on the untouched title');
});

test('classify: an out-of-range image index is FAIL_CLOSED, named', () => {
  const op = planStep({ alt: 'x' }, { image: 5 });
  const c = fam.classify(primaryOf([img(0, 'a', 't')]), op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'image-index-out-of-range');
});

test('resolve: unresolved/unobservable ambiguity codes, and a well-formed target otherwise', () => {
  const op = planStep({ alt: 'x' });
  const r1 = fam.resolve(primaryOf([img(0, 'a', 't')]), op.selector, { operation: op });
  assert.equal(r1.ok, true); assert.equal(r1.target.image, 0);
  const r2 = fam.resolve(primaryOf([img(0, UNAVAILABLE, 't')]), op.selector, { operation: op });
  assert.equal(r2.ok, false); assert.match(r2.ambiguity, /^IMAGE_ALTTITLE_UNOBSERVABLE:/);
  const r3 = fam.resolve({ document: {}, internalGate: { imageAltTitleWriteBridge: true } }, op.selector, { operation: op });
  assert.equal(r3.ok, false); assert.equal(r3.ambiguity, 'IMAGES_UNREADABLE');
});

test('verifyPrimitive: true ONLY when the state moved from not-matching (before) to matching (after)', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const before = { primary: primaryOf([img(0, 'old alt', 't')]) };
  const after = { primary: primaryOf([img(0, 'NEW ALT', 't')]) };
  assert.equal(fam.verifyPrimitive(op, before, after).ok, true);
  const alreadyMatched = { primary: primaryOf([img(0, 'NEW ALT', 't')]) };
  assert.equal(fam.verifyPrimitive(op, alreadyMatched, alreadyMatched).ok, false, 'before already matched -- not evidence the write did anything');
  const afterUnavailable = { primary: primaryOf([img(0, UNAVAILABLE, 't')]) };
  assert.equal(fam.verifyPrimitive(op, before, afterUnavailable).ok, false);
});

test('verifyPrimitive: a failure names its reason + detail -- read-unavailable, already-matched-before-write, and target-mismatch are each distinguishable, a PASS carries neither key', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const before = { primary: primaryOf([img(0, 'old alt', 't')]) };
  const ok = fam.verifyPrimitive(op, before, { primary: primaryOf([img(0, 'NEW ALT', 't')]) });
  assert.equal(ok.ok, true);
  assert.equal(ok.evidence.reason, undefined); assert.equal(ok.evidence.detail, undefined);

  const unavailable = fam.verifyPrimitive(op, before, { primary: primaryOf([img(0, UNAVAILABLE, 't')]) });
  assert.equal(unavailable.ok, false);
  assert.equal(unavailable.evidence.reason, 'image-alttitle-read-unavailable');
  assert.match(unavailable.evidence.detail, /after\.unavailable=toJSON-threw/);

  const alreadyMatched = fam.verifyPrimitive(op, { primary: primaryOf([img(0, 'NEW ALT', 't')]) }, { primary: primaryOf([img(0, 'NEW ALT', 't')]) });
  assert.equal(alreadyMatched.ok, false);
  assert.equal(alreadyMatched.evidence.reason, 'image-alttitle-already-matched-before-write');
  assert.match(alreadyMatched.evidence.detail, /before\.done=true/);

  const mismatch = fam.verifyPrimitive(op, before, { primary: primaryOf([img(0, 'old alt', 't')]) }); // the write never landed
  assert.equal(mismatch.ok, false);
  assert.equal(mismatch.evidence.reason, 'image-alttitle-target-mismatch');
  assert.match(mismatch.evidence.detail, /requested=\{"alt":"NEW ALT"\}/);
});

test('verifyPrimitive: an image row entirely absent from the read reads as image-index-out-of-range, not a silent mismatch', () => {
  const op = planStep({ alt: 'NEW ALT' }, { image: 2 });
  const before = { primary: primaryOf([img(0, 'a', 't'), img(1, 'a', 't')]) };
  const r = fam.verifyPrimitive(op, before, before);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'before-image-index-out-of-range');
});

test('verifyPreservation: false if ANY other image changed, or this image\'s OWN untargeted field changed; true otherwise', () => {
  const op = planStep({ alt: 'NEW ALT' }); // title is the untargeted field on image 0
  const before = { primary: primaryOf([img(0, 'old alt', 'T0'), img(1, 'a1', 't1')]) };
  const cleanAfter = { primary: primaryOf([img(0, 'NEW ALT', 'T0'), img(1, 'a1', 't1')]) };
  assert.equal(fam.verifyPreservation(op, before, cleanAfter).ok, true);
  const otherImageChanged = { primary: primaryOf([img(0, 'NEW ALT', 'T0'), img(1, 'CHANGED', 't1')]) };
  assert.equal(fam.verifyPreservation(op, before, otherImageChanged).ok, false, 'image 1 should not have changed');
  const ownTitleChanged = { primary: primaryOf([img(0, 'NEW ALT', 'CHANGED TITLE'), img(1, 'a1', 't1')]) };
  assert.equal(fam.verifyPreservation(op, before, ownTitleChanged).ok, false, 'title was not requested -- it must stay put');
});

test('verifyPreservation: when BOTH alt and title are targeted, there is no untargeted field left to check -- only other images matter', () => {
  const op = planStep({ alt: 'NEW ALT', title: 'NEW TITLE' });
  const before = { primary: primaryOf([img(0, 'old alt', 'old title'), img(1, 'a1', 't1')]) };
  const after = { primary: primaryOf([img(0, 'NEW ALT', 'NEW TITLE'), img(1, 'a1', 't1')]) };
  assert.equal(fam.verifyPreservation(op, before, after).ok, true);
});

test('verifyPreservation: a failure names its reason + detail, a PASS carries neither key', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const before = { primary: primaryOf([img(0, 'old alt', 'T0'), img(1, 'a1', 't1')]) };
  const ok = fam.verifyPreservation(op, before, { primary: primaryOf([img(0, 'NEW ALT', 'T0'), img(1, 'a1', 't1')]) });
  assert.equal(ok.ok, true);
  assert.equal(ok.evidence.reason, undefined); assert.equal(ok.evidence.detail, undefined);

  const otherChanged = fam.verifyPreservation(op, before, { primary: primaryOf([img(0, 'NEW ALT', 'T0'), img(1, 'CHANGED', 't1')]) });
  assert.equal(otherChanged.ok, false);
  assert.equal(otherChanged.evidence.reason, 'image-alttitle-other-image-or-field-changed');
  assert.match(otherChanged.evidence.detail, /otherImagesUnchanged=false/);
});

test('classify: the WRITE runtime gate is checked FIRST, before any target-matching work -- missing/false gate is a named FAIL_CLOSED even when the live read would otherwise already match', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const matchingButGateOff = primaryOf([img(0, 'NEW ALT', 't')], { imageAltTitleWriteBridge: false });
  const c1 = fam.classify(matchingButGateOff, op);
  assert.equal(c1.state, 'FAIL_CLOSED');
  assert.equal(c1.evidence.reason, 'gh488-image-alttitle-write-runtime-not-proven');
  const noGateKeyAtAll = primaryOf([img(0, 'NEW ALT', 't')], {});
  assert.equal(fam.classify(noGateKeyAtAll, op).evidence.reason, 'gh488-image-alttitle-write-runtime-not-proven');
  const noInternalGateAtAll = { document: { images: [img(0, 'NEW ALT', 't')] } };
  assert.equal(fam.classify(noInternalGateAtAll, op).evidence.reason, 'gh488-image-alttitle-write-runtime-not-proven');
});

test('resolve: the WRITE runtime gate is checked FIRST -- gate-off ambiguity code, before the live-read ok/unavailable checks', () => {
  const op = planStep({ alt: 'x' });
  const gateOff = primaryOf([img(0, 'a', 't')], { imageAltTitleWriteBridge: false });
  const r = fam.resolve(gateOff, op.selector, { operation: op });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'GH488_IMAGE_ALTTITLE_WRITE_RUNTIME_NOT_PROVEN');
  const gateOffAndUnavailable = primaryOf([img(0, UNAVAILABLE, 't')], { imageAltTitleWriteBridge: false });
  assert.equal(fam.resolve(gateOffAndUnavailable, op.selector, { operation: op }).ambiguity, 'GH488_IMAGE_ALTTITLE_WRITE_RUNTIME_NOT_PROVEN');
});

test('wholeTaskChecks: ok mirrors imageState.done, and carries the unobservable reason when present', () => {
  const op = planStep({ alt: 'NEW ALT' });
  const okCheck = fam.wholeTaskChecks(op, { primary: primaryOf([img(0, 'NEW ALT', 't')]) });
  assert.equal(okCheck[0].ok, true);
  const failCheck = fam.wholeTaskChecks(op, { primary: primaryOf([img(0, UNAVAILABLE, 't')]) });
  assert.equal(failCheck[0].ok, false);
  assert.match(failCheck[0].detail, /unobservable: toJSON-threw/);
});

test('lower/commandBody: produces a callCommand whose meta carries the driver routing key, and whose body is a parseable function with FLAT image/alt/title args (never a nested fields object)', () => {
  const op = planStep({ alt: 'A', title: 'T' });
  const resolved = fam.resolve(primaryOf([img(0, 'old', 'old')]), op.selector, { operation: op });
  assert.equal(resolved.ok, true);
  const cmd = fam.lower(op, resolved.target);
  assert.equal(cmd.kind, 'callCommand');
  assert.equal(cmd.meta.bridgeImageAltTitleWrite, true);
  assert.equal(cmd.meta.image, 0);
  assert.ok(cmd.body.indexOf('__eoGh488ImageAltTitleWrite') !== -1);
  assert.ok(cmd.body.indexOf('"image":0') !== -1 && cmd.body.indexOf('"alt":"A"') !== -1 && cmd.body.indexOf('"title":"T"') !== -1, cmd.body);
  assert.ok(cmd.body.indexOf('"fields"') === -1, 'the Bridge args must be FLAT -- no nested fields key, matching the already-shipped Bridge handler shape');
  assert.doesNotThrow(() => new Function(cmd.body));
});

test('producedText: always null -- an alt/title value is never a referenceable body text unit', () => {
  assert.equal(fam.producedText(), null);
});
