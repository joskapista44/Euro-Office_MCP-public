'use strict';

/**
 * GH #418 U2a: offline-only checks on
 * test/live/docx-gh418-revision-api-probe.live.cjs -- the file itself needs a real DS session and
 * is NOT run here. This is a RAW-BUILDER PROBE (no docx_execute_task), so every generated round
 * body is checked for syntax (vm.Script) and the probe's own pure helper (`redactAuthor`) is
 * covered directly. The SAFETY BOUNDARY (which method names get invoked live, which are only
 * ever listed by name) is tested here too, against the exported regex SOURCE strings -- this is
 * the one claim in the file's own header comment that a live session could silently falsify if
 * the regex ever drifted, so it gets its own offline proof.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh418-revision-api-probe.live.cjs';
const skip = needsPrivate('test/live/docx-gh418-revision-api-probe.live.cjs');

test('introspectAndReadBody / trackOnGettersAndWriteBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.introspectAndReadBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.trackOnGettersAndWriteBody([], 'x')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.trackOnGettersAndWriteBody(['IsTrackRevisions', 'GetSomething'], h.ON_COPY_LITERAL)}})`));
});

test('trackOnGettersAndWriteBody embeds the exact name list and literal passed in, nothing substituted', { skip }, () => {
  const h = require(HARNESS);
  const body = h.trackOnGettersAndWriteBody(['IsTrackRevisions', 'GetFoo'], 'a literal with "quotes" inside');
  assert.match(body, /"IsTrackRevisions"/);
  assert.match(body, /"GetFoo"/);
  assert.match(body, /a literal with \\"quotes\\" inside/);
  // an EMPTY name list embeds a literal empty array, not an omitted/undefined loop body.
  const empty = h.trackOnGettersAndWriteBody([], 'lit');
  assert.match(empty, /const names = \[\];/);
});

test('SAFETY BOUNDARY: the review-method regex matches every known mutating method the #394 U1 ' +
  'verdict already named, AND the readable-prefix regex excludes every one of them from invocation', { skip }, () => {
  const h = require(HARNESS);
  const reviewRe = new RegExp(h.REVIEW_METHOD_RE_SOURCE, 'i');
  const readableRe = new RegExp(h.READABLE_PREFIX_RE_SOURCE);

  // the four mutating methods named in the #394 U1 verdict (ApiDocument's five revision methods
  // minus the one read-only one, IsTrackRevisions) -- the review-regex MUST match (so they appear
  // in the surface inventory, named), and the readable-regex MUST NOT (so they are never invoked).
  const mutating = ['SetTrackRevisions', 'SetAssistantTrackRevisions', 'AcceptAllRevisionChanges', 'RejectAllRevisionChanges'];
  for (const name of mutating) {
    assert.equal(reviewRe.test(name), true, `${name} must be matched by the review-regex (listed by name)`);
    assert.equal(readableRe.test(name), false, `${name} must NOT pass the readable-prefix filter (never invoked)`);
  }

  // the read-only methods this probe actually calls -- both regexes must agree they are invokable.
  const invokable = ['IsTrackRevisions', 'GetId', 'GetInternalId'];
  for (const name of invokable) {
    assert.equal(reviewRe.test(name), true, `${name} must be matched by the review-regex (it is review-shaped)`);
    assert.equal(readableRe.test(name), true, `${name} must pass the readable-prefix filter (safe to invoke)`);
  }

  // GetReviewReport is explicitly excluded from the blind-invocation loop by NAME inside the
  // template (not by this regex pair) because it returns a non-serializable object, not a scalar
  // -- confirmed it would otherwise have passed both filters, which is exactly why the template
  // needs the explicit name check (`n !== 'GetReviewReport'`).
  assert.equal(reviewRe.test('GetReviewReport'), true);
  assert.equal(readableRe.test('GetReviewReport'), true);

  // NEG. KONTROLL: ordinary write/navigation methods must not be swept in by the review-regex at all.
  for (const name of ['AddText', 'Push', 'CreateParagraph', 'GetText', 'GetElementsCount']) {
    assert.equal(reviewRe.test(name), false, `${name} is not review-shaped and must not match`);
  }
});

test('redactAuthor: fixture authors (ReviewerA/ReviewerB) pass through unchanged; any other ' +
  'non-empty name is replaced with the fixed placeholder; falsy stays falsy', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.redactAuthor('ReviewerA'), 'ReviewerA');
  assert.equal(h.redactAuthor('ReviewerB'), 'ReviewerB');
  assert.equal(h.redactAuthor('some-real-nc-account@example.com'), h.REDACTED_AUTHOR);
  assert.equal(h.redactAuthor('Guest 1'), h.REDACTED_AUTHOR);
  assert.equal(h.redactAuthor(null), null);
  assert.equal(h.redactAuthor(''), '');
  assert.equal(h.redactAuthor(undefined), undefined);
  // the placeholder itself must not look like a plausible real account name a later grep for
  // leaked identities could mistake for data instead of a redaction marker.
  assert.match(h.REDACTED_AUTHOR, /^<.*>$/);
});

test('ON_COPY_LITERAL does not collide with any SETUP fixture literal from the #393 harness ' +
  'this file reuses SETUP from -- the round (e) Value match would otherwise be ambiguous', { skip }, () => {
  const h = require(HARNESS);
  const h393 = require('../live/docx-gh393-track-changes-read-product.live.cjs');
  const fixtureLiterals = [
    h393.OUTSIDE, h393.P_PLAIN_BASE, h393.P_INS_BASE, h393.P_INS_TRACKED_SUFFIX,
    h393.P_DEL_BASE, h393.P_DEL_WORD, h393.P_FMT_BASE, h393.P_WITNESS_BASE, h393.P_WITNESS_TRACKED_SUFFIX,
  ];
  for (const lit of fixtureLiterals) {
    assert.notEqual(h.ON_COPY_LITERAL, lit);
    assert.equal(h.ON_COPY_LITERAL.indexOf(lit) === 0 && lit.length === h.ON_COPY_LITERAL.length, false);
  }
});
