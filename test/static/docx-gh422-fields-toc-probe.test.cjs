'use strict';

/**
 * GH #422 U2a: offline-only checks on test/live/docx-gh422-fields-toc-probe.live.cjs -- the file
 * itself needs a real DS session and is NOT run here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh422-fields-toc-probe.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh422-fields-toc-probe.live.cjs',
  'test/live/docx-gh397-toc-field-inventory.live.cjs',
  'test/live/docx-gh395-content-controls-boundary.live.cjs',
);

test('introspectBodyAndTocBody / introspectContentControlsBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.introspectBodyAndTocBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.introspectContentControlsBody()}})`));
});

test('inlineTypesOf is reused VERBATIM from docx-driver.cjs -- same PLAIN_PARAGRAPH_TYPES list, same ToJSON(false,false) call, same depth-12 guard', { skip }, () => {
  const h = require(HARNESS);
  const body = h.introspectBodyAndTocBody();
  assert.match(body, /PLAIN_PARAGRAPH_TYPES = \['paragraph', 'paraPr', 'endRun', 'run', 'textPr'\]/);
  assert.match(body, /e\.ToJSON\(false, false\)/);
  assert.match(body, /depth > 12/);
});

test('introspectBodyAndTocBody never calls a Set*-style mutator and never pushes/creates a paragraph -- read-only, no Builder write setup', { skip }, () => {
  const h = require(HARNESS);
  const body = h.introspectBodyAndTocBody();
  assert.doesNotMatch(body, /\.Set[A-Z]\w*\(/);
  assert.doesNotMatch(body, /\.Push\(/);
  assert.doesNotMatch(body, /Api\.CreateParagraph/);
});

test('introspectContentControlsBody only invokes names matched by BOTH the content-control pattern and the Get/Is/Has prefix -- everything else is named, never called', { skip }, () => {
  const h = require(HARNESS);
  const body = h.introspectContentControlsBody();
  assert.match(body, /invokable: all\.filter\(n => readable\.test\(n\)\)/);
  assert.match(body, /excluded: all\.filter\(n => !readable\.test\(n\)\)/);
  assert.doesNotMatch(body, /\.Set[A-Z]\w*\(/);
});

test('CC_METHOD_RE_SOURCE / READABLE_PREFIX_RE_SOURCE discriminate the way introspectContentControlsBody relies on, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const re = new RegExp(h.CC_METHOD_RE_SOURCE, 'i');
  const readable = new RegExp(h.READABLE_PREFIX_RE_SOURCE);
  for (const name of ['GetTag', 'GetAlias', 'IsLocked', 'HasDocPartGallery', 'GetGallery']) {
    assert.ok(re.test(name), `${name} must match the content-control-identity pattern`);
  }
  for (const name of ['GetText', 'CreateParagraph', 'AddTableOfContents']) {
    assert.ok(!re.test(name), `${name} must NOT match -- unrelated to tag/alias/gallery/docpart/lock`);
  }
  assert.ok(readable.test('GetTag') && readable.test('IsLocked'));
  assert.ok(!readable.test('SetTag'), 'a Set* name must land in excluded, never invokable');
});

test('settleDocumentKeyFactory carries the GH #418 v6 timing contract verbatim (interval/timeout constants) -- the real poll loop itself is not exercised offline, the SAME choice GH #418’s own offline test already made (it does not test settleDocumentKey’s timing either)', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.SETTLE_INTERVAL_MS, 5000);
  assert.equal(h.SETTLE_TIMEOUT_MS, 90000);
  assert.equal(typeof h.settleDocumentKeyFactory, 'function');
  const settle = h.settleDocumentKeyFactory({}, {});
  assert.equal(typeof settle, 'function');
});

test('classifyCaughtError maps SettleTimeoutError to NEM-MERT with the settle detail, any other error to ERROR, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  const settleErr = new h.SettleTimeoutError({ ms: 90000, polls: 18 });
  const mapped = h.classifyCaughtError(settleErr);
  assert.deepEqual(mapped, { VERDICT: 'NEM-MERT', NEM_MERT_REASON: 'setup-key-never-settled', setupSettle: { ms: 90000, polls: 18 } });
  const other = h.classifyCaughtError(new Error('boom'));
  assert.deepEqual(other, { VERDICT: 'ERROR', ERROR: 'boom' });
});
