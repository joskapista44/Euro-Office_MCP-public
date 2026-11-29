'use strict';

/**
 * GH #429 U1: offline-only checks on test/live/docx-gh429-core-props-probe.live.cjs -- the file
 * itself needs a real DS session and is NOT run here.
 *
 * SECURITY / SCOPE: this harness never touches a password, hash or salt (core properties carry
 * none). The identity-sensitive round (SetCreator/SetLastModifiedBy/SetCreated) is isolated to its
 * own body and its own disposable copy -- a dedicated assertion proves the in-scope write body
 * (title/subject/keywords) never names a creator/lastModifiedBy/created mutator at all.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh429-core-props-probe.live.cjs';
const skip = needsPrivate('test/live/docx-gh429-core-props-probe.live.cjs', 'test/live/docx-gh410-gh411-protection-core-props.live.cjs');

test('introspectCoreBody is syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.introspectCoreBody()}})`));
});

test('setupWitnessBody / setTitleSubjectKeywordsBody / setCreatorBody / freshReadBody are syntactically well-formed', { skip }, () => {
  const h = require(HARNESS);
  for (const src of [h.setupWitnessBody(), h.setTitleSubjectKeywordsBody(), h.setCreatorBody(), h.freshReadBody(['GetTitle'])]) {
    assert.doesNotThrow(() => new vm.Script(`(function(){${src}})`));
  }
});

test('introspectCoreBody only ever CALLS a name matching the readable (Get/Is/Has) prefix -- every other matched name is listed, never invoked', { skip }, () => {
  const h = require(HARNESS);
  const src = h.introspectCoreBody();
  // the ONLY call-with-parens site inside the invokable loop is `core[name]()` -- confirm the loop
  // body itself never references a literal Set*-style name as a direct call target.
  assert.match(src, /for \(const name of invokable\)/);
  assert.doesNotMatch(src, /core\.Set[A-Za-z]+\(/);
  assert.doesNotMatch(src, /core\['Set/);
});

test('setTitleSubjectKeywordsBody calls exactly the three in-scope setters and no identity-sensitive one', { skip }, () => {
  const h = require(HARNESS);
  const src = h.setTitleSubjectKeywordsBody();
  for (const name of ['SetTitle', 'SetSubject', 'SetKeywords']) assert.match(src, new RegExp(`trySet\\('${name}'`));
  for (const name of ['SetCreator', 'SetLastModifiedBy', 'SetCreated']) assert.doesNotMatch(src, new RegExp(name));
});

test('setCreatorBody is isolated: it never names SetTitle/SetSubject/SetKeywords (the in-scope round runs on its own copy)', { skip }, () => {
  const h = require(HARNESS);
  const src = h.setCreatorBody();
  for (const name of ['SetTitle', 'SetSubject', 'SetKeywords']) assert.doesNotMatch(src, new RegExp(name));
  for (const name of ['SetCreator', 'SetLastModifiedBy', 'SetCreated']) assert.match(src, new RegExp(name));
});

test('freshReadBody only reads the names it was handed -- never a hardcoded guess', { skip }, () => {
  const h = require(HARNESS);
  const src = h.freshReadBody(['GetTitle', 'GetSubject']);
  assert.match(src, /\["GetTitle","GetSubject"\]/);
  const emptySrc = h.freshReadBody([]);
  assert.match(emptySrc, /const names = \[\]/);
});

test('CORE_FIELD_RE_SOURCE matches every in-scope field name and does not match an unrelated identifier', { skip }, () => {
  const h = require(HARNESS);
  const re = new RegExp(h.CORE_FIELD_RE_SOURCE, 'i');
  for (const name of ['SetTitle', 'GetSubject', 'SetKeywords', 'GetCreator', 'SetLastModifiedBy', 'GetCreated', 'SetModified', 'GetDescription', 'SetCategory', 'GetContentStatus', 'SetLanguage', 'GetRevision', 'SetIdentifier', 'GetVersion']) {
    assert.ok(re.test(name), `expected CORE_FIELD_RE_SOURCE to match ${name}`);
  }
  for (const name of ['SetBold', 'GetElementsCount', 'Push', 'AddText']) {
    assert.ok(!re.test(name), `expected CORE_FIELD_RE_SOURCE NOT to match ${name}`);
  }
});

test('READABLE_PREFIX_RE_SOURCE splits Get/Is/Has from Set, case-sensitively', { skip }, () => {
  const h = require(HARNESS);
  const re = new RegExp(h.READABLE_PREFIX_RE_SOURCE);
  for (const name of ['GetTitle', 'IsTrackRevisions', 'HasCustomProperty']) assert.ok(re.test(name));
  for (const name of ['SetTitle', 'setTitle', 'getTitle']) assert.ok(!re.test(name));
});

test('P_WITNESS / TITLE_V / SUBJECT_V / KEYWORDS_V / CREATOR_V are distinct, non-empty strings', { skip }, () => {
  const h = require(HARNESS);
  const vals = [h.P_WITNESS, h.TITLE_V, h.SUBJECT_V, h.KEYWORDS_V, h.CREATOR_V];
  assert.equal(new Set(vals).size, vals.length);
  for (const v of vals) assert.ok(typeof v === 'string' && v.length > 0);
});
