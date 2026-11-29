'use strict';

/**
 * GH #420 U1: offline-only checks on
 * test/live/docx-gh420-content-control-read-firstwrite.live.cjs -- the file itself needs a real
 * DS session and is NOT run here. Following the mandatory lesson from GH #385/.../#395: every
 * body this harness builds is syntactically sound before any LIVE run; the pure helpers
 * (commonPrefixLen/commonSuffixLen) are proven offline on synthetic strings, POZ+NEG.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh420-content-control-read-firstwrite.live.cjs';
const skip = needsPrivate('test/live/docx-gh420-content-control-read-firstwrite.live.cjs');

test('richContentControlsBody / fullToJsonDumpBody / extraDateSetupBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.richContentControlsBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.fullToJsonDumpBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.extraDateSetupBody()}})`));
});

// GH #420 r21 DIAG (a maintainer's own LIVE finding, #ref, case (c)): wholeParagraphSplitDiagProbeBody
// embeds text.cjs's own commandBody() source VERBATIM -- offline, prove the embedding is correct
// (the exact script the product dispatches, byte for byte) and that the wrapper itself is
// syntactically sound, before any LIVE run reads its output.

test('wholeParagraphSplitDiagProbeBody is syntactically well-formed (vm.Script) and embeds text.cjs commandBody() VERBATIM, never re-derived', { skip }, () => {
  const h = require(HARNESS);
  const textFamily = require('../../src/adapters/docx/families/text.cjs');
  const oldWhole = 'OLD prefix CONTROL TEXT';
  const newWhole = 'NEW prefix CONTROL TEXT';
  const body = h.wholeParagraphSplitDiagProbeBody(oldWhole, newWhole);
  assert.doesNotThrow(() => new vm.Script(`(function(Api){${body}})`));
  assert.ok(body.includes(textFamily.commandBody(oldWhole, newWhole)), 'the embedded attempt source must be commandBody\'s own, unmodified output');
});

test('wholeParagraphSplitDiagProbeBody reports the raw callCommand return value AND an in-engine re-read of both the old and new whole text -- never only the saved-file view', { skip }, () => {
  const h = require(HARNESS);
  const body = h.wholeParagraphSplitDiagProbeBody('OLD WHOLE', 'NEW WHOLE');
  assert.match(body, /const rawReturn = \(function\(\) \{/);
  assert.match(body, /const oldWholeStillThere = !!exactParagraphOf\(/);
  assert.match(body, /const newWholePresent = !!exactParagraphOf\(/);
  assert.match(body, /return \{ ok: true, rawReturn, oldWholeStillThere, newWholePresent \};/);
  // never a two-attempt retry -- case (c)'s DIAG is a single callCommand's own return, unlike
  // p1InCommandRetryProbeBody's deliberate two-attempt shape.
  assert.equal((body.match(/\(function\(\) \{/g) || []).length, 1);
});

test('extraDateSetupBody creates a date-picker control via the CONFIRMED public constructor (GH #396), with its own distinct tag', { skip }, () => {
  const h = require(HARNESS);
  const body = h.extraDateSetupBody();
  assert.match(body, /Api\.CreateDatePickerContentControl\(\{\}\)/);
  assert.ok(body.includes(JSON.stringify(h.P_DATE_TAG)));
});

test('richContentControlsBody dumps GetDropdownList/GetPosInParent RAW (typeof+bounded JSON), never parses a guessed shape', { skip }, () => {
  const h = require(HARNESS);
  const body = h.richContentControlsBody();
  assert.match(body, /typeof c\.GetDropdownList === 'function'/);
  assert.match(body, /typeof c\.IsDropDownList === 'function'/);
  assert.match(body, /typeof c\.GetPosInParent === 'function'/);
  assert.match(body, /typeofResult/);
});

test('richContentControlsBody never calls a typed getter it has not first checked exists (IsCheckBoxChecked/GetDate/GetParentParagraph all guarded by typeof)', { skip }, () => {
  const h = require(HARNESS);
  const body = h.richContentControlsBody();
  assert.match(body, /typeof c\.IsCheckBoxChecked === 'function'/);
  assert.match(body, /typeof c\.GetDate === 'function'/);
  assert.match(body, /typeof c\.GetParentParagraph === 'function'/);
  // the two-level enumeration (the GH #426 lesson: a single-level scan already produced one false
  // negative in this exact card family) -- instance-own AND prototype-own, never just one.
  assert.match(body, /ownNames\(c\)/);
  assert.match(body, /ownNames\(Object\.getPrototypeOf\(c\)\)/);
});

test('fullToJsonDumpBody reads doc.GetAllContentControls() and ToJSON() per control, truncated, never the full unbounded string', { skip }, () => {
  const h = require(HARNESS);
  const body = h.fullToJsonDumpBody();
  assert.match(body, /GetAllContentControls/);
  assert.match(body, /\.ToJSON\(\)/);
  assert.match(body, /\.slice\(0, 4000\)/);
});

test('commonPrefixLen / commonSuffixLen: exact match, no overlap, partial overlap, non-string inputs, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.equal(h.commonPrefixLen('abcdef', 'abcdef'), 6);
  assert.equal(h.commonPrefixLen('abcXYZ', 'abcdef'), 3);
  assert.equal(h.commonPrefixLen('abc', 'xyz'), 0);
  assert.equal(h.commonPrefixLen(null, 'abc'), null);
  assert.equal(h.commonPrefixLen('abc', undefined), null);

  assert.equal(h.commonSuffixLen('abcdef', 'abcdef'), 6);
  assert.equal(h.commonSuffixLen('XYZdef', 'abcdef'), 3);
  assert.equal(h.commonSuffixLen('abc', 'xyz'), 0);
  assert.equal(h.commonSuffixLen(null, 'abc'), null);

  // the REAL shape this harness diffs: a shrink in the MIDDLE (a span removed), prefix and suffix
  // both survive, neither alone covers the whole string.
  const before = 'ABCxxxDEF';
  const after = 'ABCDEF';
  assert.equal(h.commonPrefixLen(before, after), 3);
  assert.equal(h.commonSuffixLen(before, after), 3);
});
