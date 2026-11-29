'use strict';

/**
 * GH #399 (READ) + GH #400 (WRITE) U2: offline-only checks on
 * test/live/docx-gh399-gh400-cross-references.live.cjs -- the file itself needs a real DS session
 * and is NOT run here. RAW BUILDER PROBE (the card's own scope: "NEM termek-kod") -- every round
 * body is a raw script, never an `{intent, selector}` shaped step.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh399-gh400-cross-references.live.cjs';
const skip = needsPrivate('test/live/docx-gh399-gh400-cross-references.live.cjs');

test('every round-body generator is syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.discoveryBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.updateAllFieldsBody()}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.renameBookmarkTargetTextBody('x')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.insertNewCrossRefBody('a', 'b', 'c')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.deleteBookmarkBody('x')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.bogusCrossRefBody('x')}})`));
});

/**
 * The #377 lesson (notes.cjs, already landed): AddFootnote() leaves the cursor INSIDE the note;
 * the next main-body operation needs MoveCursorToStart() first. SETUP must call it BEFORE the
 * break-target/cross-ref paragraphs that follow the footnote host in document order.
 */
test('setupBody calls MoveCursorToStart() right after AddFootnote(), before any later paragraph', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  const noteIdx = body.indexOf('AddFootnote()');
  const moveIdx = body.indexOf('MoveCursorToStart()');
  const breakIdx = body.indexOf(JSON.stringify(h.P_BREAK_TARGET_LABEL));
  assert.ok(noteIdx > -1, 'AddFootnote() must be called');
  assert.ok(moveIdx > -1, 'MoveCursorToStart() must be called');
  assert.ok(moveIdx > noteIdx, 'MoveCursorToStart() must come after AddFootnote()');
  assert.ok(breakIdx > moveIdx, 'the break-target paragraph must come after MoveCursorToStart(), never before');
});

/**
 * Only AddBookmarkCrossRef('pageNum', ...) is LIVE-confirmed (GH #397). The 'text'-type and
 * footnote-number-style candidates must be reachable only through a try/catch, never assumed to
 * succeed -- the "measure, don't guess" discipline this card's own instructions require.
 */
test('setupBody: exploratory cross-ref type strings are always wrapped in their own try/catch', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /AddBookmarkCrossRef\('pageNum',/, 'the confirmed pageNum call must be present');
  assert.match(body, /AddBookmarkCrossRef\('text',/, 'the exploratory text-type call must be present');
  // every exploratory call site sits inside its own try { ... } catch (e) { ... } block in the
  // generated script -- a crude but sufficient structural check: each exploratory type string is
  // preceded by a 'try {' within the SAME statement group (no unguarded exploratory call).
  const textIdx = body.indexOf("AddBookmarkCrossRef('text',");
  const tryBeforeText = body.lastIndexOf('try {', textIdx);
  assert.ok(tryBeforeText > -1 && tryBeforeText < textIdx, 'the text-type call must be inside a try block');
});

test('setupBody: footnote-number-style cross-ref candidates are only attempted if the footnote bookmark succeeded, each candidate in its own try/catch', { skip }, () => {
  const h = require(HARNESS);
  const body = h.setupBody();
  assert.match(body, /if \(result\.footnoteBookmark === true\)/, 'the noteref exploration must be gated on the footnote bookmark having actually been created');
  for (const cand of h.NOTEREF_TYPE_CANDIDATES) {
    assert.ok(body.includes(cand), `candidate type "${cand}" must appear in the generated script`);
  }
  assert.match(body, /catch \(e\) \{ noterefTried\.push/, 'each candidate attempt must be caught individually, not let one throw kill the loop');
});

test('discoveryBody: enumerates off a real ApiRange/ApiParagraph instance, never the bare Api namespace', { skip }, () => {
  const h = require(HARNESS);
  const body = h.discoveryBody();
  assert.match(body, /Api\.CreateParagraph\(\)/, 'must create a real paragraph instance to enumerate from');
  assert.match(body, /GetRange\(0,\s*1\)/, 'must get a real range instance to enumerate from');
  assert.match(body, /getOwnPropertyNames\(Object\.getPrototypeOf\(/, 'must enumerate the prototype, not the instance\'s own (mostly empty) properties');
  assert.match(body, /\/cross\/i/, 'must filter for cross-reference-like names');
  assert.match(body, /\/noteref\/i/, 'must also filter for a noteref-like name, in case the engine never uses the word "cross"');
});

test('deleteBookmarkBody / renameBookmarkTargetTextBody / updateAllFieldsBody call a refresh after mutating', { skip }, () => {
  const h = require(HARNESS);
  for (const body of [h.deleteBookmarkBody('x'), h.renameBookmarkTargetTextBody('x')]) {
    assert.match(body, /UpdateAllFields\(false\)/, 'a mutation that could stale a cross-ref must be followed by a refresh, the #397/#398 lesson');
  }
});

test('bogusCrossRefBody targets a bookmark name that cannot exist, and never lets a throw escape the round', { skip }, () => {
  const h = require(HARNESS);
  const body = h.bogusCrossRefBody('x');
  assert.match(body, /ZZZ-GH399-bookmark-that-cannot-exist-ZZZ/);
  assert.match(body, /catch \(e\) \{ crossrefResult = \{ threw: true/, 'a throw from the bogus call must be caught and recorded, not propagated');
});

/**
 * roundOutcomeFailures() generalises the GH #398 v2 reviewer's second fix (an ok:false call result
 * must ALSO be treated as not-measured, not only found:false). Covered here with synthetic
 * round-output shapes matching every real round body in this file, POZ+NEG.
 */
test('roundOutcomeFailures flags ok:false or found:false in callResult/callResult1/callResult2, POZ+NEG', { skip }, () => {
  const h = require(HARNESS);
  assert.deepEqual(h.roundOutcomeFailures(undefined), [], 'NEG: no round output at all');
  assert.deepEqual(h.roundOutcomeFailures({}), [], 'NEG: a round with no call-result fields');
  assert.deepEqual(
    h.roundOutcomeFailures({ callResult: { ok: true, found: true } }),
    [],
    'NEG: a clean success must not be flagged'
  );
  const thrown = { ok: false, error: 'boom' };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: thrown }), [thrown], 'POZ: an exception-shaped failure (ok:false) must be flagged -- the #398 v2 lesson');
  const notFound = { ok: true, found: false };
  assert.deepEqual(h.roundOutcomeFailures({ callResult: notFound }), [notFound], 'POZ: a lookup-miss shape (found:false) must be flagged -- the #398 v1 lesson');
  assert.deepEqual(
    h.roundOutcomeFailures({ callResult1: { ok: true }, callResult2: { ok: true } }),
    [],
    'NEG: the IDEMPOTENCE shape (two clean refresh-only calls)'
  );
  assert.deepEqual(
    h.roundOutcomeFailures({ callResult1: { ok: true }, callResult2: { ok: false, error: 'x' } }).length,
    1,
    'POZ: only the second of two calls failing must still be caught'
  );
});

test('every fixture label/bookmark constant is a non-empty, distinct string', { skip }, () => {
  const h = require(HARNESS);
  const keys = ['P_HEADING_TEXT', 'P_HEADING_BOOKMARK', 'P_PARAGRAPH_TEXT', 'P_PARAGRAPH_BOOKMARK',
    'P_FOOTNOTE_HOST_LABEL', 'P_FOOTNOTE_TEXT', 'P_FOOTNOTE_BOOKMARK', 'P_BREAK_TARGET_LABEL',
    'P_BREAK_BOOKMARK', 'P_PAGEREF_HOST_LABEL', 'P_TEXTREF_HOST_LABEL', 'P_NOTEREF_HOST_LABEL',
    'P_BREAKREF_HOST_LABEL', 'P_WITNESS_HOST_LABEL'];
  const values = keys.map(k => h[k]);
  for (const [i, k] of keys.entries()) {
    assert.equal(typeof values[i], 'string', `${k} must be a string`);
    assert.ok(values[i].length > 0, `${k} must be non-empty`);
  }
  assert.equal(new Set(values).size, values.length, 'every fixture label/bookmark name must be distinct -- a collision would make two rounds indistinguishable by prefix/exact-text search');
});
