'use strict';

/**
 * GH #474 v5 (the v2 review's own prod LIVE finding on the v4 patch, internal tracker):
 * track-insert.cjs's commandBody used to re-resolve its target with a RAW `===` against the
 * literal, un-normalized selector text -- but classify()/resolve() (resolver.cjs's
 * resolveStableTarget) already compare the NORMALIZED (whitespace-collapsed, trimmed) text. A
 * paragraph whose LIVE `GetText(opts)` carries whitespace the raw in-script check does not
 * forgive (an extra trailing CRLF, a doubled internal space) would therefore pass classify/resolve
 * on the Node-side snapshot and still NOT_FOUND inside the dispatched script -- which, once
 * dispatched, core/execution/uncertainty.cjs's OWN deliberate design classifies as
 * DISPATCHED_OUTCOME_UNKNOWN, not a clean refusal (see this file's own commandBody comment).
 *
 * This file EXECUTES the real, generated commandBody string in a vm context against a fake
 * Api/doc (the SAME technique docx-rich-read-callcommand-result-escape-vm.test.cjs already uses
 * for this codebase's commandBody strings) -- it proves the ACTUAL matching behavior, not just
 * that the source text contains certain tokens.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fam = require('../../src/adapters/docx/families/track-insert.cjs');

/** Runs the real commandBody(targetText, insertText) against a ONE-paragraph fake document whose
 * live GetText() returns `liveText` -- never a copy of the family's own matching logic. */
function runCommandBody(targetText, insertText, liveText) {
  const addTextCalls = [];
  const trackCalls = [];
  const paragraph = {
    GetClassType: () => 'paragraph',
    GetText: () => liveText,
    AddText: t => { addTextCalls.push(t); return true; },
  };
  const doc = {
    GetElementsCount: () => 1,
    GetElement: i => (i === 0 ? paragraph : null),
    // GH #474 v11 (a maintainer's measured A/B decision, #ref): the document-global bracket, no author.
    IsTrackRevisions: () => false,
    SetTrackRevisions: on => { trackCalls.push({ on }); },
  };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const src = fam.commandBody(targetText, insertText);
  const result = vm.runInContext(`(function(){ ${src} })()`, sandbox);
  return { result, addTextCalls, trackCalls };
}

test('commandBody MATCHES a live paragraph whose GetText() carries a trailing CRLF the literal selector text does not', () => {
  const { result, addTextCalls, trackCalls } = runCommandBody('GH393PLAIN control text', ' suffix', 'GH393PLAIN control text\r\n');
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(addTextCalls, [' suffix']);
  // on -> AddText -> restore to the captured (false) baseline
  assert.deepEqual(trackCalls, [{ on: true }, { on: false }]);
});

test('commandBody MATCHES a live paragraph whose GetText() has a doubled internal space', () => {
  const { result, addTextCalls } = runCommandBody('Hello world', '!', 'Hello  world');
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(addTextCalls, ['!']);
});

test('commandBody MATCHES when the live text has leading/trailing plain whitespace', () => {
  const { result, addTextCalls } = runCommandBody('Hello', '!', '  Hello  ');
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(addTextCalls, ['!']);
});

test('RED CONTROL: commandBody still refuses a genuinely different text, not_found, never calls AddText or the engine', () => {
  const { result, addTextCalls, trackCalls } = runCommandBody('Hello', '!', 'Goodbye');
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'insert-text-tracked-target-not_found');
  assert.deepEqual(addTextCalls, []);
  assert.deepEqual(trackCalls, []);
});

test('RED CONTROL: commandBody still refuses ambiguous (two paragraphs, both normalize to the target)', () => {
  const addTextCalls = [];
  const mk = txt => ({ GetClassType: () => 'paragraph', GetText: () => txt, AddText: t => { addTextCalls.push(t); return true; } });
  const paras = [mk('Hello\r\n'), mk('  Hello')];
  const doc = { GetElementsCount: () => paras.length, GetElement: i => paras[i] || null, IsTrackRevisions: () => false, SetTrackRevisions: () => {} };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${fam.commandBody('Hello', '!')} })()`, sandbox);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'insert-text-tracked-target-ambiguous');
  assert.deepEqual(addTextCalls, []);
});
