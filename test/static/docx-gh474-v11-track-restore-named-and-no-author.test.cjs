'use strict';

/**
 * GH #474 v11 (a maintainer's own measured A/B decision, internal tracker, comment #ref -- the
 * v10 A/B probe on prod /7, N=5 each path, settled it): track-insert.cjs's commandBody switched
 * from the per-call `ApiDocument.SetAssistantTrackRevisions(bool, author)` (synthetic `oouserid`,
 * the confirmed `getUserColorById` crash) to the document-global `SetTrackRevisions(bool)`
 * bracket, no author argument -- restoring the document's PRIOR track-changes setting afterward.
 *
 * This file proves the TWO things docx-gh474-v5/v6's own vm-execution tests do not cover:
 *   1. a restore that throws, or that leaves `IsTrackRevisions()` different from the captured
 *      value, is a NAMED refusal (`track-restore-failed`) -- never silently swallowed (point 2 of
 *      #ref) -- and this holds whether AddText itself succeeded or failed.
 *   2. no author argument reaches EITHER SetTrackRevisions call, and the restore always targets
 *      the EXACT value IsTrackRevisions() reported before the bracket started (not a hardcoded
 *      `false`), including when the document was already tracking changes.
 *
 * Same technique as the sibling vm-execution tests (docx-gh474-v5-whitespace-tolerant-match.
 * test.cjs, docx-gh474-v6-addtext-refusal-and-stage-promotion.test.cjs): the REAL, generated
 * commandBody string, executed in a vm context against a fake Api/doc -- never a copy of its
 * logic.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fam = require('../../src/adapters/docx/families/track-insert.cjs');

function runCommandBody(targetText, insertText, { liveText = targetText, wasTrackOn = false, addedReturn = true, setTrackRevisions } = {}) {
  const calls = { addText: [], setTrack: [] };
  const paragraph = {
    GetClassType: () => 'paragraph',
    GetText: () => liveText,
    AddText: t => { calls.addText.push(t); return typeof addedReturn === 'function' ? addedReturn() : addedReturn; },
  };
  const doc = {
    GetElementsCount: () => 1,
    GetElement: i => (i === 0 ? paragraph : null),
    IsTrackRevisions: () => wasTrackOn,
    SetTrackRevisions: setTrackRevisions || (on => { calls.setTrack.push(on); }),
  };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${fam.commandBody(targetText, insertText)} })()`, sandbox);
  return { result, calls };
}

test('the restore targets the EXACT prior value, true -> true (already tracking, not hardcoded false)', () => {
  const { result, calls } = runCommandBody('Hello', ' world', { wasTrackOn: true });
  assert.equal(result.ok, true, JSON.stringify(result));
  assert.deepEqual(calls.setTrack, [true, true], 'on-call AND restore-call both target the captured prior value');
});

test('the restore targets false -> false when the document was not tracking', () => {
  const { calls } = runCommandBody('Hello', ' world', { wasTrackOn: false });
  assert.deepEqual(calls.setTrack, [true, false]);
});

test('GH #474 v11 point 2: a restore that THROWS is a NAMED refusal, never swallowed -- even though AddText itself succeeded', () => {
  let n = 0;
  const { result } = runCommandBody('Hello', ' world', {
    wasTrackOn: false,
    setTrackRevisions: on => { n += 1; if (n === 2) throw new Error('restore boom'); },
  });
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'track-restore-failed');
  assert.equal(result.stage, 'TRACK_RESTORE');
  assert.equal(result.wasTrackOn, false);
  assert.match(result.error, /restore boom/);
  // the successful AddText outcome is still named inside, not just discarded -- compared
  // field-by-field, never with deepEqual on the whole object: it crossed the vm context
  // boundary, so it is a cross-realm plain object (same shape, different Object.prototype).
  assert.equal(result.addOutcome.ok, true);
  assert.equal(Object.keys(result.addOutcome).length, 1);
});

test('GH #474 v11 point 2: a restore that does NOT throw but leaves IsTrackRevisions() different from the captured value is ALSO track-restore-failed', () => {
  // SetTrackRevisions silently no-ops on the restore call (n===2) -- IsTrackRevisions() then still
  // reports `true` (left ON by the on-call), never returning to the captured `false`.
  let n = 0; let trackState = false;
  const addTextCalls = [];
  const paragraph = { GetClassType: () => 'paragraph', GetText: () => 'Hello', AddText: t => { addTextCalls.push(t); return true; } };
  const doc = {
    GetElementsCount: () => 1, GetElement: i => (i === 0 ? paragraph : null),
    IsTrackRevisions: () => trackState,
    SetTrackRevisions: on => { n += 1; if (n === 1) trackState = on; /* the restore call (n===2) is a deliberate no-op */ },
  };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${fam.commandBody('Hello', ' world')} })()`, sandbox);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'track-restore-failed');
  assert.equal(result.wasTrackOn, false);
  assert.equal(result.trackAfterRestore, true);
  assert.equal(result.error, null, 'no throw here -- the mismatch itself is the evidence');
});

test('GH #474 v11 point 2: a restore failure is named even when AddText itself FAILED (addtext-refused) -- restore evidence wins, add outcome carried alongside', () => {
  const { result } = runCommandBody('Hello', ' world', {
    wasTrackOn: false, addedReturn: false,
    setTrackRevisions: (() => { let n = 0; return () => { n += 1; if (n === 2) throw new Error('restore boom 2'); }; })(),
  });
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'track-restore-failed');
  assert.equal(result.addOutcome.reason, 'addtext-refused');
});

test('no author argument reaches EITHER SetTrackRevisions call -- only a boolean', () => {
  const calls = [];
  runCommandBody('Hello', ' world', { setTrackRevisions: (...args) => { calls.push(args); } });
  assert.deepEqual(calls, [[true], [false]], 'each call takes exactly one argument, a boolean');
});

test('an IsTrackRevisions() read that throws is a NAMED refusal, named TRACK_READ, before anything is touched', () => {
  const paragraph = { GetClassType: () => 'paragraph', GetText: () => 'Hello', AddText: () => { throw new Error('must never be called'); } };
  const doc = {
    GetElementsCount: () => 1, GetElement: i => (i === 0 ? paragraph : null),
    IsTrackRevisions: () => { throw new Error('read boom'); },
    SetTrackRevisions: () => { throw new Error('must never be called'); },
  };
  const sandbox = { Api: { GetDocument: () => doc }, window: {} };
  vm.createContext(sandbox);
  const result = vm.runInContext(`(function(){ ${fam.commandBody('Hello', ' world')} })()`, sandbox);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'track-read-threw');
  assert.equal(result.stage, 'TRACK_READ');
});
