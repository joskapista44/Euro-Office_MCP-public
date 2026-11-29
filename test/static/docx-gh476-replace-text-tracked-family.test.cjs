'use strict';

/**
 * GH #476 (Track Changes 9/10, internal tracker, U1 accepted #ref, U2 this round):
 * families/track-replace.cjs's own plan/classify/resolve/preDispatchCheck/lower/commandBody/
 * verify/wholeTaskChecks -- offline, no Bridge/DS needed (public Builder path, resolveStableTarget
 * for the text selector; see that file's own header comment for the full U1 decision history).
 * Mirrors docx-gh475-delete-text-tracked-family.test.cjs's own structure, the sibling family --
 * doubled where this intent carries both a deletion AND an insertion.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-replace.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');

const para = (text, fingerprint = 'f') => ({ kind: 'paragraph', text, locator: { fingerprint } });
const primaryWith = (...texts) => ({ blocks: texts.map((t, i) => para(t, `f${i}`)) });

// ---- plan ---------------------------------------------------------------------------------------

test('plan: replace_text_tracked { selector: {text}, findText, replaceText } is accepted, PRIMITIVE_INTEGRAL', () => {
  const r = fam.plan({ intent: 'replace_text_tracked', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'replace_text_tracked', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there', preservationMode: 'PRIMITIVE_INTEGRAL' });
});

test('plan: a custom id and dependsOn pass through', () => {
  const r = fam.plan({ intent: 'replace_text_tracked', id: 'my-step', selector: { text: 'H x' }, findText: 'x', replaceText: 'y', dependsOn: ['s0'] }, 1);
  assert.equal(r.ok, true);
  assert.equal(r.operation.id, 'my-step');
  assert.deepEqual(r.operation.dependsOn, ['s0']);
});

test('plan: RED CONTROL -- refuses an unsupported field, named (e.g. a caller-supplied author/user would land here)', () => {
  const r = fam.plan({ intent: 'replace_text_tracked', selector: { text: 'H' }, findText: 'x', replaceText: 'y', author: 'someone' }, 2);
  assert.equal(r.ok, false);
  assert.match(r.detail, /field-unsupported/);
});

test('plan: RED CONTROL -- refuses a missing/blank/wrong-shape selector.text', () => {
  for (const sel of [undefined, {}, { text: '' }, { text: '  ' }, { text: 5 }, { text: 'x', contains: true }]) {
    const r = fam.plan({ intent: 'replace_text_tracked', selector: sel, findText: 'x', replaceText: 'y' }, 3);
    assert.equal(r.ok, false, JSON.stringify(sel));
    assert.match(r.detail, /selector/);
  }
});

test('plan: RED CONTROL -- refuses a missing/empty findText', () => {
  for (const bad of [undefined, '', 5, null]) {
    const r = fam.plan({ intent: 'replace_text_tracked', selector: { text: 'H' }, findText: bad, replaceText: 'y' }, 4);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /findText/);
  }
});

test('plan: RED CONTROL -- refuses a missing/empty replaceText', () => {
  for (const bad of [undefined, '', 5, null]) {
    const r = fam.plan({ intent: 'replace_text_tracked', selector: { text: 'H' }, findText: 'x', replaceText: bad }, 5);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /replaceText/);
  }
});

test('plan: RED CONTROL -- refuses findText === replaceText (a no-op replacement is not a tracked change)', () => {
  const r = fam.plan({ intent: 'replace_text_tracked', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'world' }, 6);
  assert.equal(r.ok, false);
  assert.match(r.detail, /findText !== replaceText/);
});

// ---- classify -------------------------------------------------------------------------------

const emptyTrackedPrimary = (...texts) => ({ document: { trackChanges: { pendingRevisionCount: 0, allChanges: [] } }, blocks: texts.map((t, i) => para(t, `f${i}`)) });
const NO_TRACK_CHANGES = { trackChanges: undefined };

test('classify: a unique matching paragraph, exactly one occurrence of findText, no pending deletions -> APPLY', () => {
  const r = fam.classify(emptyTrackedPrimary('one', 'two words', 'three'), { selector: { text: 'two words' }, findText: 'words', replaceText: 'terms' });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.text, 'two words');
});

test('classify: RED CONTROL -- no matching paragraph -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(emptyTrackedPrimary('one', 'two'), { selector: { text: 'nope' }, findText: 'x', replaceText: 'y' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-tracked-target-not_found');
});

test('classify: RED CONTROL -- two paragraphs with the SAME text -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(emptyTrackedPrimary('same', 'same'), { selector: { text: 'same' }, findText: 'a', replaceText: 'b' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-tracked-target-ambiguous');
});

test('classify: RED CONTROL -- findText not present in the target\'s own text -> FAIL_CLOSED, named', () => {
  const r = fam.classify(emptyTrackedPrimary('hello world'), { selector: { text: 'hello world' }, findText: 'nope', replaceText: 'y' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-tracked-word-not_found');
});

test('classify: RED CONTROL -- findText occurs TWICE in the target\'s own text -> FAIL_CLOSED, named, occurrence count carried', () => {
  const r = fam.classify(emptyTrackedPrimary('aa bb aa'), { selector: { text: 'aa bb aa' }, findText: 'aa', replaceText: 'cc' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-tracked-word-ambiguous');
  assert.equal(r.evidence.occurrences, 2);
});

test('classify: RED CONTROL -- the #469 tracked-changes list is unreadable -> FAIL_CLOSED, named', () => {
  const r = fam.classify({ document: NO_TRACK_CHANGES, blocks: [para('hello world', 'f0')] }, { selector: { text: 'hello world' }, findText: 'world', replaceText: 'y' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'tracked-changes-unreadable');
});

function trackedPrimaryWithDeletion(text, deletedValue) {
  return {
    document: { trackChanges: { pendingRevisionCount: 1, allChanges: [{ type: 'TextRem', author: 'A', authorSeq: 0, date: '2026-01-01', reviewedElement: null, value: deletedValue }] } },
    blocks: [para(text, 'f0')],
  };
}

test('classify: RED CONTROL (GH #475 U1\'s own lesson, carried here) -- findText is ALREADY a pending deletion -> FAIL_CLOSED, named, never silently re-deleted', () => {
  const r = fam.classify(trackedPrimaryWithDeletion('hello world', 'world'), { selector: { text: 'hello world' }, findText: 'world', replaceText: 'y' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'replace-text-tracked-target-already-deleted');
});

test('classify: a DIFFERENT, not-yet-deleted word in the SAME paragraph still APPLIES, even with an unrelated pending deletion present', () => {
  const r = fam.classify(trackedPrimaryWithDeletion('hello world', 'hello'), { selector: { text: 'hello world' }, findText: 'world', replaceText: 'y' });
  assert.equal(r.state, 'APPLY');
});

// ---- resolve / preDispatchCheck -------------------------------------------------------------

test('resolve: a fresh matching paragraph resolves the target', () => {
  const r = fam.resolve(primaryWith('one', 'two'), {}, { operation: { intent: 'replace_text_tracked', selector: { text: 'two' } } });
  assert.equal(r.ok, true);
  assert.equal(r.target.text, 'two');
  assert.equal(r.ambiguity, null);
});

test('resolve: RED CONTROL -- the target text no longer matches (edited/removed meanwhile) refuses, named', () => {
  const r = fam.resolve(primaryWith('one', 'CHANGED'), {}, { operation: { intent: 'replace_text_tracked', selector: { text: 'two' } } });
  assert.equal(r.ok, false);
  assert.equal(r.target, null);
  assert.equal(r.ambiguity, 'NOT_FOUND');
});

test('resolve: an unsupported intent / missing operation refuses INVALID_SELECTOR', () => {
  assert.equal(fam.resolve(primaryWith('one'), {}, {}).ambiguity, 'INVALID_SELECTOR');
  assert.equal(fam.resolve(primaryWith('one'), {}, { operation: { intent: 'accept_change' } }).ambiguity, 'INVALID_SELECTOR');
});

test('preDispatchCheck: ok only when a target with readable text is resolved', () => {
  assert.deepEqual(fam.preDispatchCheck({}, { text: 'two' }), { ok: true });
  const bad = fam.preDispatchCheck({}, null);
  assert.equal(bad.ok, false);
  assert.equal(bad.dispatched, false);
});

// ---- lower / commandBody --------------------------------------------------------------------

test('lower: returns a callCommand with sessionAuthor + publicReceipt meta -- no Bridge, no runtime-gate field', () => {
  const r = fam.lower({ selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' });
  assert.equal(r.kind, 'callCommand');
  assert.deepEqual(r.meta, { family: 'track-replace', action: 'replace', sessionAuthor: true, publicReceipt: true, targetText: 'Hello world', findText: 'world', replaceText: 'there' });
  assert.equal(typeof r.body, 'string');
  assert.doesNotMatch(r.body, /__eoGh470RevisionWrite|bridge\.write|Bridge/);
});

test('commandBody: re-resolves the target paragraph, run-boundary padded range lookup, SAME-range AddText(after), brackets with SetTrackRevisions/IsTrackRevisions, NO author argument', () => {
  const body = fam.commandBody('Hello world', 'world', 'there');
  assert.match(body, /GetElementsCount/);
  assert.match(body, /\.IsTrackRevisions\(\)/);
  assert.match(body, /\.SetTrackRevisions\(true\)/);
  assert.match(body, /\.GetRange\(/);
  assert.match(body, /\.Delete\(\)/);
  assert.match(body, /\.AddText\(newWord, 'after'\)/);
  assert.match(body, /\.SetTrackRevisions\(wasTrackOn\)/);
  assert.doesNotMatch(body, /SetAssistantTrackRevisions/);
  assert.doesNotMatch(body, /__sessionAuthor/);
  assert.doesNotMatch(body, /GetTextPr|SetTextPr/, 'U2 ships with NO explicit format-copy step -- zero\'s own U1 acceptance');
  // ORDER: target-not-found precedes the first SetTrackRevisions call
  assert.ok(body.indexOf('replace-text-tracked-target-not_found') < body.indexOf('SetTrackRevisions(true'), 'target resolution must precede the engine call');
  assert.match(body, /replace-text-tracked-word-not_found/);
  assert.match(body, /replace-text-tracked-word-ambiguous/);
  assert.match(body, /replace-text-tracked-range-mismatch/);
  assert.match(body, /track-restore-failed/);
  assert.match(body, /"Hello world"/);
  assert.match(body, /"world"/);
  assert.match(body, /"there"/);
});

// ---- verify -------------------------------------------------------------------------------------

const trackedPrimary = (...entries) => ({
  document: { trackChanges: { pendingRevisionCount: entries.length, allChanges: entries.map((e, i) => ({ type: e.kind === 'ins' ? 'TextAdd' : 'TextRem', author: e.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: e.value })), textChanges: { TextAdd: [], TextRem: [] } } },
  blocks: [],
});
const TRACKED_UNREADABLE = { document: { trackChanges: undefined }, blocks: [] };

test('verifyPrimitive: ok when a NEW pending deletion carrying findText AND a NEW pending insertion carrying replaceText both appear in the after-list', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const before = trackedPrimary();
  const after = trackedPrimary({ kind: 'del', value: 'world' }, { kind: 'ins', value: 'there' });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.evidence.expectedDeletion, 'world');
  assert.equal(r.evidence.expectedInsertion, 'there');
});

test('verifyPrimitive: RED CONTROL -- no matching pending deletion in the after-list', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const after = trackedPrimary({ kind: 'ins', value: 'there' });
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: after });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-deletion-not-found');
});

test('verifyPrimitive: RED CONTROL -- no matching pending insertion in the after-list', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const after = trackedPrimary({ kind: 'del', value: 'world' });
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: after });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-insertion-not-found');
});

test('verifyPrimitive: RED CONTROL -- an UNRELATED pending deletion (wrong value) must not satisfy this operation', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const after = trackedPrimary({ kind: 'del', value: 'other' }, { kind: 'ins', value: 'there' });
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: after });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-deletion-not-found');
});

test('verifyPrimitive: RED CONTROL -- the tracked-changes list is unreadable on either side', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const after = trackedPrimary({ kind: 'del', value: 'world' }, { kind: 'ins', value: 'there' });
  assert.equal(fam.verifyPrimitive(op, { primary: TRACKED_UNREADABLE }, { primary: after }).evidence.reason, 'before-tracked-changes-unreadable');
  assert.equal(fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: TRACKED_UNREADABLE }).evidence.reason, 'after-tracked-changes-unreadable');
});

function richBlock(engineInternalId, text, ...extraRunTexts) {
  return { kind: 'paragraph', text, locator: { fingerprint: engineInternalId }, engineInternalId, runs: [{ text }, ...extraRunTexts.map(t => ({ text: t }))] };
}
function paragraphBoundPrimary({ blocks, deletions, insertions }) {
  return {
    document: {
      trackChanges: {
        pendingRevisionCount: deletions.length + insertions.length,
        allChanges: [
          ...deletions.map((c, i) => ({ type: 'TextRem', author: c.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: c.value })),
          ...insertions.map((c, i) => ({ type: 'TextAdd', author: c.author || 'A', authorSeq: i + deletions.length, date: `2026-02-0${i + 1}`, reviewedElement: null, value: c.value })),
        ],
        textChanges: { TextAdd: insertions.map(c => ({ text: c.value })), TextRem: deletions.map(c => ({ text: c.value })) },
      },
    },
    blocks,
  };
}

test('verifyPrimitive: paragraph-bound -- a deletion+insertion match BOTH in the TARGET paragraph passes, with evidence.paragraphBound true', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const beforeBlocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other')];
  const afterBlocks = [richBlock('eng-1', 'Hello world', 'world', 'there'), richBlock('eng-2', 'Other')];
  const before = paragraphBoundPrimary({ blocks: beforeBlocks, deletions: [], insertions: [] });
  const after = paragraphBoundPrimary({ blocks: afterBlocks, deletions: [{ value: 'world' }], insertions: [{ value: 'there' }] });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyPrimitive: RED CONTROL, paragraph-bound -- the SAME values landing in the WRONG paragraph must NOT pass', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const beforeBlocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other')];
  const afterBlocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other', 'there')];
  const before = paragraphBoundPrimary({ blocks: beforeBlocks, deletions: [], insertions: [] });
  const after = paragraphBoundPrimary({ blocks: afterBlocks, deletions: [{ value: 'world' }], insertions: [{ value: 'there' }] });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyPrimitive: paragraphBound is false (documented fallback) when the target cannot be resolved', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const after = trackedPrimary({ kind: 'del', value: 'world' }, { kind: 'ins', value: 'there' });
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: after });
  assert.equal(r.ok, true);
  assert.equal(r.evidence.paragraphBound, false);
});

test('wholeTaskChecks: RED CONTROL, paragraph-bound -- the same values in the wrong paragraph must NOT satisfy L2 either', () => {
  const blocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other', 'there')];
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' }, { primary: paragraphBoundPrimary({ blocks, deletions: [{ value: 'world' }], insertions: [{ value: 'there' }] }) });
  assert.equal(checks[0].ok, false);
});

test('verifyPreservation: PRIMITIVE_INTEGRAL -- reuses verifyPrimitive\'s own evidence, same placement as delete_text_tracked/insert_text_tracked', () => {
  const op = { selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  const before = { primary: trackedPrimary() };
  const after = { primary: trackedPrimary({ kind: 'del', value: 'world' }, { kind: 'ins', value: 'there' }) };
  assert.deepEqual(fam.verifyPreservation(op, before, after), fam.verifyPrimitive(op, before, after));
});

// ---- wholeTaskChecks / producedText -----------------------------------------------------------

test('wholeTaskChecks: ok when the final pending-change list carries BOTH the deletion and the insertion', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' }, { primary: trackedPrimary({ kind: 'del', value: 'world' }, { kind: 'ins', value: 'there' }) });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
});

test('wholeTaskChecks: RED CONTROL -- not ok when only the deletion (or only the insertion) is present', () => {
  const op = { id: 's0', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there' };
  assert.equal(fam.wholeTaskChecks(op, { primary: trackedPrimary({ kind: 'del', value: 'world' }) })[0].ok, false);
  assert.equal(fam.wholeTaskChecks(op, { primary: trackedPrimary({ kind: 'ins', value: 'there' }) })[0].ok, false);
  assert.equal(fam.wholeTaskChecks(op, { primary: trackedPrimary() })[0].ok, false);
});

test('producedText: null -- no ref-chaining in v1', () => {
  assert.equal(fam.producedText(), null);
});

// ---- INTENTS ------------------------------------------------------------------------------------

test('INTENTS is exactly [replace_text_tracked]', () => {
  assert.deepEqual([...fam.INTENTS], ['replace_text_tracked']);
});

// ---- schema (tested directly against DOCX_STEP_SCHEMAS_ALL, independent of the allowlist) -------

const problem = step => check(D.DOCX_STEP_SCHEMAS_ALL.replace_text_tracked, step, 'step');
const wellFormed = (over = {}) => ({ intent: 'replace_text_tracked', selector: { text: 'Hello world' }, findText: 'world', replaceText: 'there', ...over });

test('schema: a well-formed step passes', () => {
  assert.equal(problem(wellFormed()), null);
  assert.equal(problem(wellFormed({ id: 'my-step' })), null);
});

test('schema: RED CONTROL -- an author/user/identity field at the step\'s own top level is REFUSED, before the family ever sees it', () => {
  for (const key of ['author', 'user', 'uid', 'requester', 'impersonate']) {
    assert.notEqual(problem(wellFormed({ [key]: 'someone' })), null, key);
  }
});

test('schema: RED CONTROL -- an author field INSIDE selector is also refused (selector.additionalProperties: false)', () => {
  assert.notEqual(problem(wellFormed({ selector: { text: 'Hello world', author: 'someone' } })), null);
});

test('schema: RED CONTROL -- missing/blank selector.text, findText or replaceText, wrong types', () => {
  for (const over of [{ selector: {} }, { selector: { text: '' } }, { selector: { text: 5 } }, { findText: '' }, { findText: 5 }, { replaceText: '' }, { replaceText: 5 }]) {
    assert.notEqual(problem(wellFormed(over)), null, JSON.stringify(over));
  }
});

test('schema: findText === replaceText passes SCHEMA validation (the cross-field check lives in the planner, not the schema)', () => {
  assert.equal(problem(wellFormed({ findText: 'world', replaceText: 'world' })), null);
});

test('schema: the intent is RELEASED (the owner, 2026-11-13) -- on DOCX_WRITE_ALLOWLIST, published in DOCX_STEP_SCHEMAS/DOCX_CONSTRAINTS', () => {
  const W = require('../../src/server/write-tools.cjs');
  assert.equal(W.DOCX_WRITE_ALLOWLIST.includes('replace_text_tracked'), true);
  assert.ok(D.DOCX_STEP_SCHEMAS.replace_text_tracked);
  assert.notEqual(D.DOCX_CONSTRAINTS.replace_text_tracked, undefined);
  assert.ok(D.DOCX_STEP_SCHEMAS_ALL.replace_text_tracked && D.DOCX_CONSTRAINTS_ALL.replace_text_tracked, 'still routed + coded');
});
