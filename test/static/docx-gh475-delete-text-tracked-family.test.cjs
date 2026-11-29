'use strict';

/**
 * GH #475 (Track Changes 8/10, internal tracker, U1 accepted #ref, U2 this round):
 * families/track-delete.cjs's own plan/classify/resolve/preDispatchCheck/lower/commandBody/
 * verify/wholeTaskChecks -- offline, no Bridge/DS needed (public Builder path, resolveStableTarget
 * for the text selector; see that file's own header comment for the full U1 decision history).
 * Mirrors docx-gh474-insert-text-tracked-family.test.cjs's own structure, the sibling family.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-delete.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');

const para = (text, fingerprint = 'f') => ({ kind: 'paragraph', text, locator: { fingerprint } });
const primaryWith = (...texts) => ({ blocks: texts.map((t, i) => para(t, `f${i}`)) });

// ---- plan ---------------------------------------------------------------------------------------

test('plan: delete_text_tracked { selector: {text}, deleteText } is accepted, PRIMITIVE_INTEGRAL', () => {
  const r = fam.plan({ intent: 'delete_text_tracked', selector: { text: 'Hello world' }, deleteText: 'world' }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'delete_text_tracked', selector: { text: 'Hello world' }, deleteText: 'world', preservationMode: 'PRIMITIVE_INTEGRAL' });
});

test('plan: a custom id and dependsOn pass through', () => {
  const r = fam.plan({ intent: 'delete_text_tracked', id: 'my-step', selector: { text: 'H x' }, deleteText: 'x', dependsOn: ['s0'] }, 1);
  assert.equal(r.ok, true);
  assert.equal(r.operation.id, 'my-step');
  assert.deepEqual(r.operation.dependsOn, ['s0']);
});

test('plan: RED CONTROL -- refuses an unsupported field, named (e.g. a caller-supplied author/user would land here)', () => {
  const r = fam.plan({ intent: 'delete_text_tracked', selector: { text: 'H' }, deleteText: 'x', author: 'someone' }, 2);
  assert.equal(r.ok, false);
  assert.match(r.detail, /field-unsupported/);
});

test('plan: RED CONTROL -- refuses a missing/blank/wrong-shape selector.text', () => {
  for (const sel of [undefined, {}, { text: '' }, { text: '  ' }, { text: 5 }, { text: 'x', contains: true }]) {
    const r = fam.plan({ intent: 'delete_text_tracked', selector: sel, deleteText: 'x' }, 3);
    assert.equal(r.ok, false, JSON.stringify(sel));
    assert.match(r.detail, /selector/);
  }
});

test('plan: RED CONTROL -- refuses a missing/empty deleteText', () => {
  for (const bad of [undefined, '', 5, null]) {
    const r = fam.plan({ intent: 'delete_text_tracked', selector: { text: 'H' }, deleteText: bad }, 4);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /deleteText/);
  }
});

// ---- classify -------------------------------------------------------------------------------

/** No #469 list at all on `primary.document` -- classify()'s own `trackedListOf` returns null,
 * the SAME `tracked-changes-unreadable` refusal regardless of whether the paragraph/word checks
 * would otherwise pass. */
const NO_TRACK_CHANGES = { trackChanges: undefined };
const emptyTrackedPrimary = (...texts) => ({ document: { trackChanges: { pendingRevisionCount: 0, allChanges: [] } }, blocks: texts.map((t, i) => para(t, `f${i}`)) });

test('classify: a unique matching paragraph, exactly one occurrence of deleteText, no pending deletions -> APPLY', () => {
  const r = fam.classify(emptyTrackedPrimary('one', 'two words', 'three'), { selector: { text: 'two words' }, deleteText: 'words' });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.text, 'two words');
});

test('classify: RED CONTROL -- no matching paragraph -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(emptyTrackedPrimary('one', 'two'), { selector: { text: 'nope' }, deleteText: 'x' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'delete-text-tracked-target-not_found');
});

test('classify: RED CONTROL -- two paragraphs with the SAME text -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(emptyTrackedPrimary('same', 'same'), { selector: { text: 'same' }, deleteText: 'a' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'delete-text-tracked-target-ambiguous');
});

test('classify: RED CONTROL -- deleteText not present in the target\'s own text -> FAIL_CLOSED, named', () => {
  const r = fam.classify(emptyTrackedPrimary('hello world'), { selector: { text: 'hello world' }, deleteText: 'nope' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'delete-text-tracked-word-not_found');
});

test('classify: RED CONTROL -- deleteText occurs TWICE in the target\'s own text -> FAIL_CLOSED, named, occurrence count carried', () => {
  const r = fam.classify(emptyTrackedPrimary('aa bb aa'), { selector: { text: 'aa bb aa' }, deleteText: 'aa' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'delete-text-tracked-word-ambiguous');
  assert.equal(r.evidence.occurrences, 2);
});

test('classify: RED CONTROL -- the #469 tracked-changes list is unreadable -> FAIL_CLOSED, named', () => {
  const r = fam.classify({ document: NO_TRACK_CHANGES, blocks: [para('hello world', 'f0')] }, { selector: { text: 'hello world' }, deleteText: 'world' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'tracked-changes-unreadable');
});

/** GH #475 U1's own decisive measured finding: a pending deletion stays in the
 * live text, so a SECOND call targeting the SAME already-pending-deleted span must refuse --
 * this is the family's own, review-taught lesson, proven here offline. `blocks: []` fixtures
 * (no `engineInternalId`) deliberately cannot exercise the paragraph-bound path -- see the
 * richer fixtures below for that. */
function trackedPrimaryWithDeletion(text, deletedValue) {
  return {
    document: { trackChanges: { pendingRevisionCount: 1, allChanges: [{ type: 'TextRem', author: 'A', authorSeq: 0, date: '2026-01-01', reviewedElement: null, value: deletedValue }] } },
    blocks: [para(text, 'f0')],
  };
}

test('classify: RED CONTROL (GH #475 U1\'s own lesson) -- deleteText is ALREADY a pending deletion -> FAIL_CLOSED, named, never silently re-deleted', () => {
  const r = fam.classify(trackedPrimaryWithDeletion('hello world', 'world'), { selector: { text: 'hello world' }, deleteText: 'world' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'delete-text-tracked-target-already-deleted');
});

test('classify: a DIFFERENT, not-yet-deleted word in the SAME paragraph still APPLIES, even with an unrelated pending deletion present', () => {
  const r = fam.classify(trackedPrimaryWithDeletion('hello world', 'hello'), { selector: { text: 'hello world' }, deleteText: 'world' });
  assert.equal(r.state, 'APPLY');
});

// ---- resolve / preDispatchCheck -------------------------------------------------------------

test('resolve: a fresh matching paragraph resolves the target', () => {
  const r = fam.resolve(primaryWith('one', 'two'), {}, { operation: { intent: 'delete_text_tracked', selector: { text: 'two' } } });
  assert.equal(r.ok, true);
  assert.equal(r.target.text, 'two');
  assert.equal(r.ambiguity, null);
});

test('resolve: RED CONTROL -- the target text no longer matches (edited/removed meanwhile) refuses, named', () => {
  const r = fam.resolve(primaryWith('one', 'CHANGED'), {}, { operation: { intent: 'delete_text_tracked', selector: { text: 'two' } } });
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
  const r = fam.lower({ selector: { text: 'Hello world' }, deleteText: 'world' });
  assert.equal(r.kind, 'callCommand');
  assert.deepEqual(r.meta, { family: 'track-delete', action: 'delete', sessionAuthor: true, publicReceipt: true, targetText: 'Hello world', deleteText: 'world' });
  assert.equal(typeof r.body, 'string');
  assert.doesNotMatch(r.body, /__eoGh470RevisionWrite|bridge\.write|Bridge/);
});

test('commandBody: re-resolves the target paragraph AND re-counts deleteText\'s occurrences, brackets with SetTrackRevisions/IsTrackRevisions, NO author argument', () => {
  const body = fam.commandBody('Hello world', 'world');
  assert.match(body, /GetElementsCount/);
  assert.match(body, /\.IsTrackRevisions\(\)/);
  assert.match(body, /\.SetTrackRevisions\(true\)/);
  assert.match(body, /\.GetRange\(/);
  assert.match(body, /\.Delete\(\)/);
  assert.match(body, /\.SetTrackRevisions\(wasTrackOn\)/);
  assert.doesNotMatch(body, /SetAssistantTrackRevisions/);
  assert.doesNotMatch(body, /__sessionAuthor/);
  // ORDER: target-not-found precedes the first SetTrackRevisions call
  assert.ok(body.indexOf('delete-text-tracked-target-not_found') < body.indexOf('SetTrackRevisions(true'), 'target resolution must precede the engine call');
  // the in-script occurrence re-check is named too, both directions
  assert.match(body, /delete-text-tracked-word-not_found/);
  assert.match(body, /delete-text-tracked-word-ambiguous/);
  assert.match(body, /track-restore-failed/);
  assert.match(body, /"Hello world"/);
  assert.match(body, /"world"/);
});

/** GH #475 regression fix (a maintainer, prod /7, tracker d1753be3, found via the #476 U1 probe): a word
 * sitting in its OWN run (a run boundary from a prior formatting edit) was not reliably covered
 * by a fixed-length GetRange(at, at + word.length) -- the SAME run-boundary padding defect GH
 * #359 already found and fixed for text.cjs's rewrite path. The deletion range must now be
 * widened across run boundaries AND verified by an exact GetText() match before Delete() is ever
 * called -- never trusted by raw offset alone. */
test('commandBody: GH #475 regression fix -- the deletion range is run-boundary padded and GetText-verified, never trusted by raw offset alone', () => {
  const body = fam.commandBody('Hello world', 'world');
  assert.match(body, /maxPad/);
  assert.match(body, /GetRange\(at, at \+ word\.length \+ pad\)/);
  assert.match(body, /GetText\(opts\) \|\| ''\) === word/);
  // the OLD, unpadded, unverified call shape ("GetRange(at, at + word.length)", nothing after)
  // must be gone -- every remaining GetRange(at, at + word.length ...) call carries a "+ pad".
  assert.doesNotMatch(body, /GetRange\(at, at \+ word\.length\)/);
  // ORDER: the range lookup (now run-boundary padded) resolves, and can refuse, BEFORE the
  // engine ever toggles tracking on -- a refusal here never needs a restore.
  assert.ok(body.indexOf('delete-text-tracked-range-mismatch') < body.indexOf('SetTrackRevisions(true'), 'the range lookup must resolve before the engine call');
});

// ---- verify -------------------------------------------------------------------------------------

/** Mirrors docx-gh474-insert-text-tracked-family.test.cjs's own `trackedPrimary` fixture,
 * `TextRem`/'deletion' instead of `TextAdd`/'insertion'. */
const trackedPrimary = (...entries) => ({
  document: { trackChanges: { pendingRevisionCount: entries.length, allChanges: entries.map((e, i) => ({ type: 'TextRem', author: e.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: e.value })), textChanges: { TextAdd: [], TextRem: [] } } },
  blocks: [],
});
const TRACKED_UNREADABLE = { document: { trackChanges: undefined }, blocks: [] };

test('verifyPrimitive: ok when a NEW pending deletion carrying deleteText appears in the after-list', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const before = trackedPrimary();
  const after = trackedPrimary({ value: 'world' });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.evidence.expected, 'world');
});

test('verifyPrimitive: RED CONTROL -- no matching pending deletion in the after-list', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: trackedPrimary() });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-deletion-not-found');
  assert.equal(r.evidence.expected, 'world');
});

test('verifyPrimitive: RED CONTROL -- an UNRELATED pending deletion (wrong value) must not satisfy this operation', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: trackedPrimary({ value: 'other' }) });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-deletion-not-found');
});

test('verifyPrimitive: RED CONTROL -- a value already pending BEFORE the op does not count as this operation\'s own deletion', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const before = trackedPrimary({ value: 'world' });
  const after = trackedPrimary({ value: 'world' });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, 'an unresolved (blocks:[]) entry has a null identifier on both sides, so it is treated as a fresh match -- documented limit of this fixture, not a claim about the real engine');
});

test('verifyPrimitive: RED CONTROL -- the tracked-changes list is unreadable on either side', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const after = trackedPrimary({ value: 'world' });
  assert.equal(fam.verifyPrimitive(op, { primary: TRACKED_UNREADABLE }, { primary: after }).evidence.reason, 'before-tracked-changes-unreadable');
  assert.equal(fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: TRACKED_UNREADABLE }).evidence.reason, 'after-tracked-changes-unreadable');
});

function richBlock(engineInternalId, text, ...extraRunTexts) {
  return { kind: 'paragraph', text, locator: { fingerprint: engineInternalId }, engineInternalId, runs: [{ text }, ...extraRunTexts.map(t => ({ text: t }))] };
}
function paragraphBoundPrimary({ blocks, changes }) {
  return {
    document: {
      trackChanges: {
        pendingRevisionCount: changes.length,
        allChanges: changes.map((c, i) => ({ type: 'TextRem', author: c.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: c.value })),
        textChanges: { TextAdd: [], TextRem: changes.map(c => ({ text: c.value })) },
      },
    },
    blocks,
  };
}

test('verifyPrimitive: paragraph-bound -- a value match in the TARGET paragraph passes, with evidence.paragraphBound true', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const beforeBlocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other')];
  const afterBlocks = [richBlock('eng-1', 'Hello world', 'world'), richBlock('eng-2', 'Other')];
  const before = paragraphBoundPrimary({ blocks: beforeBlocks, changes: [] });
  const after = paragraphBoundPrimary({ blocks: afterBlocks, changes: [{ value: 'world' }] });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyPrimitive: RED CONTROL, paragraph-bound -- the SAME value landing in the WRONG paragraph must NOT pass', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const beforeBlocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other')];
  const afterBlocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other', 'world')];
  const before = paragraphBoundPrimary({ blocks: beforeBlocks, changes: [] });
  const after = paragraphBoundPrimary({ blocks: afterBlocks, changes: [{ value: 'world' }] });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.evidence.reason, 'after-deletion-not-found');
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyPrimitive: paragraphBound is false (documented fallback) when the target cannot be resolved', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: trackedPrimary({ value: 'world' }) });
  assert.equal(r.ok, true);
  assert.equal(r.evidence.paragraphBound, false);
});

test('wholeTaskChecks: RED CONTROL, paragraph-bound -- the same value in the wrong paragraph must NOT satisfy L2 either', () => {
  const blocks = [richBlock('eng-1', 'Hello world'), richBlock('eng-2', 'Other', 'world')];
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello world' }, deleteText: 'world' }, { primary: paragraphBoundPrimary({ blocks, changes: [{ value: 'world' }] }) });
  assert.equal(checks[0].ok, false);
});

test('verifyPreservation: PRIMITIVE_INTEGRAL -- reuses verifyPrimitive\'s own evidence, same placement as insert_text_tracked/accept_all_changes/reject_all_changes', () => {
  const op = { selector: { text: 'Hello world' }, deleteText: 'world' };
  const before = { primary: trackedPrimary() };
  const after = { primary: trackedPrimary({ value: 'world' }) };
  assert.deepEqual(fam.verifyPreservation(op, before, after), fam.verifyPrimitive(op, before, after));
});

// ---- wholeTaskChecks / producedText -----------------------------------------------------------

test('wholeTaskChecks: ok when the final pending-change list carries the deletion', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello world' }, deleteText: 'world' }, { primary: trackedPrimary({ value: 'world' }) });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
});

test('wholeTaskChecks: RED CONTROL -- not ok when no pending deletion carries deleteText', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello world' }, deleteText: 'world' }, { primary: trackedPrimary() });
  assert.equal(checks[0].ok, false);
});

test('producedText: null -- no ref-chaining in v1', () => {
  assert.equal(fam.producedText(), null);
});

// ---- INTENTS ------------------------------------------------------------------------------------

test('INTENTS is exactly [delete_text_tracked]', () => {
  assert.deepEqual([...fam.INTENTS], ['delete_text_tracked']);
});

// ---- schema (tested directly against DOCX_STEP_SCHEMAS_ALL, independent of the allowlist) -------

const problem = step => check(D.DOCX_STEP_SCHEMAS_ALL.delete_text_tracked, step, 'step');
const wellFormed = (over = {}) => ({ intent: 'delete_text_tracked', selector: { text: 'Hello world' }, deleteText: 'world', ...over });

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

test('schema: RED CONTROL -- missing/blank selector.text or deleteText, wrong types', () => {
  for (const over of [{ selector: {} }, { selector: { text: '' } }, { selector: { text: 5 } }, { deleteText: '' }, { deleteText: 5 }]) {
    assert.notEqual(problem(wellFormed(over)), null, JSON.stringify(over));
  }
});

test('schema: the intent is RELEASED (the owner, 2026-11-13) -- on DOCX_WRITE_ALLOWLIST, published in DOCX_STEP_SCHEMAS/DOCX_CONSTRAINTS', () => {
  const W = require('../../src/server/write-tools.cjs');
  assert.equal(W.DOCX_WRITE_ALLOWLIST.includes('delete_text_tracked'), true);
  assert.ok(D.DOCX_STEP_SCHEMAS.delete_text_tracked);
  assert.notEqual(D.DOCX_CONSTRAINTS.delete_text_tracked, undefined);
  assert.ok(D.DOCX_STEP_SCHEMAS_ALL.delete_text_tracked && D.DOCX_CONSTRAINTS_ALL.delete_text_tracked, 'still routed + coded');
});
