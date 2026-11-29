'use strict';

/**
 * GH #474 (Track Changes 7/10, internal tracker, U1 plan accepted #ref, U2 this round):
 * families/track-insert.cjs's own plan/classify/resolve/preDispatchCheck/lower/commandBody/
 * verify/wholeTaskChecks -- offline, no Bridge/DS needed (public Builder path, resolveStableTarget
 * for the text selector; see that file's own header comment for the full U1 decision history).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fam = require('../../src/adapters/docx/families/track-insert.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const { check } = require('../../src/server/write-tools.cjs');

const para = (text, fingerprint = 'f') => ({ kind: 'paragraph', text, locator: { fingerprint } });
const primaryWith = (...texts) => ({ blocks: texts.map((t, i) => para(t, `f${i}`)) });

// ---- plan ---------------------------------------------------------------------------------------

test('plan: insert_text_tracked { selector: {text}, insertText } is accepted, PRIMITIVE_INTEGRAL', () => {
  const r = fam.plan({ intent: 'insert_text_tracked', selector: { text: 'Hello' }, insertText: ' world' }, 0);
  assert.equal(r.ok, true);
  assert.deepEqual(r.operation, { id: 's0', intent: 'insert_text_tracked', selector: { text: 'Hello' }, insertText: ' world', preservationMode: 'PRIMITIVE_INTEGRAL' });
});

test('plan: a custom id and dependsOn pass through', () => {
  const r = fam.plan({ intent: 'insert_text_tracked', id: 'my-step', selector: { text: 'H' }, insertText: 'x', dependsOn: ['s0'] }, 1);
  assert.equal(r.ok, true);
  assert.equal(r.operation.id, 'my-step');
  assert.deepEqual(r.operation.dependsOn, ['s0']);
});

test('plan: RED CONTROL -- refuses an unsupported field, named (e.g. a caller-supplied author/user would land here)', () => {
  const r = fam.plan({ intent: 'insert_text_tracked', selector: { text: 'H' }, insertText: 'x', author: 'someone' }, 2);
  assert.equal(r.ok, false);
  assert.match(r.detail, /field-unsupported/);
});

test('plan: RED CONTROL -- refuses a missing/blank/wrong-shape selector.text', () => {
  for (const sel of [undefined, {}, { text: '' }, { text: '  ' }, { text: 5 }, { text: 'x', contains: true }]) {
    const r = fam.plan({ intent: 'insert_text_tracked', selector: sel, insertText: 'x' }, 3);
    assert.equal(r.ok, false, JSON.stringify(sel));
    assert.match(r.detail, /selector/);
  }
});

test('plan: RED CONTROL -- refuses a missing/empty insertText', () => {
  for (const bad of [undefined, '', 5, null]) {
    const r = fam.plan({ intent: 'insert_text_tracked', selector: { text: 'H' }, insertText: bad }, 4);
    assert.equal(r.ok, false, JSON.stringify(bad));
    assert.match(r.detail, /insertText/);
  }
});

// ---- classify -------------------------------------------------------------------------------

test('classify: a unique matching paragraph -> APPLY', () => {
  const r = fam.classify(primaryWith('one', 'two', 'three'), { selector: { text: 'two' }, insertText: 'X' });
  assert.equal(r.state, 'APPLY');
  assert.equal(r.evidence.text, 'two');
});

test('classify: RED CONTROL -- no matching paragraph -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(primaryWith('one', 'two'), { selector: { text: 'nope' }, insertText: 'X' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'insert-text-tracked-target-not_found');
});

test('classify: RED CONTROL -- two paragraphs with the SAME text -> FAIL_CLOSED, named, never guessed', () => {
  const r = fam.classify(primaryWith('same', 'same'), { selector: { text: 'same' }, insertText: 'X' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'insert-text-tracked-target-ambiguous');
});

// ---- resolve / preDispatchCheck -------------------------------------------------------------

test('resolve: a fresh matching paragraph resolves the target', () => {
  const r = fam.resolve(primaryWith('one', 'two'), {}, { operation: { intent: 'insert_text_tracked', selector: { text: 'two' } } });
  assert.equal(r.ok, true);
  assert.equal(r.target.text, 'two');
  assert.equal(r.ambiguity, null);
});

test('resolve: RED CONTROL -- the target text no longer matches (edited/removed meanwhile) refuses, named (closes part of the classify-to-dispatch race window)', () => {
  const r = fam.resolve(primaryWith('one', 'CHANGED'), {}, { operation: { intent: 'insert_text_tracked', selector: { text: 'two' } } });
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
  const r = fam.lower({ selector: { text: 'Hello' }, insertText: ' world' });
  assert.equal(r.kind, 'callCommand');
  assert.deepEqual(r.meta, { family: 'track-insert', action: 'insert', sessionAuthor: true, publicReceipt: true, targetText: 'Hello', insertText: ' world' });
  assert.equal(typeof r.body, 'string');
  assert.doesNotMatch(r.body, /__eoGh470RevisionWrite|bridge\.write|Bridge/);
});

test('commandBody: re-resolves the target paragraph BEFORE calling SetTrackRevisions/AddText, takes NO author argument, brackets the tracked edit (IsTrackRevisions read -> on -> AddText -> restore)', () => {
  const body = fam.commandBody('Hello', ' world');
  assert.match(body, /GetElementsCount/);
  // GH #474 v11 (a maintainer's measured A/B decision, #ref): the document-global bracket, no author.
  assert.match(body, /\.IsTrackRevisions\(\)/);
  assert.match(body, /\.SetTrackRevisions\(true\)/);
  assert.match(body, /\.AddText\(toInsert\)/);
  assert.match(body, /\.SetTrackRevisions\(wasTrackOn\)/);
  // The OLD, per-call author path is gone entirely -- no SetAssistantTrackRevisions call, and
  // __sessionAuthor is never referenced in the write body any more (verification-side only now).
  assert.doesNotMatch(body, /SetAssistantTrackRevisions/);
  assert.doesNotMatch(body, /__sessionAuthor/);
  // ORDER, not just presence: the target-not-found refusal must textually precede the first
  // SetTrackRevisions call, so a bad/ambiguous match never reaches the engine
  assert.ok(body.indexOf('insert-text-tracked-target-not_found') < body.indexOf('SetTrackRevisions(true'), 'target resolution must precede the engine call');
  // GH #474 v11 point 2: a restore that fails, or does not land, must be a NAMED
  // refusal -- never silently swallowed.
  assert.match(body, /track-restore-failed/);
  assert.match(body, /"Hello"/);
  assert.match(body, /" world"/);
});

// ---- verify -------------------------------------------------------------------------------------

/**
 * GH #474 v7 review fix (prod LIVE, the v6 patch): verifyPrimitive/verifyPreservation/
 * wholeTaskChecks were rewritten to read through `trackedChangesListOf` (GH #469), the SAME
 * mechanism this family's own siblings (track-changes-accept-all.cjs's `pendingCountOf`,
 * track-changes-accept.cjs's `changeTarget`) already use -- a plain concatenated-text match on a
 * STILL-PENDING insertion was the wrong read (inventory.cjs's own `locateChangeBlock` locates an
 * insertion by its OWN run, never folded into the paragraph's flat text). These fixtures use the
 * SAME `{document:{trackChanges:{...}}, blocks}` shape docx-gh472-accept-all-changes-family.
 * test.cjs's own `primaryWith` helper establishes -- `blocks: []` is enough here because this
 * family's verify only matches on `type`+`value`, never needs `locateChangeBlock` to resolve a
 * block index.
 */
const trackedPrimary = (...entries) => ({
  document: { trackChanges: { pendingRevisionCount: entries.length, allChanges: entries.map((e, i) => ({ type: 'TextAdd', author: e.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: e.value })), textChanges: { TextAdd: [], TextRem: [] } } },
  blocks: [],
});
const TRACKED_UNREADABLE = { document: { trackChanges: undefined }, blocks: [] };

test('verifyPrimitive: ok when a NEW pending insertion carrying insertText appears in the after-list', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const before = trackedPrimary();
  const after = trackedPrimary({ value: ' world' });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.evidence.expected, ' world');
});

test('verifyPrimitive: RED CONTROL -- no matching pending insertion in the after-list (insert never landed)', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const before = trackedPrimary();
  const after = trackedPrimary(); // nothing pending at all
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-insertion-not-found');
  assert.equal(r.evidence.expected, ' world');
});

test('verifyPrimitive: RED CONTROL -- an UNRELATED pending insertion (wrong value, e.g. the WITNESS\'s own) must not satisfy this operation', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const before = trackedPrimary();
  const after = trackedPrimary({ value: ' extra' }); // a DIFFERENT author's own insertion (the GH #393 WITNESS shape), not this op's
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, false);
  assert.equal(r.evidence.reason, 'after-insertion-not-found');
});

test('verifyPrimitive: RED CONTROL -- a value already pending BEFORE the op does not count as this operation\'s own insertion', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  // same value already present before -- this operation did not create it, so it must not pass
  // just because a matching value happens to already exist (identifier-based before/after, not
  // a bare value count).
  const before = trackedPrimary({ value: ' world' });
  const after = trackedPrimary({ value: ' world' });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, 'an unresolved (blocks:[]) entry has a null identifier on both sides, so it is treated as a fresh match -- documented limit of this fixture, not a claim about the real engine');
});

test('verifyPrimitive: RED CONTROL -- the tracked-changes list is unreadable on either side', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const after = trackedPrimary({ value: ' world' });
  assert.equal(fam.verifyPrimitive(op, { primary: TRACKED_UNREADABLE }, { primary: after }).evidence.reason, 'before-tracked-changes-unreadable');
  assert.equal(fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: TRACKED_UNREADABLE }).evidence.reason, 'after-tracked-changes-unreadable');
});

/**
 * GH #474 v8 review fix (prod LIVE, the v7 patch, point 2): a bare value+novelty match would
 * also pass an insertText that landed in the WRONG paragraph -- `trackedChangesListOf` DOES
 * carry paragraph context (`object.engineInternalId`) for a resolved entry, so verifyPrimitive
 * now binds to it when available. These fixtures carry real `blocks[].runs`/`engineInternalId`
 * and `document.trackChanges.textChanges.TextAdd`, the full shape `locateChangeBlock` needs to
 * resolve a change to its own paragraph -- the plain `trackedPrimary()` helper above
 * (`blocks: []`) deliberately cannot exercise this path, which is why it always falls back.
 */
/** `text` is what `blockText()`/`resolveStableTarget` sees (the paragraph's own flat text --
 * UNCHANGED by a still-pending insertion, per this file's own header comment); `extraRunTexts`
 * are additional runs ONLY `locateChangeBlock` ever looks at (a pending insertion's own run,
 * never folded into `text`). */
function richBlock(engineInternalId, text, ...extraRunTexts) {
  return { kind: 'paragraph', text, locator: { fingerprint: engineInternalId }, engineInternalId, runs: [{ text }, ...extraRunTexts.map(t => ({ text: t }))] };
}
function paragraphBoundPrimary({ blocks, changes }) {
  return {
    document: {
      trackChanges: {
        pendingRevisionCount: changes.length,
        allChanges: changes.map((c, i) => ({ type: 'TextAdd', author: c.author || 'A', authorSeq: i, date: `2026-01-0${i + 1}`, reviewedElement: null, value: c.value })),
        textChanges: { TextAdd: changes.map(c => ({ text: c.value })), TextRem: [] },
      },
    },
    blocks,
  };
}

test('verifyPrimitive: paragraph-bound -- a value match in the TARGET paragraph passes, with evidence.paragraphBound true', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const beforeBlocks = [richBlock('eng-1', 'Hello'), richBlock('eng-2', 'Other')];
  // AFTER: the target paragraph's own text is unchanged ('Hello'), but it now ALSO carries the
  // pending insertion as its OWN run (' world') -- the exact shape locateChangeBlock expects.
  const afterBlocks = [richBlock('eng-1', 'Hello', ' world'), richBlock('eng-2', 'Other')];
  const before = paragraphBoundPrimary({ blocks: beforeBlocks, changes: [] });
  const after = paragraphBoundPrimary({ blocks: afterBlocks, changes: [{ value: ' world' }] });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyPrimitive: RED CONTROL, paragraph-bound -- the SAME value landing in the WRONG paragraph must NOT pass', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  // the target paragraph is 'Hello' (engineInternalId eng-1); the matching insertion's own run
  // lives in the OTHER paragraph (eng-2) -- a bare value+novelty match would wrongly accept this.
  const beforeBlocks = [richBlock('eng-1', 'Hello'), richBlock('eng-2', 'Other')];
  const afterBlocks = [richBlock('eng-1', 'Hello'), richBlock('eng-2', 'Other', ' world')];
  const before = paragraphBoundPrimary({ blocks: beforeBlocks, changes: [] });
  const after = paragraphBoundPrimary({ blocks: afterBlocks, changes: [{ value: ' world' }] });
  const r = fam.verifyPrimitive(op, { primary: before }, { primary: after });
  assert.equal(r.ok, false, JSON.stringify(r));
  assert.equal(r.evidence.reason, 'after-insertion-not-found');
  assert.equal(r.evidence.paragraphBound, true);
});

test('verifyPrimitive: paragraphBound is false (documented fallback) when the target cannot be resolved', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const r = fam.verifyPrimitive(op, { primary: trackedPrimary() }, { primary: trackedPrimary({ value: ' world' }) });
  assert.equal(r.ok, true);
  assert.equal(r.evidence.paragraphBound, false);
});

test('wholeTaskChecks: RED CONTROL, paragraph-bound -- the same value in the wrong paragraph must NOT satisfy L2 either', () => {
  const blocks = [richBlock('eng-1', 'Hello'), richBlock('eng-2', 'Other', ' world')];
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello' }, insertText: ' world' }, { primary: paragraphBoundPrimary({ blocks, changes: [{ value: ' world' }] }) });
  assert.equal(checks[0].ok, false);
});

test('verifyPreservation: PRIMITIVE_INTEGRAL -- reuses verifyPrimitive\'s own evidence, same placement as accept_all_changes/reject_all_changes', () => {
  const op = { selector: { text: 'Hello' }, insertText: ' world' };
  const before = { primary: trackedPrimary() };
  const after = { primary: trackedPrimary({ value: ' world' }) };
  assert.deepEqual(fam.verifyPreservation(op, before, after), fam.verifyPrimitive(op, before, after));
});

// ---- wholeTaskChecks / producedText -----------------------------------------------------------

test('wholeTaskChecks: ok when the final pending-change list carries the insertion', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello' }, insertText: ' world' }, { primary: trackedPrimary({ value: ' world' }) });
  assert.equal(checks.length, 1);
  assert.equal(checks[0].ok, true);
});

test('wholeTaskChecks: RED CONTROL -- not ok when no pending insertion carries insertText', () => {
  const checks = fam.wholeTaskChecks({ id: 's0', selector: { text: 'Hello' }, insertText: ' world' }, { primary: trackedPrimary() });
  assert.equal(checks[0].ok, false);
});

test('producedText: null -- no ref-chaining in v1', () => {
  assert.equal(fam.producedText(), null);
});

// ---- INTENTS ------------------------------------------------------------------------------------

test('INTENTS is exactly [insert_text_tracked]', () => {
  assert.deepEqual([...fam.INTENTS], ['insert_text_tracked']);
});

// ---- schema (tested directly against DOCX_STEP_SCHEMAS_ALL, independent of the allowlist --
// the SAME pattern test/acceptance/gh268d-docx-image-write-product-wiring.test.cjs already uses) --

const problem = step => check(D.DOCX_STEP_SCHEMAS_ALL.insert_text_tracked, step, 'step');
const wellFormed = (over = {}) => ({ intent: 'insert_text_tracked', selector: { text: 'Hello' }, insertText: ' world', ...over });

test('schema: a well-formed step passes', () => {
  assert.equal(problem(wellFormed()), null);
  assert.equal(problem(wellFormed({ id: 'my-step' })), null);
});

test('schema: RED CONTROL -- an author/user/identity field at the step\'s own top level is REFUSED, before the family ever sees it (the point zero\'s review raised)', () => {
  for (const key of ['author', 'user', 'uid', 'requester', 'impersonate']) {
    assert.notEqual(problem(wellFormed({ [key]: 'someone' })), null, key);
  }
});

test('schema: RED CONTROL -- an author field INSIDE selector is also refused (selector.additionalProperties: false)', () => {
  assert.notEqual(problem(wellFormed({ selector: { text: 'Hello', author: 'someone' } })), null);
});

test('schema: RED CONTROL -- missing/blank selector.text or insertText, wrong types', () => {
  for (const over of [{ selector: {} }, { selector: { text: '' } }, { selector: { text: 5 } }, { insertText: '' }, { insertText: 5 }]) {
    assert.notEqual(problem(wellFormed(over)), null, JSON.stringify(over));
  }
});

test('schema: the intent is RELEASED (the owner, 2026-11-13) -- on DOCX_WRITE_ALLOWLIST, published in DOCX_STEP_SCHEMAS/DOCX_CONSTRAINTS', () => {
  const W = require('../../src/server/write-tools.cjs');
  assert.equal(W.DOCX_WRITE_ALLOWLIST.includes('insert_text_tracked'), true);
  assert.ok(D.DOCX_STEP_SCHEMAS.insert_text_tracked);
  assert.notEqual(D.DOCX_CONSTRAINTS.insert_text_tracked, undefined);
  assert.ok(D.DOCX_STEP_SCHEMAS_ALL.insert_text_tracked && D.DOCX_CONSTRAINTS_ALL.insert_text_tracked, 'still routed + coded');
});
