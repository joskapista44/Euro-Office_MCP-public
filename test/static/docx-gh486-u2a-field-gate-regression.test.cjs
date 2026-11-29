'use strict';

/**
 * GH #486 U2a REVIEW FIX: the field candidate pool must stay EMPTY on every runtime
 * except the one whose Bridge handler actually carries the field-removal branch (word /9) --
 * otherwise docx-driver.cjs's own hyperlinkFields read (which runs on EVERY runtime, unconditional
 * on a plain callCommand) would silently change the ALREADY-SHIPPED remove_link behaviour on /6,
 * /7 and /8 the moment a paragraph happens to carry a pre-existing HYPERLINK field: a
 * sole-link-plus-field paragraph that resolved the link cleanly before U2a would become
 * target-ambiguous after it, with zero capability or intent change on those runtimes.
 *
 * This file drives `classify()`/`resolve()` directly (hand-built `primary`, no fake driver/
 * session machinery -- the SAME minimal shape inventory.cjs's own resolveTextUnit()/textUnits()
 * read: `primary.blocks[].{kind,text,hyperlinks,hyperlinkFields,noteRefs}` + `primary.internalGate`),
 * the pure-unit boundary every family's classify() can be tested at without a driver.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { classify, resolve } = require('../../src/adapters/docx/families/hyperlink-remove.cjs');

const GATE_V9 = Object.freeze({ hyperlinkRemoveBridge: true, hyperlinkRemoveNoteSafeBridge: true, hyperlinkRemoveFieldBridge: true });
const GATE_V8 = Object.freeze({ hyperlinkRemoveBridge: true, hyperlinkRemoveNoteSafeBridge: false, hyperlinkRemoveFieldBridge: false });
// GH #486 U2a (pre-fix) shape: a caller/fixture that never threads hyperlinkRemoveFieldBridge at
// all (e.g. a gate object built before this key existed) -- must behave EXACTLY like GATE_V8, the
// safe default, never silently exercising the field path.
const GATE_UNDEFINED_FIELD_KEY = Object.freeze({ hyperlinkRemoveBridge: true, hyperlinkRemoveNoteSafeBridge: false });

function primaryOf(internalGate, block) {
  return { internalGate, blocks: [block] };
}

const op = (text, matchText) => ({ intent: 'remove_link', id: 's1', selector: { text }, ...(matchText !== undefined ? { matchText } : {}) });

/** One paragraph carrying BOTH an ordinary hyperlink AND a HYPERLINK field -- a reviewer's own
 * review-finding shape: a paragraph that pre-existed before U2a and happens to
 * carry a field nobody was removing. */
function linkPlusFieldBlock({ linkText, fieldText, paraText }) {
  return {
    kind: 'paragraph', text: paraText,
    hyperlinks: [{ text: linkText, url: 'https://example.invalid/link', tip: null, containsNoteRef: false }],
    hyperlinkFields: [{ text: fieldText, kind: 'simple', containsNoteRef: false }],
  };
}

test('REGRESSION: on word /8 (no field gate), a paragraph with 1 link + 1 DIFFERENT-text field resolves the link cleanly, matchText omitted -- byte-identical to pre-U2a behaviour', () => {
  const block = linkPlusFieldBlock({ linkText: 'the link', fieldText: 'the field', paraText: 'the link the field' });
  const primary = primaryOf(GATE_V8, block);
  const c = classify(primary, op('the link the field'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.kind, 'link');
  const r = resolve(primary, { text: 'the link the field' }, { operation: op('the link the field') });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.linkKind, 'link');
});

test('GREEN (field gate true, word /9): the SAME paragraph now refuses target-ambiguous, matchText omitted -- the field is counted as a second candidate', () => {
  const block = linkPlusFieldBlock({ linkText: 'the link', fieldText: 'the field', paraText: 'the link the field' });
  const primary = primaryOf(GATE_V9, block);
  const c = classify(primary, op('the link the field'));
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'remove_link-target-ambiguous');
  assert.equal(c.evidence.count, 2);
});

test('REGRESSION: on word /8, matchText that matches BOTH the link and the field text resolves to the link alone, never ambiguous', () => {
  const block = linkPlusFieldBlock({ linkText: 'same text', fieldText: 'same text', paraText: 'P1' });
  const primary = primaryOf(GATE_V8, block);
  const c = classify(primary, op('P1', 'same text'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.kind, 'link');
});

test('GREEN (field gate true, word /9): the SAME matchText now refuses target-ambiguous -- the field shares the same displayed text', () => {
  const block = linkPlusFieldBlock({ linkText: 'same text', fieldText: 'same text', paraText: 'P1' });
  const primary = primaryOf(GATE_V9, block);
  const c = classify(primary, op('P1', 'same text'));
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'remove_link-target-ambiguous');
});

test('REGRESSION: a matchText that names the FIELD alone resolves to target-not-found on /8 -- the field is invisible there, never silently matched as the link', () => {
  const block = linkPlusFieldBlock({ linkText: 'the link', fieldText: 'the field', paraText: 'the link the field' });
  const primary = primaryOf(GATE_V8, block);
  const c = classify(primary, op('the link the field', 'the field'));
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'remove_link-target-not-found');
});

test('GREEN (field gate true, word /9): the SAME matchText naming the field alone now resolves it as the (sole) target', () => {
  const block = linkPlusFieldBlock({ linkText: 'the link', fieldText: 'the field', paraText: 'the link the field' });
  const primary = primaryOf(GATE_V9, block);
  const c = classify(primary, op('the link the field', 'the field'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.kind, 'field-simple');
});

test('a gate object that never threads hyperlinkRemoveFieldBridge at all (the key is absent, not false) behaves EXACTLY like an explicit false -- the field pool stays empty, never the unmeasured side', () => {
  const block = linkPlusFieldBlock({ linkText: 'the link', fieldText: 'the field', paraText: 'the link the field' });
  const primary = primaryOf(GATE_UNDEFINED_FIELD_KEY, block);
  const c = classify(primary, op('the link the field'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.kind, 'link');
});

test('a paragraph with ONLY a field (no ordinary hyperlink at all) still refuses target-not-found on /8 -- the field-removal capability itself does not exist there', () => {
  const block = { kind: 'paragraph', text: 'P1', hyperlinks: [], hyperlinkFields: [{ text: 'P1', kind: 'simple', containsNoteRef: false }] };
  const primary = primaryOf(GATE_V8, block);
  const c = classify(primary, op('P1'));
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'remove_link-target-not-found');
});

test('the SAME field-only paragraph APPLIES on /9', () => {
  const block = { kind: 'paragraph', text: 'P1', hyperlinks: [], hyperlinkFields: [{ text: 'P1', kind: 'simple', containsNoteRef: false }] };
  const primary = primaryOf(GATE_V9, block);
  const c = classify(primary, op('P1'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.kind, 'field-simple');
});
