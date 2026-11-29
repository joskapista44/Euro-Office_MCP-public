'use strict';

/**
 * GH #420 U2 round 12 (URGENT -- a LIVE production finding, reproduced on today's deployed
 * binary df4b3b850c3e): `rewrite_paragraph`'s commandBody silently DELETES an inline content
 * control that lives in the target paragraph -- a second,
 * post-normalization rewrite reports APPLIED / L1 PASS / L3 PASS while the stored file shows the
 * control itself gone, its text landing as a plain default-formatted run. families/text.cjs's
 * `classifyResolvedTarget` now refuses this BEFORE any dispatch, with a NAMED reason
 * (`rewrite-target-holds-content-control-unsupported`), the SAME class of defect and the SAME
 * remedy as the pre-existing hyperlink-loss refusal immediately above it in that function.
 *
 * Offline only, PURE unit-level: `classify()` called directly against `normalizeInventory()`'s
 * own output (the SAME normalizer the full adapter uses), never through the full executor/
 * session stack -- the fake driver (test/fakes/fake-docx-driver.cjs) does not model
 * `contentControls` in its `readLive()` output, and widening that SHARED fixture used by dozens
 * of other tests is out of scope for this urgent, narrowly-targeted fix.
 *
 * GH #420 U2 round 15 (the round 15 design decision): the refusal below is NARROWED to let
 * ONE shape through to dispatch (a single, unlocked, plain rich-text inline control spanning the
 * whole paragraph) -- round 12's own fixture WAS exactly that shape, so the first test below now
 * uses a checkbox instead, to keep proving "a typed/unsupported control still refuses" rather
 * than silently testing the now-APPLY case under a FAIL_CLOSED assertion. The full round-15
 * matrix (lock variants, multi-control, every typed control, the block-level gap, verifyPrimitive/
 * verifyPreservation) is in `gh420-rewrite-content-control-preserve.test.cjs`, not duplicated here.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { htmlOf } = require('../fakes/fake-docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { plan, classify } = require('../../src/adapters/docx/families/text.cjs');

const CONTROL_PARA_TEXT = 'GH420R12 a control-only paragraph';
const PLAIN_PARA_TEXT = 'GH420R12 a plain paragraph with no control';

// GH #422 S1: a real driver read reports `inline: []` ("checked, none found") for an ordinary
// paragraph with no field-shaped element -- never the unobserved `null` this file's own
// paragraph fixtures would otherwise default to (inventory.cjs's attachTo() treats an absent
// `.inline` key the SAME as a genuinely unread one). This suite predates GH #422 and never
// scripts `.inline` itself, so the default is filled in here, matching every OTHER fixture's own
// convention (fake-docx-driver.cjs's richOf(): `inline: p.inline === undefined ? [] : p.inline`).
function primaryWith(paragraphs, contentControls) {
  const withInline = paragraphs.map(p => (p.inline === undefined ? { ...p, inline: [] } : p));
  return normalizeInventory({ html: htmlOf(withInline), paragraphs: withInline, document: { contentControls } });
}

function classifyRewrite(primary, selector, text) {
  const planned = plan({ selector, text }, 0);
  assert.equal(planned.ok, true, 'plan() must accept this step');
  return classify(primary, planned.operation);
}

test('rewrite_paragraph: target paragraph holds a content control (a typed one, out of round 15\'s narrowed scope) -> FAIL_CLOSED, named reason, no dispatch attempted', () => {
  const paragraphs = [{ text: CONTROL_PARA_TEXT }];
  const primary = primaryWith(paragraphs, [
    // round 12's original fixture here was a PLAIN, unlocked rich-text control -- round 15
    // deliberately lets that exact shape through to dispatch now (see the header comment above
    // and gh420-rewrite-content-control-preserve.test.cjs). A checkbox keeps this test's own
    // purpose (SOME control shape still refuses) true without silently asserting a stale result.
    { tag: 'GH420R12_TAG', alias: 'GH420R12_ALIAS', lock: null, classType: 'inlineLvlSdt', type: 'checkbox', checkboxChecked: true, paragraph: CONTROL_PARA_TEXT, blockPosition: 0 },
  ]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('rewrite_paragraph: a DIFFERENT paragraph holds the control, this target does not -> unaffected (APPLY)', () => {
  const paragraphs = [{ text: PLAIN_PARA_TEXT }];
  const primary = primaryWith(paragraphs, [
    // a control exists in the document, but its OWN paragraph text is not this target's --
    // proves the check is scoped to THIS paragraph, not "any control anywhere".
    { tag: 'OTHER_TAG', alias: 'OTHER_ALIAS', lock: null, classType: 'inlineLvlSdt', type: 'richText', paragraph: 'a completely different paragraph elsewhere', blockPosition: 7 },
  ]);
  const result = classifyRewrite(primary, { text: PLAIN_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY');
});

test('rewrite_paragraph: no content controls in the document at all -> unaffected (APPLY)', () => {
  const paragraphs = [{ text: PLAIN_PARA_TEXT }];
  const primary = primaryWith(paragraphs, []);
  const result = classifyRewrite(primary, { text: PLAIN_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY');
});

test('rewrite_paragraph: contentControls UNOBSERVABLE (not an array) -> NOT refused by this check -- a stated, open gap, not silently assumed safe', () => {
  // mirrors the hyperlink refusal's own scope immediately above it in classifyResolvedTarget:
  // that check also only fires on a PROVEN, non-empty target.hyperlinks, never on an unreadable
  // one. This test pins the CURRENT behaviour so a future change to widen it is visible, not
  // accidental.
  const paragraphs = [{ text: PLAIN_PARA_TEXT }];
  const primary = primaryWith(paragraphs, 'UNOBSERVABLE:no-GetAllContentControls');
  const result = classifyRewrite(primary, { text: PLAIN_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY');
});
