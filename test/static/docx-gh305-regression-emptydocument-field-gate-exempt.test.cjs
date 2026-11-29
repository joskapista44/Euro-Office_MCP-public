'use strict';

/**
 * GH #305 regression fix (internal tracker): a FRESH document_create docx's `rewrite_paragraph
 * {emptyDocument:true}` write refused CLASSIFICATION/field-state-unobservable on the installed
 * 1.2.0-baf7c227d28b -- LIVE, with the diagnostic receipt extension (ref, internal trackers own
 * first submission) naming the exact stage/reason.
 *
 * ROOT CAUSE, measured here through the REAL pipeline, no hand-built mock target (the SAME
 * discipline docx-gh422-v4-null-inline-reachable.test.cjs's own header already states):
 * docx-driver.cjs's per-paragraph property read skips every paragraph with no text (`if
 * (!text.trim()) continue`, line ~838) -- a brand-new document's ONE paragraph, carrying no text
 * at all, is therefore NEVER in the driver's own `paragraphs` property-read list. inventory.cjs's
 * `decideAttachMode` then sees `units.length (1) !== list.length (0)` -> falls back to
 * 'text-match' mode, whose `resolveFor()` finds zero hits for an empty-text node -> `node.inline`
 * stays `null` -- NOT because the field state is unobservable, but because there is NO live
 * paragraph evidence to match against AT ALL for a paragraph with nothing in it. `resolver.cjs`'s
 * `resolveEmptyDocument` resolves this SAME null-inline block to `ok:true` anyway (its own
 * precondition is exactly "the body is one paragraph with empty text" -- the resolver does not
 * read `inline`), landing an `ok:true` target with `inline === null` straight into
 * `classifyResolvedTarget`'s GH #422 field-shape gate, which (correctly, for every OTHER
 * selector) treats a null inline as unobserved and refuses FAIL_CLOSED.
 *
 * THE FIX is a NAMED, narrow exemption in that gate (text.cjs ~530): `emptyDocument`'s own
 * resolver precondition (ONE paragraph, EMPTY text) already structurally rules out every field
 * shape the gate guards against (pgNum/fldChar/instrText are all RUN-shaped; an empty paragraph
 * has zero runs) -- so for THIS selector, and ONLY this selector, a null inline is treated as
 * provably field-free rather than unobserved. Every other selector's null/UNREAD inline is
 * UNCHANGED (the REGRESSION GUARD test below, and docx-gh422-v4/v3's own existing suites).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { resolveStableTarget } = require('../../src/adapters/docx/resolver.cjs');
const text = require('../../src/adapters/docx/families/text.cjs');

const NO_PENDING_REVISIONS = { trackChanges: { trackModeOn: false, pendingRevisionCount: 0 } };

test('ROOT CAUSE, measured (not asserted): a fresh single-empty-paragraph document resolves inline:null through the REAL attach pipeline (docx-driver.cjs\'s own empty-text skip -> units/list length mismatch -> text-match mode finds zero hits)', () => {
  const inv = normalizeInventory({ html: '<p></p>', paragraphs: [], document: {} });
  assert.equal(inv.blocks.length, 1);
  assert.equal(inv.blocks[0].inline, null, 'this is the measured FACT the gate was tripping on, not a hand-built mock');
  const resolved = resolveStableTarget({ blocks: inv.blocks }, { emptyDocument: true });
  assert.equal(resolved.ok, true, 'resolveEmptyDocument\'s own precondition does not read inline at all');
  assert.equal(resolved.target.inline, null);
});

test('GREEN: classify() now APPLIES the emptyDocument write whose target carries inline:null, through the real pipeline end to end', () => {
  const inv = normalizeInventory({ html: '<p></p>', paragraphs: [], document: NO_PENDING_REVISIONS });
  const op = { intent: 'rewrite_paragraph', selector: { emptyDocument: true }, text: 'ZQ305 co-edit after create' };
  const result = text.classify(inv, op);
  assert.equal(result.state, 'APPLY', JSON.stringify(result));
});

test('REGRESSION GUARD: a NON-emptyDocument selector whose resolved target also carries inline:null (a UNIQUE-text paragraph the driver\'s own property read does not list) is UNCHANGED -- still FAIL_CLOSED/field-state-unobservable (the exemption is NAMED to this ONE selector, not a general loosening)', () => {
  // A length mismatch between the html/blocks units and the driver's own `paragraphs` list (here:
  // one block the driver never reported) forces inventory.cjs's decideAttachMode into 'text-match'
  // mode; the targeted paragraph's text is UNIQUE in the document (so the EARLIER
  // countTextUnitOccurrences-based uniqueness gate does not fire first and mask this one) but has
  // no live-property match -> inline stays null, for a reason UNRELATED to emptyDocument.
  const inv = normalizeInventory({
    html: '<p>Target</p><p>other</p>',
    paragraphs: [{ text: 'other', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: [] }],
    document: NO_PENDING_REVISIONS,
  });
  const resolved = resolveStableTarget({ blocks: inv.blocks }, { text: 'Target' });
  assert.equal(resolved.ok, true);
  assert.equal(resolved.target.inline, null, 'the SAME null-inline precondition as the emptyDocument case above, reached a DIFFERENT way');
  const op = { intent: 'rewrite_paragraph', selector: { text: 'Target' }, text: 'New' };
  const result = text.classify(inv, op);
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'field-state-unobservable', 'UNCHANGED for every selector other than emptyDocument');
});

test('BOUNDARY, stated rather than guessed: a field-shaped target can never reach the exemption through the real pipeline -- resolveEmptyDocument\'s OWN precondition (empty text) already excludes it, since a field with a cached result has non-empty text', () => {
  // A field-shaped paragraph is NOT empty (pgNum/fldChar have a visible cached result) --
  // resolveEmptyDocument refuses it by its own, pre-existing EMPTY_DOCUMENT_NOT_EMPTY ambiguity,
  // never reaching classifyResolvedTarget's field-gate with emptyDocument:true at all. This test
  // exists to name that boundary, not to exercise new behavior: the exemption this fix adds is
  // narrower than "any emptyDocument op" -- it is only ever live on a target the resolver has
  // ALREADY proven has zero runs.
  const inv = normalizeInventory({ html: '<p>3</p>', paragraphs: [{ text: '3', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: ['pgNum'] }], document: NO_PENDING_REVISIONS });
  const resolved = resolveStableTarget({ blocks: inv.blocks }, { emptyDocument: true });
  assert.equal(resolved.ok, false);
  assert.equal(resolved.ambiguity, 'EMPTY_DOCUMENT_NOT_EMPTY');
});
