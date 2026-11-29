'use strict';

/**
 * GH #420 U2 round 15/16 (the round 15/16 design decisions): the content-control guard round 12
 * added (`rewrite-target-holds-content-control-unsupported`, FAIL_CLOSED for ANY control in the
 * target paragraph) is NARROWED here. Round 15 let through ONE shape -- a paragraph whose SOLE
 * content is exactly one plain rich-text inline control, not content-locked. Round 16 widens
 * this to: the target is ONE SPECIFIC control's own text (identified by the new `row.text` field,
 * matched against `op.selector.text`), regardless of what else -- other plain text, other
 * controls -- shares the paragraph; or the target does not match ANY control's own text at all,
 * a plausible PLAIN-text candidate the generic rewrite dance (untouched) may handle. Only the
 * target being SOME control's own text in an unsupported shape (two+ controls share the exact
 * text, a typed control, a content-locked one, or an UNREADABLE `row.text` that cannot rule
 * itself out) stays refused.
 *
 * Offline only, PURE unit-level, the SAME two layers round 12's own test file already splits:
 *   classify()               -- the SNAPSHOT-side pre-dispatch narrowing (preservableControlRowFor,
 *                                controlsInParagraphClaim)
 *   verifyPrimitive/Preservation -- the post-dispatch L1/L3 proof, keyed by the control's TAG and
 *                                OWN text (never the paragraph's, round 16)
 * The THIRD layer -- the live command body's own authoritative, exact-shape check (which
 * control, if any, really matches live; how many non-empty runs it carries) and the
 * ClearContent+AddText primitive with rollback -- requires the real engine and is NOT testable
 * here; that is exactly what this card's live test probes (test/live/docx-gh420-content-control-
 * read-firstwrite.live.cjs) are for. Never silently assumed to work because the offline half does.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { htmlOf } = require('../fakes/fake-docx-driver.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { plan, classify, resolve, lower, verifyPrimitive, verifyPreservation, wholeTaskChecks } = require('../../src/adapters/docx/families/text.cjs');

const CONTROL_PARA_TEXT = 'GH420R15 a plain rich-text control-only paragraph';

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

// round 16: `text` defaults to the SAME value as `paragraph` -- the round-15 shape, where the
// control IS the whole paragraph. Tests that need the two to differ (round 16's own multi-field/
// mixed-content cases) override both explicitly, never rely on one implying the other.
const richTextRow = (overrides = {}) => Object.freeze({
  tag: 'GH420R15_TAG', alias: 'GH420R15_ALIAS', lock: null, classType: 'inlineLvlSdt', type: 'richText',
  text: CONTROL_PARA_TEXT, paragraph: CONTROL_PARA_TEXT, blockPosition: 0, ...overrides,
});

// ---- classify(): the snapshot-side narrowing ---------------------------------------------------

test('classify: a single, unlocked, plain rich-text inline control spanning the whole paragraph -> APPLY (the guard narrows, not widens away)', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow()]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY');
});

test('classify: lock is sdtLocked (structural delete-protection only, content stays editable) -> still APPLY', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ lock: 'sdtLocked' })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY');
});

test('classify: lock is unlocked (string) -> still APPLY', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ lock: 'unlocked' })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY');
});

test('classify: lock is sdtContentLocked -> stays FAIL_CLOSED, same named reason as round 12', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ lock: 'sdtContentLocked' })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('classify: lock is contentLocked (content-edit forbidden, delete allowed) -> stays FAIL_CLOSED', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ lock: 'contentLocked' })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('classify: TWO controls match the same paragraph AND the same own text -> stays FAIL_CLOSED (ambiguous, out of scope)', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [
    richTextRow({ tag: 'A' }),
    richTextRow({ tag: 'B' }),
  ]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('classify: the matching control is a checkbox -> stays FAIL_CLOSED (typed control, out of scope)', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ type: 'checkbox', checkboxChecked: true })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('classify: the matching control is a dropdown -> stays FAIL_CLOSED', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ type: 'dropdown' })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('classify: the matching control is a date picker -> stays FAIL_CLOSED', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow({ type: 'date', dateIso: '2026-01-01T00:00:00.000Z' })]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

test('classify: a block-level control (paragraph unreadable for it, pre-existing gap) -> unaffected, pins round-12\'s own stated open gap', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [
    Object.freeze({ tag: 'BLOCK_TAG', alias: null, lock: null, classType: 'blockLvlSdt', type: 'block', text: null, paragraph: null, blockPosition: 0 }),
  ]);
  const result = classifyRewrite(primary, { text: CONTROL_PARA_TEXT }, 'NEW TEXT');
  assert.equal(result.state, 'APPLY'); // unchanged from round 12 -- the row never matches by `paragraph`
});

// ---- round 16: multi-field-in-one-paragraph + plain-text-beside-a-field -----------------------

const MIXED_PARA_TEXT = 'GH420R16 prefix GH420R16 field-one text GH420R16 suffix';
const FIELD_ONE_TEXT = 'GH420R16 field-one text';

test('classify (round 16): the target is ONE specific control\'s own text, sharing its paragraph with other plain text -> APPLY', () => {
  const primary = primaryWith([{ text: MIXED_PARA_TEXT }], [
    richTextRow({ text: FIELD_ONE_TEXT, paragraph: MIXED_PARA_TEXT }),
  ]);
  const result = classifyRewrite(primary, { text: FIELD_ONE_TEXT, contains: true }, 'NEW FIELD TEXT');
  assert.equal(result.state, 'APPLY');
});

const FIELD_TWO_TEXT = 'GH420R16 field-two text';
test('classify (round 16): TWO DIFFERENT fields share one paragraph -- targeting ONE by its own distinct text -> APPLY, the other untouched by classify', () => {
  const twoFieldParaText = `${FIELD_ONE_TEXT} and ${FIELD_TWO_TEXT}`;
  const primary = primaryWith([{ text: twoFieldParaText }], [
    richTextRow({ tag: 'FIELD_ONE', text: FIELD_ONE_TEXT, paragraph: twoFieldParaText }),
    richTextRow({ tag: 'FIELD_TWO', text: FIELD_TWO_TEXT, paragraph: twoFieldParaText }),
  ]);
  const result = classifyRewrite(primary, { text: FIELD_TWO_TEXT, contains: true }, 'NEW FIELD TWO TEXT');
  assert.equal(result.state, 'APPLY');
});

test('classify (round 16): the target text matches NO control\'s own text in the paragraph -> APPLY (plausible plain-text candidate, the generic dance decides live)', () => {
  const plainBeside = 'GH420R16 plain text beside a field';
  const primary = primaryWith([{ text: `${plainBeside} ${FIELD_ONE_TEXT}` }], [
    richTextRow({ text: FIELD_ONE_TEXT, paragraph: `${plainBeside} ${FIELD_ONE_TEXT}` }),
  ]);
  const result = classifyRewrite(primary, { text: plainBeside, contains: true }, 'NEW PLAIN TEXT');
  assert.equal(result.state, 'APPLY');
});

test('RED CONTROL classify (round 16): a control\'s OWN text is UNREADABLE -- fail-SAFE, stays FAIL_CLOSED rather than treating the paragraph\'s other text as a safe plain-text candidate', () => {
  const primary = primaryWith([{ text: MIXED_PARA_TEXT }], [
    richTextRow({ text: 'UNOBSERVABLE:some-read-failure', paragraph: MIXED_PARA_TEXT }),
  ]);
  // targets plain text elsewhere in the SAME paragraph -- this control's own text could not be
  // read, so the snapshot cannot rule out that it IS the real target; must stay conservative.
  const result = classifyRewrite(primary, { text: 'GH420R16 prefix', contains: true }, 'NEW TEXT');
  assert.equal(result.state, 'FAIL_CLOSED');
  assert.equal(result.evidence.reason, 'rewrite-target-holds-content-control-unsupported');
});

// ---- verifyPrimitive (L1): keyed by the control's TAG and OWN text, never the paragraph's ------

const beforePrimary = (extraRows = []) => ({
  primary: {
    blocks: [{ kind: 'paragraph', text: CONTROL_PARA_TEXT, props: Object.freeze({}) }],
    document: { contentControls: [richTextRow(), ...extraRows] },
  },
});

test('verifyPrimitive (L1): the control (same tag) survives with the new text -> ok', () => {
  const before = beforePrimary();
  const after = { primary: { document: { contentControls: [richTextRow({ text: 'NEW TEXT', paragraph: 'NEW TEXT' })] } } };
  const r = verifyPrimitive({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, true);
  assert.equal(r.evidence.tag, 'GH420R15_TAG');
});

test('verifyPrimitive (L1, round 16): the control survives with the new text even though the paragraph ALSO carries other, unrelated text', () => {
  const before = {
    primary: {
      blocks: [{ kind: 'paragraph', text: MIXED_PARA_TEXT, props: Object.freeze({}) }],
      document: { contentControls: [richTextRow({ text: FIELD_ONE_TEXT, paragraph: MIXED_PARA_TEXT })] },
    },
  };
  const afterParaText = 'GH420R16 prefix GH420R16 NEW FIELD TEXT GH420R16 suffix';
  const after = { primary: { document: { contentControls: [richTextRow({ text: 'GH420R16 NEW FIELD TEXT', paragraph: afterParaText })] } } };
  // `contains: true` is required for resolveStableTarget to locate the BEFORE block at all --
  // FIELD_ONE_TEXT is only a SUBSTRING of the paragraph's own full text, the SAME selector shape
  // this card's own classify() tests above already use for a mixed paragraph.
  const r = verifyPrimitive({ selector: { text: FIELD_ONE_TEXT, contains: true }, text: 'GH420R16 NEW FIELD TEXT' }, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

test('RED CONTROL verifyPrimitive (L1): the control itself is GONE after the write -> ok:false, never a blind pass', () => {
  const before = beforePrimary();
  const after = { primary: { document: { contentControls: [] } } };
  const r = verifyPrimitive({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, false);
});

test('RED CONTROL verifyPrimitive (L1): the control survives but with the WRONG text -> ok:false', () => {
  const before = beforePrimary();
  const after = { primary: { document: { contentControls: [richTextRow({ text: 'SOMETHING ELSE ENTIRELY', paragraph: 'SOMETHING ELSE ENTIRELY' })] } } };
  const r = verifyPrimitive({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, false);
});

// RED CONTROL (review, pre-LIVE, internal tracker comment #ref): the control's OWN text surviving
// is not enough for `unchanged` -- the host paragraph can carry OTHER, plain text around the
// control that a failed write corrupted, while the control itself (keyed by tag/text) stays
// exactly as it was. `unchanged` must also compare the host paragraph's full text (`row.paragraph`)
// before vs after, or a real mutation outside the control reads as "nothing moved".
test('RED CONTROL verifyPrimitive (L1), review #ref: the control itself is unchanged, but the host paragraph is NOT -- unchanged:false, never true from the control\'s own text alone', () => {
  const before = {
    primary: {
      blocks: [{ kind: 'paragraph', text: MIXED_PARA_TEXT, props: Object.freeze({}) }],
      document: { contentControls: [richTextRow({ text: FIELD_ONE_TEXT, paragraph: MIXED_PARA_TEXT })] },
    },
  };
  // the control's OWN text (FIELD_ONE_TEXT) survives exactly as before -- but the plain text
  // AROUND it in the same host paragraph was corrupted by a failed write that never touched the
  // control at all.
  const corruptedParaText = 'GH420R16 CORRUPTED GH420R16 field-one text GH420R16 suffix';
  const after = { primary: { document: { contentControls: [richTextRow({ text: FIELD_ONE_TEXT, paragraph: corruptedParaText })] } } };
  const r = verifyPrimitive({ selector: { text: FIELD_ONE_TEXT, contains: true }, text: 'NEW FIELD TEXT' }, before, after);
  assert.equal(r.evidence.unchanged, false, JSON.stringify(r.evidence));
});

// ---- verifyPreservation (L3): other controls (by OWN text) + neighbours + this control's lock --

test('verifyPreservation (L3): one other control, both neighbouring paragraphs, lock -- all kept -> ok', () => {
  const before = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour', props: Object.freeze({}) },
        { kind: 'paragraph', text: CONTROL_PARA_TEXT, props: Object.freeze({}) },
        { kind: 'paragraph', text: 'AFTER neighbour', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow(), richTextRow({ tag: 'OTHER_TAG', text: 'other field text', paragraph: 'a different paragraph' })] },
    },
  };
  const after = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour', props: Object.freeze({}) },
        { kind: 'paragraph', text: 'NEW TEXT', props: Object.freeze({}) },
        { kind: 'paragraph', text: 'AFTER neighbour', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow({ text: 'NEW TEXT', paragraph: 'NEW TEXT' }), richTextRow({ tag: 'OTHER_TAG', text: 'other field text', paragraph: 'a different paragraph' })] },
    },
  };
  const r = verifyPreservation({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, true);
  assert.equal(r.evidence.othersKept, true);
  assert.equal(r.evidence.lockKept, true);
  assert.equal(r.evidence.neighboursKept, true);
});

test('verifyPreservation (L3, round 16): a SIBLING field in the SAME paragraph is kept -- judged by its OWN text, not the (now-changed) shared paragraph text', () => {
  const twoFieldParaText = `${FIELD_ONE_TEXT} and ${FIELD_TWO_TEXT}`;
  const before = {
    primary: {
      blocks: [{ kind: 'paragraph', text: twoFieldParaText, props: Object.freeze({}) }],
      document: { contentControls: [
        richTextRow({ tag: 'FIELD_ONE', text: FIELD_ONE_TEXT, paragraph: twoFieldParaText }),
        richTextRow({ tag: 'FIELD_TWO', text: FIELD_TWO_TEXT, paragraph: twoFieldParaText }),
      ] },
    },
  };
  const afterParaText = `${FIELD_ONE_TEXT} and GH420R16 NEW field-two text`;
  const after = {
    primary: {
      blocks: [{ kind: 'paragraph', text: afterParaText, props: Object.freeze({}) }],
      document: { contentControls: [
        // FIELD_ONE's own text is UNCHANGED, even though its `.paragraph` (the shared text) DID change
        richTextRow({ tag: 'FIELD_ONE', text: FIELD_ONE_TEXT, paragraph: afterParaText }),
        richTextRow({ tag: 'FIELD_TWO', text: 'GH420R16 NEW field-two text', paragraph: afterParaText }),
      ] },
    },
  };
  // `contains: true` -- FIELD_TWO_TEXT is only a SUBSTRING of the shared paragraph's full text.
  const r = verifyPreservation({ selector: { text: FIELD_TWO_TEXT, contains: true }, text: 'GH420R16 NEW field-two text' }, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.othersKept, true, 'FIELD_ONE kept, by its OWN unchanged text -- a naive .paragraph comparison would have failed this');
});

test('RED CONTROL verifyPreservation (L3): a DIFFERENT control\'s own lock changed -> ok:false (othersKept fails)', () => {
  const before = {
    primary: {
      blocks: [{ kind: 'paragraph', text: CONTROL_PARA_TEXT, props: Object.freeze({}) }],
      document: { contentControls: [richTextRow(), richTextRow({ tag: 'OTHER_TAG', text: 'elsewhere', paragraph: 'elsewhere', lock: null })] },
    },
  };
  const after = {
    primary: {
      blocks: [{ kind: 'paragraph', text: 'NEW TEXT', props: Object.freeze({}) }],
      document: { contentControls: [richTextRow({ text: 'NEW TEXT', paragraph: 'NEW TEXT' }), richTextRow({ tag: 'OTHER_TAG', text: 'elsewhere', paragraph: 'elsewhere', lock: 'sdtLocked' })] },
    },
  };
  const r = verifyPreservation({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.othersKept, false);
});

test('RED CONTROL verifyPreservation (L3): a neighbouring paragraph\'s text changed too -> ok:false (neighboursKept fails)', () => {
  const before = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour', props: Object.freeze({}) },
        { kind: 'paragraph', text: CONTROL_PARA_TEXT, props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow()] },
    },
  };
  const after = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour, ALSO CHANGED', props: Object.freeze({}) },
        { kind: 'paragraph', text: 'NEW TEXT', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow({ text: 'NEW TEXT', paragraph: 'NEW TEXT' })] },
    },
  };
  const r = verifyPreservation({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.neighboursKept, false);
});

test('RED CONTROL verifyPreservation (L3): THIS control\'s own lock changed across the rewrite -> ok:false (lockKept fails)', () => {
  const before = {
    primary: {
      blocks: [{ kind: 'paragraph', text: CONTROL_PARA_TEXT, props: Object.freeze({}) }],
      document: { contentControls: [richTextRow({ lock: null })] },
    },
  };
  const after = {
    primary: {
      blocks: [{ kind: 'paragraph', text: 'NEW TEXT', props: Object.freeze({}) }],
      document: { contentControls: [richTextRow({ text: 'NEW TEXT', paragraph: 'NEW TEXT', lock: 'sdtLocked' })] },
    },
  };
  const r = verifyPreservation({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.lockKept, false);
});

// ---- GH #420 U2 round 19: case (a) -- a PLAIN span inside a paragraph that ALSO holds one or ----
// ---- more UNTOUCHED controls (classify() already lets this through; lower()/verifyPrimitive/ ----
// ---- verifyPreservation did not have the matching pieces before this round). -------------------

test('lower(): a `contains: true` selector carries the LITERAL substring into the live command, never the resolved block\'s own (whole-paragraph) text', () => {
  const primary = primaryWith([{ text: MIXED_PARA_TEXT }], [
    richTextRow({ text: FIELD_ONE_TEXT, paragraph: MIXED_PARA_TEXT }),
  ]);
  const planned = plan({ selector: { text: 'GH420R16 prefix', contains: true }, text: 'NEW PREFIX' }, 0);
  assert.equal(planned.ok, true);
  const op = planned.operation;
  const r = resolve(primary, op.selector);
  assert.equal(r.ok, true);
  assert.equal(r.target.text, MIXED_PARA_TEXT, 'the RESOLVED block is still the whole paragraph -- resolver.cjs never returns a sub-range');
  const lowered = lower(op, r.target);
  assert.equal(lowered.meta.oldText, 'GH420R16 prefix', 'the LIVE command gets the literal substring, not the whole paragraph text');
  assert.equal(lowered.meta.newText, 'NEW PREFIX');
});

test('lower(): an ordinary (non-`contains`) selector is UNCHANGED -- oldText is still the resolved block\'s own text', () => {
  const primary = primaryWith([{ text: CONTROL_PARA_TEXT }], [richTextRow()]);
  const planned = plan({ selector: { text: CONTROL_PARA_TEXT }, text: 'NEW TEXT' }, 0);
  const op = planned.operation;
  const r = resolve(primary, op.selector);
  const lowered = lower(op, r.target);
  assert.equal(lowered.meta.oldText, CONTROL_PARA_TEXT);
});

const PLAIN_SPAN_PREFIX = 'GH420R19 plain prefix ';
const PLAIN_SPAN_CONTROL_TEXT = 'GH420R19 control text';
const plainSpanParaBefore = `${PLAIN_SPAN_PREFIX}${PLAIN_SPAN_CONTROL_TEXT}`;
const plainSpanNewPrefix = 'GH420R19 NEW plain prefix ';
const plainSpanParaAfter = `${plainSpanNewPrefix}${PLAIN_SPAN_CONTROL_TEXT}`;

function plainSpanBefore(overrides = {}) {
  return {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour', props: Object.freeze({}) },
        { kind: 'paragraph', text: plainSpanParaBefore, props: Object.freeze({}) },
        { kind: 'paragraph', text: 'AFTER neighbour', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaBefore, ...overrides })] },
    },
  };
}
const plainSpanOp = { selector: { text: PLAIN_SPAN_PREFIX, contains: true }, text: plainSpanNewPrefix };

test('verifyPrimitive (L1, round 19): a plain span rewritten, the sibling control untouched -> ok, keyed by the control\'s OWN (unchanged) paragraph field', () => {
  const before = plainSpanBefore();
  const after = {
    primary: {
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaAfter })] },
    },
  };
  const r = verifyPrimitive(plainSpanOp, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.deepEqual(r.evidence.plainSpanTags, ['GH420R15_TAG']);
});

test('RED CONTROL verifyPrimitive (L1, round 19): the OLD span is still present in the control\'s own paragraph -> ok:false (the write never actually landed)', () => {
  const before = plainSpanBefore();
  const after = { primary: { document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaBefore })] } } };
  const r = verifyPrimitive(plainSpanOp, before, after);
  assert.equal(r.ok, false);
});

test('RED CONTROL verifyPrimitive (L1, round 19): the NEW span never actually appears -> ok:false, never a blind pass on a dispatch that reported success', () => {
  const before = plainSpanBefore();
  const after = { primary: { document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: `SOMETHING ELSE ${PLAIN_SPAN_CONTROL_TEXT}` })] } } };
  const r = verifyPrimitive(plainSpanOp, before, after);
  assert.equal(r.ok, false);
});

test('RED CONTROL verifyPrimitive (L1, round 19): the anchor control itself is GONE -> ok:false, never assumed present', () => {
  const before = plainSpanBefore();
  const after = { primary: { document: { contentControls: [] } } };
  const r = verifyPrimitive(plainSpanOp, before, after);
  assert.equal(r.ok, false);
});

// GH #420 U2 round 20 (a live review finding): an `includes()`-based L1 check
// false-UNKNOWNs whenever the NEW span happens to CONTAIN the old one as a substring -- 'ab' ->
// 'abc' still "includes('ab')" afterwards, even though the write is genuinely correct. GREEN here
// proves the fix (exact-replacement equality) accepts this shape.
const CONTAINMENT_PREFIX = 'ab';
const containmentParaBefore = `${CONTAINMENT_PREFIX}${PLAIN_SPAN_CONTROL_TEXT}`;
const containmentNewPrefix = 'abc';
const containmentParaAfter = `${containmentNewPrefix}${PLAIN_SPAN_CONTROL_TEXT}`;
const containmentOp = { selector: { text: CONTAINMENT_PREFIX, contains: true }, text: containmentNewPrefix };

test('verifyPrimitive (L1, round 20): the new span CONTAINS the old one as a substring (\'ab\' -> \'abc\') -> still ok, never a false UNKNOWN', () => {
  const before = { primary: { blocks: [{ kind: 'paragraph', text: containmentParaBefore, props: Object.freeze({}) }], document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: containmentParaBefore })] } } };
  const after = { primary: { document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: containmentParaAfter })] } } };
  const r = verifyPrimitive(containmentOp, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
});

// GH #420 U2 round 20 (a live review finding): an `includes()`-based check only
// looks at the two spans' own presence/absence -- it is BLIND to OTHER plain text in the SAME
// paragraph being disturbed by the same write. RED here proves the exact-replacement check
// catches it: the new span landed, the old one is gone, but text OUTSIDE either span also moved.
test('RED CONTROL verifyPrimitive (L1, round 20): the new AND old spans both check out, but OTHER plain text in the same paragraph was also disturbed -> ok:false', () => {
  const before = plainSpanBefore();
  const corruptedAfter = `${plainSpanNewPrefix}${PLAIN_SPAN_CONTROL_TEXT} AND SOMETHING ELSE GOT APPENDED`;
  const after = { primary: { document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: corruptedAfter })] } } };
  const r = verifyPrimitive(plainSpanOp, before, after);
  assert.equal(r.ok, false, JSON.stringify(r.evidence));
});

test('verifyPreservation (L3, round 19): the sibling control (tag/lock/text) and both neighbours kept -> ok', () => {
  const before = plainSpanBefore();
  const after = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour', props: Object.freeze({}) },
        { kind: 'paragraph', text: plainSpanParaAfter, props: Object.freeze({}) },
        { kind: 'paragraph', text: 'AFTER neighbour', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaAfter })] },
    },
  };
  const r = verifyPreservation(plainSpanOp, before, after);
  assert.equal(r.ok, true, JSON.stringify(r.evidence));
  assert.equal(r.evidence.othersKept, true);
  assert.equal(r.evidence.neighboursKept, true);
});

test('RED CONTROL verifyPreservation (L3, round 19): the sibling control\'s own lock changed -> ok:false (othersKept fails)', () => {
  const before = plainSpanBefore();
  const after = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour', props: Object.freeze({}) },
        { kind: 'paragraph', text: plainSpanParaAfter, props: Object.freeze({}) },
        { kind: 'paragraph', text: 'AFTER neighbour', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaAfter, lock: 'sdtLocked' })] },
    },
  };
  const r = verifyPreservation(plainSpanOp, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.othersKept, false);
});

test('RED CONTROL verifyPreservation (L3, round 19): a NEIGHBOURING paragraph also changed -> ok:false (neighboursKept fails)', () => {
  const before = plainSpanBefore();
  const after = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour, ALSO CHANGED', props: Object.freeze({}) },
        { kind: 'paragraph', text: plainSpanParaAfter, props: Object.freeze({}) },
        { kind: 'paragraph', text: 'AFTER neighbour', props: Object.freeze({}) },
      ],
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaAfter })] },
    },
  };
  const r = verifyPreservation(plainSpanOp, before, after);
  assert.equal(r.ok, false);
  assert.equal(r.evidence.neighboursKept, false);
});

// ---- GH #420 U2 round 19: case (b) -- the SECOND of TWO controls sharing a paragraph, targeted ----
// ---- by its own text via `contains: true` (the whole-paragraph selector round 16 already tests ----
// ---- above never resolves live for this shape -- see docx-gh420-content-control-read-firstwrite ----
// ---- .live.cjs's rewriteContainsStep for the live half). ----------------------------------------

test('classify + verifyPrimitive/Preservation (round 19, case b): targeting the SECOND of two controls via `contains: true` -> APPLY, and the FIRST stays untouched end-to-end', () => {
  const twoFieldParaText = `${FIELD_ONE_TEXT} and ${FIELD_TWO_TEXT}`;
  const op = { selector: { text: FIELD_TWO_TEXT, contains: true }, text: 'NEW FIELD TWO TEXT' };
  const before = primaryWith([{ text: twoFieldParaText }], [
    richTextRow({ tag: 'FIELD_ONE', text: FIELD_ONE_TEXT, paragraph: twoFieldParaText }),
    richTextRow({ tag: 'FIELD_TWO', text: FIELD_TWO_TEXT, paragraph: twoFieldParaText }),
  ]);
  const planned = plan({ selector: op.selector, text: op.text }, 0);
  assert.equal(classify(before, planned.operation).state, 'APPLY');

  const afterParaText = `${FIELD_ONE_TEXT} and NEW FIELD TWO TEXT`;
  const beforeWrapped = { primary: before };
  const afterWrapped = {
    primary: {
      document: { contentControls: [
        richTextRow({ tag: 'FIELD_ONE', text: FIELD_ONE_TEXT, paragraph: afterParaText }),
        richTextRow({ tag: 'FIELD_TWO', text: 'NEW FIELD TWO TEXT', paragraph: afterParaText }),
      ] },
    },
  };
  const l1 = verifyPrimitive(planned.operation, beforeWrapped, afterWrapped);
  assert.equal(l1.ok, true, JSON.stringify(l1.evidence));
  assert.equal(l1.evidence.tag, 'FIELD_TWO');
  const l3 = verifyPreservation(planned.operation, beforeWrapped, afterWrapped);
  assert.equal(l3.ok, true, JSON.stringify(l3.evidence));
});

// ---- GH #420 r21 (a maintainer's own LIVE finding, #ref): wholeTaskChecks under `contains: true` ----
// L1/L3 PASS'd on prod for both case (a) (plain span) and case (b) (second field), yet the whole-
// task verdict FAILED: the generic "final text present once" check (countTextUnitOccurrences)
// requires a text UNIT's FULL text to equal `op.text`, but under `contains: true` `op.text` is
// only ever the span's/control's own new value, never the whole paragraph's -- always 0, even on
// a fully correct write.

test('wholeTaskChecks (r21, case a -- the exact LIVE finding reproduced): a plain span rewritten inside a paragraph shared with an untouched control -> both checks PASS', () => {
  const op = { id: 'r1', ...plainSpanOp };
  const finalObservation = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: 'BEFORE neighbour' },
        { kind: 'paragraph', text: plainSpanParaAfter },
        { kind: 'paragraph', text: 'AFTER neighbour' },
      ],
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaAfter })] },
    },
  };
  const checks = wholeTaskChecks(op, finalObservation);
  assert.ok(checks.every(c => c.ok === true), JSON.stringify(checks));
});

test('wholeTaskChecks (r21, case b -- the second of two controls sharing a paragraph): both checks PASS', () => {
  const afterParaText = `${FIELD_ONE_TEXT} and NEW FIELD TWO TEXT`;
  const op = { id: 'r1', selector: { text: FIELD_TWO_TEXT, contains: true }, text: 'NEW FIELD TWO TEXT' };
  const finalObservation = {
    primary: {
      blocks: [{ kind: 'paragraph', text: afterParaText }],
      document: { contentControls: [
        richTextRow({ tag: 'FIELD_ONE', text: FIELD_ONE_TEXT, paragraph: afterParaText }),
        richTextRow({ tag: 'FIELD_TWO', text: 'NEW FIELD TWO TEXT', paragraph: afterParaText }),
      ] },
    },
  };
  const checks = wholeTaskChecks(op, finalObservation);
  assert.ok(checks.every(c => c.ok === true), JSON.stringify(checks));
});

test('wholeTaskChecks (r21, containment GREEN): new span legitimately CONTAINS the old span (\'ab\' -> \'abc\') -> the old span\'s continued presence is the new text, not a leftover', () => {
  const op = { id: 'r1', selector: { text: 'ab', contains: true }, text: 'abc' };
  const finalObservation = {
    primary: {
      blocks: [{ kind: 'paragraph', text: 'abc the-rest-of-the-shared-paragraph' }],
      document: { contentControls: [] },
    },
  };
  const checks = wholeTaskChecks(op, finalObservation);
  assert.ok(checks.every(c => c.ok === true), JSON.stringify(checks));
});

test('RED CONTROL wholeTaskChecks (r21): the `contains: true` write never actually landed -- the old span is still there, the new span is nowhere', () => {
  const op = { id: 'r1', ...plainSpanOp };
  const finalObservation = {
    primary: {
      blocks: [{ kind: 'paragraph', text: plainSpanParaBefore }],
      document: { contentControls: [richTextRow({ text: PLAIN_SPAN_CONTROL_TEXT, paragraph: plainSpanParaBefore })] },
    },
  };
  const checks = wholeTaskChecks(op, finalObservation);
  assert.equal(checks.every(c => c.ok === true), false, JSON.stringify(checks));
});

test('RED CONTROL wholeTaskChecks (r21): the new span landed in TWO blocks (ambiguous) -- "present once" must fail', () => {
  const op = { id: 'r1', ...plainSpanOp };
  const finalObservation = {
    primary: {
      blocks: [
        { kind: 'paragraph', text: plainSpanParaAfter },
        { kind: 'paragraph', text: plainSpanParaAfter },
      ],
      document: { contentControls: [] },
    },
  };
  const checks = wholeTaskChecks(op, finalObservation);
  assert.equal(checks.every(c => c.ok === true), false, JSON.stringify(checks));
});

test('wholeTaskChecks: a plain (non-`contains`) rewrite is UNCHANGED -- the generic whole-unit-text path still runs', () => {
  const op = { id: 'g1', selector: { text: 'OLD WHOLE PARAGRAPH' }, text: 'NEW WHOLE PARAGRAPH' };
  const finalObservation = { primary: { blocks: [{ kind: 'paragraph', text: 'NEW WHOLE PARAGRAPH' }], document: { contentControls: [] } } };
  const checks = wholeTaskChecks(op, finalObservation);
  assert.ok(checks.every(c => c.ok === true), JSON.stringify(checks));
  assert.ok(checks.some(c => c.name === 'g1: final text present once'));
});
