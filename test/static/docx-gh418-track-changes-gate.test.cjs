'use strict';

/**
 * GH #418 (P1) v1: the document-wide pre-dispatch refusal every EXACT_PARAGRAPH_LOOKUP-based
 * write family (`trackChangesRefusal`, src/adapters/docx/families/paragraph-lookup.cjs) and the
 * `document.trackChanges` normalization it reads (`trackChangesOf`, src/adapters/docx/
 * inventory.cjs). Offline only -- no DS session; `primary.document.trackChanges` is a plain
 * object this test builds by hand, exactly the shape inventory.cjs's own `trackChangesOf` would
 * produce from a real driver read.
 *
 * The three named refusal reasons, IN THE ORDER the live spec (card comment) requires:
 *   document-track-changes-on-unsupported   trackModeOn === true, checked FIRST
 *   document-has-pending-revisions          pendingRevisionCount > 0, checked SECOND
 *   revision-state-unobservable             anything else that is not a clean, confirmed read
 * A document with `trackChanges` never even requested (undefined) is NOT refused -- see
 * paragraph-lookup.cjs's own header comment for why (backward compatibility with every existing
 * classify() test fixture, none of which carries this brand-new field).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { trackChangesRefusal } = require('../../src/adapters/docx/families/paragraph-lookup.cjs');
const { trackChangesOf } = require('../../src/adapters/docx/inventory.cjs');

const CLEAN = { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } };
const primaryWith = tc => ({ document: tc === undefined ? {} : { trackChanges: tc } });

test('a document never asked about tracked changes (undefined) is not refused -- backward compatibility', () => {
  assert.equal(trackChangesRefusal({ document: {} }), null);
  assert.equal(trackChangesRefusal({ document: undefined }), null);
  assert.equal(trackChangesRefusal({ blocks: [] }), null, 'the document key absent entirely (no "document" property at all)');
  assert.equal(trackChangesRefusal(null), null);
  assert.equal(trackChangesRefusal(undefined), null);
});

// GH #418 v2 (a maintainer's review, point 1): `document === null` is NOT the same as `document` being
// absent/undefined -- null is docx-driver.cjs's own richOutcome() fallback for a GENUINELY
// FAILED property read, and must refuse, never pass through as "never asked".
test('document === null (a genuinely failed property read) refuses -- revision-state-unobservable, never a pass', () => {
  const r = trackChangesRefusal({ document: null });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'revision-state-unobservable');
});

test('a non-object, non-null document (malformed shape) also refuses, same reason', () => {
  for (const doc of [42, 'not-an-object', [], true]) {
    const r = trackChangesRefusal({ document: doc });
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(doc));
    assert.equal(r.evidence.reason, 'revision-state-unobservable', JSON.stringify(doc));
  }
});

test('POSITIVE CONTROL: a confirmed-clean document (track mode off, zero pending revisions) is not refused', () => {
  assert.equal(trackChangesRefusal(primaryWith(CLEAN)), null);
});

test('document-track-changes-on-unsupported: trackModeOn true refuses, checked BEFORE pendingRevisionCount', () => {
  const r = trackChangesRefusal(primaryWith({ trackModeOn: true, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } }));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  // both conditions true at once -- the track-mode reason wins, per the card's own ordering
  const both = trackChangesRefusal(primaryWith({ trackModeOn: true, pendingRevisionCount: 3, textChanges: { TextAdd: [], TextRem: [] } }));
  assert.equal(both.evidence.reason, 'document-track-changes-on-unsupported');
});

test('document-has-pending-revisions: pendingRevisionCount > 0 refuses, carries the count in evidence', () => {
  const r = trackChangesRefusal(primaryWith({ trackModeOn: false, pendingRevisionCount: 5, textChanges: { TextAdd: [], TextRem: [] } }));
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
  assert.equal(r.evidence.pendingRevisionCount, 5);
});

test('revision-state-unobservable: any shape that is not a clean confirmed read refuses, never a silent pass', () => {
  const cases = [
    'UNOBSERVABLE:trackChanges: IsTrackRevisions did not return a boolean',
    {},
    { trackModeOn: 'not-a-boolean', pendingRevisionCount: 0 },
    { trackModeOn: false, pendingRevisionCount: 'not-a-number' },
    { trackModeOn: false, pendingRevisionCount: -1 },
    null,
    42,
  ];
  for (const tc of cases) {
    const r = trackChangesRefusal(primaryWith(tc));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(tc));
    assert.equal(r.evidence.reason, 'revision-state-unobservable', JSON.stringify(tc));
  }
});

test('trackChangesOf: a clean well-formed shape passes through unchanged (frozen)', () => {
  const out = trackChangesOf(CLEAN);
  // GH #469: trackChangesOf now ALSO carries `allChanges` (every review-report entry, every
  // Type, not just the two text-bearing ones read-tools.cjs's own textChanges projection uses)
  // -- CLEAN (no `allChanges` key at all) normalizes to an empty, frozen array, the same
  // defensive default every other missing/malformed field on this function already gets.
  assert.deepEqual(out, { ...CLEAN, allChanges: [] });
  assert.ok(Object.isFrozen(out));
  assert.ok(Object.isFrozen(out.textChanges));
  assert.ok(Object.isFrozen(out.allChanges));
});

test('trackChangesOf: an UNOBSERVABLE string passes through verbatim, never reshaped into an object', () => {
  const s = 'UNOBSERVABLE:trackChanges: boom';
  assert.equal(trackChangesOf(s), s);
});

test('trackChangesOf: undefined (not even attempted) stays undefined, never manufactured into a claim', () => {
  assert.equal(trackChangesOf(undefined), undefined);
});

test('trackChangesOf: a malformed object (missing/wrong-typed fields) becomes a NAMED UNOBSERVABLE string, never a guessed default', () => {
  for (const bad of [{}, { trackModeOn: 1, pendingRevisionCount: 0 }, { trackModeOn: true, pendingRevisionCount: -1 }, null, 'plain string']) {
    const out = trackChangesOf(bad);
    assert.equal(typeof out, 'string');
    assert.match(out, /^UNOBSERVABLE:/);
  }
});

test('trackChangesOf: textChanges rows are coerced to {author,text,reviewedElement} strings, malformed entries dropped (never guessed)', () => {
  const out = trackChangesOf({
    trackModeOn: true, pendingRevisionCount: 2,
    textChanges: { TextAdd: [{ author: 'ReviewerA', text: 'x' }, null, 'not-an-object'], TextRem: [{ author: 'ReviewerB', text: 'y' }] },
  });
  // GH #418 fix: `reviewedElement` is now carried through, additively -- `null`
  // here because neither input row supplied one (the same "not asked" meaning a row from an
  // older driver response carries). See trackChangesOf's own header comment.
  assert.deepEqual(out.textChanges.TextAdd, [{ author: 'ReviewerA', text: 'x', reviewedElement: null }]);
  assert.deepEqual(out.textChanges.TextRem, [{ author: 'ReviewerB', text: 'y', reviewedElement: null }]);
});

test('trackChangesOf: a row carrying its own reviewedElement passes it through unchanged (string, number, boolean, or null -- never coerced to a guessed shape)', () => {
  const out = trackChangesOf({
    trackModeOn: true, pendingRevisionCount: 3,
    textChanges: {
      TextAdd: [],
      TextRem: [
        { author: 'ReviewerA', text: 'a', reviewedElement: 'engine-id-1' },
        { author: 'ReviewerB', text: 'b', reviewedElement: 42 },
        { author: 'ReviewerC', text: 'c', reviewedElement: { not: 'a-primitive' } },
      ],
    },
  });
  assert.deepEqual(out.textChanges.TextRem, [
    { author: 'ReviewerA', text: 'a', reviewedElement: 'engine-id-1' },
    { author: 'ReviewerB', text: 'b', reviewedElement: 42 },
    { author: 'ReviewerC', text: 'c', reviewedElement: null },
  ]);
});

// ---- spot-check: at least one real classify() from each of the three REPRESENTATIVE families
// (a plain-text rewrite, a list-family, and the paragraph insert/delete/move family) actually
// calls trackChangesRefusal -- the shared insertion point landed in all 8 files by the same
// mechanical patch, so a representative sample proves the pattern took, not that every file
// differs from the others (node --check on all 8, run separately, proves syntax).
//
// GH #418 v2: trackChangesRefusal now runs AFTER classifyInner's own result (it only OVERRIDES a
// result that was not already FAIL_CLOSED -- see paragraph-lookup.cjs's and each family's own
// header comment), so every one of these fixtures needs a block that classifyInner itself would
// otherwise resolve to APPLY/SATISFIED -- a `blocks: []` fixture (nothing to resolve) would hit
// classifyInner's OWN "target not found" refusal first, never reaching trackChangesRefusal at
// all, and the test would be proving nothing about this card's own gate. ----
const RESOLVABLE_BLOCK = { kind: 'paragraph', text: 'anything', locator: { fingerprint: 'x' } };

test('text.cjs classify(): a pending-revision document overrides what would otherwise be an APPLY', () => {
  const text = require('../../src/adapters/docx/families/text.cjs');
  const primary = { blocks: [RESOLVABLE_BLOCK], document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [] } } } };
  const op = { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new', preservationMode: 'PRIMITIVE_INTEGRAL' };
  // POSITIVE CONTROL: the SAME op, WITHOUT the pending revision, actually reaches APPLY --
  // proves the override below is doing something, not just that the fixture always refuses.
  const clean = { blocks: [RESOLVABLE_BLOCK], document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } } } };
  assert.equal(text.classify(clean, op).state, 'APPLY');
  const r = text.classify(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'document-has-pending-revisions');
});

test('text.cjs classify(): document === null overrides too, even with a resolvable target present', () => {
  const text = require('../../src/adapters/docx/families/text.cjs');
  const primary = { blocks: [RESOLVABLE_BLOCK], document: null };
  const r = text.classify(primary, { intent: 'rewrite_paragraph', selector: { text: 'anything' }, text: 'new', preservationMode: 'PRIMITIVE_INTEGRAL' });
  assert.equal(r.state, 'FAIL_CLOSED');
  assert.equal(r.evidence.reason, 'revision-state-unobservable');
});

// paragraph.cjs (delete_paragraph) and list.cjs (apply_list) each need a RICHER fixture than
// RESOLVABLE_BLOCK to ever reach classifyInner's own APPLY/SATISFIED at all (delete_paragraph
// wants section-break/sibling context; apply_list's own listState() needs a block.numbering
// shape) -- building that fixture is a DIFFERENT card's concern (it is not about tracked
// changes). What matters here is the OVERALL safety property the override exists for: a
// document whose trackChanges state is a problem NEVER reaches APPLY/SATISFIED in either
// family, regardless of WHICH reason wins. Both assertions below hold for every one of
// trackChangesRefusal's three refusal shapes, proving that -- and for list.cjs specifically,
// `document === null`/incomplete already trips the family's OWN `list-state-unreadable` check
// first (defense in depth: two independent reasons would both refuse the same write).
for (const [label, tc] of [
  ['track-mode-on', { trackModeOn: true, pendingRevisionCount: 0, textChanges: { TextAdd: [], TextRem: [] } }],
  ['pending-revisions', { trackModeOn: false, pendingRevisionCount: 3, textChanges: { TextAdd: [], TextRem: [] } }],
  ['unobservable-string', 'UNOBSERVABLE:trackChanges: boom'],
  ['document-null', null],
]) {
  test(`paragraph.cjs classify(): delete_paragraph never reaches APPLY/SATISFIED under ${label}`, () => {
    const paragraph = require('../../src/adapters/docx/families/paragraph.cjs');
    const primary = { blocks: [RESOLVABLE_BLOCK], document: tc === null ? null : { trackChanges: tc } };
    const r = paragraph.classify(primary, { intent: 'delete_paragraph', selector: { text: 'anything' }, before: null, after: null });
    assert.equal(r.state, 'FAIL_CLOSED');
  });
  test(`list.cjs classify(): apply_list never reaches APPLY/SATISFIED under ${label}`, () => {
    const list = require('../../src/adapters/docx/families/list.cjs');
    const primary = { blocks: [RESOLVABLE_BLOCK], document: tc === null ? null : { trackChanges: tc } };
    const r = list.classify(primary, { intent: 'apply_list', selector: { text: 'anything' }, ordered: true });
    assert.equal(r.state, 'FAIL_CLOSED');
  });
}

// the structural claim every test above relies on: 4 of the 8 EXACT_PARAGRAPH_LOOKUP-consuming
// families share the IDENTICAL wrapper shape (classify() delegates to classifyInner() and
// overrides only a non-FAIL_CLOSED result) -- proven mechanically, by source inspection, not
// re-derived per family. This is what justifies treating a handful of representative families
// (above) as standing in for the 4 unnarrowed ones (numbering/paragraphs-insert/rich/notes.cjs --
// node --check on each, run separately in this same patch's verification, proves syntax; this
// test proves the SHAPE); the remaining 4 (text/formatting/paragraph.cjs, and now list.cjs) are
// the named exceptions covered by the tests below instead.
//
// GH #479 U1 (incremental normal-write opening #1 of N): text.cjs is a NAMED, DOCUMENTED
// exception to this shared shape -- its own wrapper additionally defers the document-has-
// pending-revisions reason to rewriteTargetCarriesPendingRevision(), so a rewrite_paragraph
// whose own target carries none of the document's pending revisions is no longer blanket-refused
// for a revision elsewhere.
//
// GH #479 U3: formatting.cjs (format_text) and paragraph.cjs (insert_paragraph_before/after) join
// text.cjs as the SAME named exception, reusing the identical two-layer pattern verbatim (U1's own
// phrase: "ugyanaz a ket-retegu minta, mint a rewrite-nal") -- NOT a new mechanism, hence not a
// new shape, just two more families carrying the one text.cjs already has.
//
// GH #479 U9.2: list.cjs joins the exception list too, but with a DIFFERENT condition from the
// other three -- it does not call rewriteTargetCarriesPendingRevision at all (that is a per-TARGET
// re-check, text.cjs's own mechanism); it overrides on document-has-pending-revisions only when
// op.intent is one of its own PENDING_REVISIONS_EXEMPT_LIST_INTENTS (unconditional on the target,
// per-INTENT instead -- see list.cjs's own header comment on that constant for why).
// GH #479 U10.4: paragraphs-insert.cjs joins the exceptions with the same per-INTENT shape (its own
// copy of the gate honors the exemption for insert_paragraphs only).
// GH #479 U10.5: rich.cjs joins too (remove_bookmark only; add_bookmark / add_link stay closed).
// GH #479 U10.9: rich.cjs also opens add_bookmark / add_link, and numbering.cjs joins (set_numbering), both per-INTENT and past the dispatch-BEFORE target gate.
// GH #479 U10.10: notes.cjs joins too (the six note intents), per-INTENT and past the dispatch-BEFORE target gate -- so every one of the eight families is now a named exception.
test('GH #479 U10.10: notes.cjs\'s own wrapper still overrides on document-has-pending-revisions, now conditioned on isExemptNote and routed through the target gate (the last of the eight families)', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'notes.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'notes.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /trackGate\.evidence\.reason === 'document-has-pending-revisions'/, 'notes.cjs must name the one reason it opens');
  assert.match(src, /pendingOnly && isExemptNote\(op\)/, 'notes.cjs must condition the override on the shared note predicate');
  assert.match(src, /pendingRevisionTargetGate\(primary, op, h\.blocks, \[\], h\.notes\)/, 'notes.cjs must route the opening through the dispatch-before target gate');
  // GH #479 U11.3f: the ONE exception under track ON is the measured add_footnote (isTrackedNoteWrite); every other intent / reason keeps refusing.
  assert.match(src, /if \(trackGate && !\(trackOnOnly && isTrackedNoteWrite\(primary, op\)\)\) return trackGate;/, 'every other reason (unobservable) and every other intent under track ON keeps refusing');
  assert.match(src, /const TRACKED_NOTE_INTENTS = Object\.freeze\(\['add_footnote'\]\);/, 'only add_footnote is opened under track ON');
});

test('GH #479 U10.5: rich.cjs\'s own wrapper still overrides on document-has-pending-revisions, now conditioned on isExemptRemoval', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'rich.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'rich.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /reason === 'document-has-pending-revisions'/, 'rich.cjs must name the one reason it opens');
  assert.match(src, /pendingOnly && isExemptRemoval\(op\)/, 'rich.cjs must condition the override on the shared exempt-removal predicate');
  assert.match(src, /pendingOnly && isExemptAnchored\(op\)/, 'rich.cjs must condition the add_bookmark / add_link opening on the shared anchored predicate');
});

test('GH #479 U10.9: numbering.cjs\'s own wrapper still overrides on document-has-pending-revisions, now conditioned on isExemptAnchored and routed through the target gate', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'numbering.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'numbering.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /reason === 'document-has-pending-revisions' && isExemptAnchored\(op\)/, 'numbering.cjs must condition the override on the shared anchored predicate');
  assert.match(src, /pendingRevisionTargetGate\(primary, op, hosts\)/, 'numbering.cjs must route the opening through the dispatch-before target gate');
});

test('GH #479 U10.4: paragraphs-insert.cjs\'s own wrapper still overrides on document-has-pending-revisions, now conditioned on isExemptInsert', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'paragraphs-insert.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'paragraphs-insert.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /reason === 'document-has-pending-revisions' && isExemptInsert\(op\)/, 'paragraphs-insert.cjs must condition the override on the shared exempt-insert predicate');
});

test('GH #479 U9.2: list.cjs\'s own wrapper still overrides on document-has-pending-revisions, now conditioned on PENDING_REVISIONS_EXEMPT_LIST_INTENTS', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'list.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'list.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /PENDING_REVISIONS_EXEMPT_LIST_INTENTS\.includes\(op\.intent\)/, 'list.cjs must condition the override on its own exempt-intent list');
});

test('GH #479 U1: text.cjs\'s own wrapper still overrides on document-has-pending-revisions, now conditioned on rewriteTargetCarriesPendingRevision', () => {
  const fs = require('node:fs');
  const path = require('node:path');
  const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', 'text.cjs'), 'utf8');
  assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, 'text.cjs must still call the shared trackChangesRefusal');
  assert.match(src, /rewriteTargetCarriesPendingRevision\(primary, op\)/, 'text.cjs must condition the override on its own target-specific check');
});

// GH #479 U3: formatting.cjs (format_text) and paragraph.cjs (insert_paragraph_before/after) each
// get the SAME named-exception check text.cjs already had above -- same two conditions, same
// reasoning, one more family at a time.
for (const f of ['formatting', 'paragraph']) {
  test(`GH #479 U3: ${f}.cjs's own wrapper overrides on document-has-pending-revisions, conditioned on rewriteTargetCarriesPendingRevision`, () => {
    const fs = require('node:fs');
    const path = require('node:path');
    const src = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'adapters', 'docx', 'families', `${f}.cjs`), 'utf8');
    assert.match(src, /const trackGate = trackChangesRefusal\(primary\);/, `${f}.cjs must still call the shared trackChangesRefusal`);
    assert.match(src, /rewriteTargetCarriesPendingRevision/, `${f}.cjs must export/use rewriteTargetCarriesPendingRevision`);
  });
}
