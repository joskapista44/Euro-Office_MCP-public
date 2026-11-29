'use strict';

/**
 * GH #469 (Track Changes 2/10, parent #467): read_tracked_changes -- trackedChangesListOf's own
 * resolution scope (locateChangeBlock / derivedChangeIdentifier), offline. See read-tools.cjs's
 * own header comment on trackedChangesListOf for the full field contract and the measured input
 * (a maintainer's U1 LIVE run, card comment #ref) this unit builds on. Hand-built `inv.blocks`/
 * `inv.document.trackChanges.allChanges` fixtures only, never a live read -- the SAME convention
 * GH #418/#468's own test files use.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { trackedChangesListOf, locateChangeBlock, derivedChangeIdentifier, DOCX_PROJECTIONS } = require('../../src/server/read-tools.cjs');
const { trackChangesOf, locateChangeBlockByReviewedElement, normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

const run = (text, start, end) => ({ text, start, end, format: {} });
const para = (text, runs, engineInternalId) => ({ kind: 'paragraph', text, runs, engineInternalId: engineInternalId === undefined ? 'P1' : engineInternalId, locator: { fingerprint: 'x' } });
// a raw allChanges entry, as docx-driver.cjs's own ToJSON walk produces it (inventory.cjs's
// trackChangesOf is the normalizer under test separately below).
const chg = (author, type, value, date, reviewedElement, authorSeq) => ({ author, type, value, date, reviewedElement, authorSeq });
// docx-driver.cjs populates textChanges.TextAdd/TextRem and allChanges from the SAME loop over
// the review report -- a fixture must keep them consistent too, or locateChangeBlock's own
// addValueCount/remValueCount (trackChangesContextOf, built from textChanges) sees nothing.
const doc = allChanges => ({ trackChanges: { trackModeOn: false, pendingRevisionCount: allChanges.length,
  textChanges: { TextAdd: allChanges.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })),
    TextRem: allChanges.filter(e => e.type === 'TextRem').map(e => ({ author: e.author, text: e.value })) },
  allChanges } });

test('document.trackChanges undefined -> null (never a guessed empty list)', () => {
  assert.equal(trackedChangesListOf({}, []), null);
});

test('document.trackChanges a malformed/UNOBSERVABLE value -> null, same discipline as trackChangesSummaryOf', () => {
  assert.equal(trackedChangesListOf({ trackChanges: 'UNOBSERVABLE:x' }, []), null);
});

test('an insertion with a unique run match and a genuine paragraph id resolves to object + identifier', () => {
  const blocks = [para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)])];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes.length, 1);
  assert.equal(out.changes[0].type, 'insertion');
  assert.equal(out.changes[0].author, 'A');
  assert.equal(out.changes[0].object.blockIndex, 0);
  assert.equal(out.changes[0].object.engineInternalId, 'P1');
  assert.equal(typeof out.changes[0].identifier, 'string');
  assert.equal(out.changes[0].identifier.length, 16, 'truncated to 16 hex chars, same length inventory.cjs\'s shortHash uses');
  assert.equal(out.changes[0].unresolvedReason, undefined);
  assert.equal(out.pendingRevisionCount, 1);
  assert.equal(out.allChangesCount, 1);
});

test('a deletion with a unique run match resolves the same way as an insertion', () => {
  const blocks = [para('Keep DELETEME end', [run('Keep ', 0, 5), run('DELETEME', 5, 13), run(' end', 13, 17)])];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].type, 'deletion');
  assert.equal(out.changes[0].object.blockIndex, 0);
  assert.equal(typeof out.changes[0].identifier, 'string');
});

test('an unmapped type (e.g. a formatting-only TextPr entry) whose reviewedElement matches no block is listed as other, never resolved, rawType kept', () => {
  const blocks = [para('Bold now, text unchanged', [run('Bold now, text unchanged', 0, 24)])];
  const out = trackedChangesListOf(doc([chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].type, 'other');
  assert.equal(out.changes[0].rawType, 'TextPr');
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'revision-location-unresolved');
});

test('an unmapped type with NO reviewedElement at all stays type-not-yet-supported -- nothing to match against', () => {
  const blocks = [para('Bold now, text unchanged', [run('Bold now, text unchanged', 0, 24)])];
  const out = trackedChangesListOf(doc([chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', null, 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'type-not-yet-supported');
});

// ---- r4 (GH #479 U1, card #ref comment #ref -- a LIVE finding): an unmapped type's own
// reviewedElement, when it equals a top-level block's own engineInternalId (the SAME field a
// resolved TextAdd/TextRem row already carries), resolves that block's LOCATION -- never its
// identifier, which stays out of this unit's scope for non-text types. ------------------------

test('r4: an unmapped type whose reviewedElement equals a top-level block\'s engineInternalId resolves object.blockIndex there, identifier stays null, named', () => {
  const blocks = [para('Para zero', [run('Para zero', 0, 9)], 'P1'), para('Para one, the reviewed one', [run('Para one, the reviewed one', 0, 27)], 'P2')];
  const out = trackedChangesListOf(doc([chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'P2', 0)]), blocks);
  assert.equal(out.changes[0].type, 'other');
  assert.equal(out.changes[0].rawType, 'TextPr');
  assert.deepEqual(out.changes[0].object, { blockIndex: 1, engineInternalId: 'P2' });
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-type');
});

test('r4: reviewedElement is compared as a string, the SAME normalization docx-driver.cjs\'s own GetInternalId() cast already applies -- a numeric reviewedElement matches a string engineInternalId', () => {
  const blocks = [para('Para zero', [run('Para zero', 0, 9)], '926')];
  const out = trackedChangesListOf(doc([chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 926, 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0, engineInternalId: '926' });
});

test('r4 RED CONTROL: an UNOBSERVABLE-prefixed engineInternalId never counts as a match, even if its own text equalled reviewedElement somehow', () => {
  const blocks = [para('Para zero', [run('Para zero', 0, 9)], 'UNOBSERVABLE:no-such-getter')];
  const out = trackedChangesListOf(doc([chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'UNOBSERVABLE:no-such-getter', 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].unresolvedReason, 'revision-location-unresolved');
});

test('r4 RED CONTROL: two top-level blocks sharing the same engineInternalId (an unmeasured engine edge case) refuses as ambiguous, never guessed', () => {
  const blocks = [para('Para zero', [run('Para zero', 0, 9)], 'DUP'), para('Para one', [run('Para one', 0, 8)], 'DUP')];
  const out = trackedChangesListOf(doc([chg('A', 'TextPr', '', '2026-11-11T18:45:26Z', 'DUP', 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].unresolvedReason, 'revision-location-ambiguous');
  assert.deepEqual(out.changes[0].matchedBlockIndexes, [0, 1]);
});

test('an ambiguous value (the same text occurs on two runs document-wide) is named, never guessed', () => {
  const blocks = [para('Price 80 pont', [run('Price ', 0, 6), run('80 pont', 6, 13)]), para('Also 80 pont here', [run('Also ', 0, 5), run('80 pont', 5, 12), run(' here', 12, 17)])];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', '80 pont', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'ambiguous-or-absent-value-match');
});

test('an absent value (no run matches) is named ambiguous-or-absent-value-match, not a crash', () => {
  const blocks = [para('Nothing here', [run('Nothing here', 0, 12)])];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'NOWHERE', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].unresolvedReason, 'ambiguous-or-absent-value-match');
});

// ---- GH #479 U2 v4 (a maintainer's own LIVE finding, card #ref comment #ref): under track mode
// ON, a pending deletion's own Value can be ABSENT from the live run-text match (the deleted
// run's own text is excluded from the paragraph's read runs while the deletion is pending and
// track mode is on -- measured: the SAME deletion resolves fine via run-text matching once track
// mode is off). Falls back to the SAME reviewedElement == top-level-block-engineInternalId rule
// r4 already uses for unmapped types -- scoped to ONLY `ambiguous-or-absent-value-match`. -------

test('U2 v4: a deletion whose value is ABSENT from every run, but whose reviewedElement matches a top-level block, resolves object.blockIndex via the fallback -- identifier stays null, named distinctly from r4\'s own -for-type reason', () => {
  const blocks = [para('Para zero, no DELETEME text here', [run('Para zero, no DELETEME text here', 0, 33)], 'P1'),
    para('GH393DEL keep  end', [run('GH393DEL keep  end', 0, 19)], 'P2')];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', 'P2', 0)]), blocks);
  assert.equal(out.changes[0].type, 'deletion');
  assert.deepEqual(out.changes[0].object, { blockIndex: 1, engineInternalId: 'P2' });
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-reviewed-element-fallback');
});

test('U2 v4 RED CONTROL: if the reviewedElement ALSO matches no block, the row stays fully unresolved exactly as before this round -- fail-closed, never a guess', () => {
  const blocks = [para('Nothing here at all', [run('Nothing here at all', 0, 20)], 'P1')];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', 'no-such-id', 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'ambiguous-or-absent-value-match');
});

test('U2 v4 GREEN: the fallback also resolves a GENUINELY AMBIGUOUS value match (two runs share the deleted text) when reviewedElement disambiguates the paragraph', () => {
  const blocks = [para('Price 80 pont here', [run('Price ', 0, 6), run('80 pont', 6, 13), run(' here', 13, 18)], 'P1'),
    para('Also 80 pont there', [run('Also ', 0, 5), run('80 pont', 5, 12), run(' there', 12, 18)], 'P2')];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', '80 pont', '2026-11-11T18:45:26Z', 'P2', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 1, engineInternalId: 'P2' });
  assert.equal(out.changes[0].identifier, null);
});

// GH #418 fix (a maintainer's own LIVE finding, #ref, internal tracker): reviewedElement is now tried
// FIRST, unconditionally, for every TextAdd/TextRem entry -- not just when the value match comes
// back `ambiguous-or-absent`. The two tests below USED TO assert that an empty-value / table-
// cell-only value stayed refused even when reviewedElement would otherwise resolve it (the
// pre-fix scope boundary, named "never routed through the reviewedElement fallback" -- that
// boundary existed only because the OLD code tried the value match FIRST and consulted
// reviewedElement ONLY on `ambiguous-or-absent-value-match`, which `empty-value`/`value-in-
// table-or-list-not-revision-processed` are not). That boundary is GONE by design: reviewedElement
// resolving to exactly one block is now sufficient on its own, regardless of what the value
// looks like -- an empty or table-cell-only value is not a weaker signal of ownership than a
// resolvable one, it is simply irrelevant once ownership itself is confirmed.

test('GH #418 fix: an empty value NOW resolves via reviewedElement (tried first), object set, no identifier', () => {
  const blocks = [para('A real paragraph', [run('A real paragraph', 0, 16)], 'P1')];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', '', '2026-11-11T18:45:26Z', 'P1', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0, engineInternalId: 'P1' });
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-reviewed-element-fallback');
});

test('GH #418 fix: a value living only in a table cell NOW resolves via reviewedElement to the top-level block it names (tried first), object set, no identifier', () => {
  const blocks = [{ kind: 'table', rows: [[{ text: 'TABLEVAL here' }]], locator: { fingerprint: 'x' } }, para('A real paragraph', [run('A real paragraph', 0, 16)], 'P1')];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'TABLEVAL', '2026-11-11T18:45:26Z', 'P1', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 1, engineInternalId: 'P1' });
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-reviewed-element-fallback');
});

test('RED CONTROL (unchanged boundary): an empty value with NO resolvable reviewedElement still stays named empty-value -- the fallback itself did not change, only the order', () => {
  const blocks = [para('A real paragraph', [run('A real paragraph', 0, 16)], 'P1')];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', '', '2026-11-11T18:45:26Z', 'does-not-match-any-block', 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].unresolvedReason, 'empty-value');
  assert.equal(out.changes[0].fallbackReason, 'revision-location-unresolved');
});

test('RED CONTROL (unchanged boundary): a table-cell-only value with NO resolvable reviewedElement still stays named value-in-table-or-list-not-revision-processed', () => {
  const blocks = [{ kind: 'table', rows: [[{ text: 'TABLEVAL here' }]], locator: { fingerprint: 'x' } }, para('A real paragraph', [run('A real paragraph', 0, 16)], 'P1')];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'TABLEVAL', '2026-11-11T18:45:26Z', 'does-not-match-any-block', 0)]), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].unresolvedReason, 'value-in-table-or-list-not-revision-processed');
  assert.equal(out.changes[0].fallbackReason, 'revision-location-unresolved');
});

// GH #418 fix (a maintainer's own LIVE finding + kiosztás, #ref/#ref/#ref/#ref, internal tracker U2/U3):
// the EXACT shape the real LIVE run reproduced -- a deletion split across TWO runs in its real
// paragraph (A), and an UNRELATED paragraph (B) whose own run happens to carry the SAME,
// undeleted value as a SINGLE exact run. Before the GH #418 fix, `read_text`'s own
// `revisionInfoOf` already protected B (the SAME reviewedElement-binding rule) -- but
// `read_tracked_changes`'s own `trackedChangesListOf` did not: it tried the value match FIRST,
// which lands on B CONFIDENTLY (not ambiguously), so the reviewedElement fallback below never
// even ran. This is the test that would have failed before this round's own reorder.

test('GH #418 fix, the exact LIVE-measured regression (internal tracker): a deletion split across two runs in its real paragraph (A) is no longer attributed to an unrelated paragraph (B) whose own run carries the SAME, undeleted value -- v10: the value match ALSO resolves (to B), so this is a DISAGREEMENT, not a plain fallback', () => {
  const blocks = [
    para('Keep SPLITWORD end', [run('Keep ', 0, 5), run('SPLIT', 5, 10), run('WORD', 10, 14), run(' end', 14, 18)], 'A1'),
    para('Elsewhere SPLITWORD alone', [run('Elsewhere ', 0, 10), run('SPLITWORD', 10, 19), run(' alone', 19, 25)], 'B1'),
  ];
  const out = trackedChangesListOf(doc([chg('ReviewerA', 'TextRem', 'SPLITWORD', '2026-11-11T18:45:26Z', 'A1', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0, engineInternalId: 'A1' });
  assert.notEqual(out.changes[0].object.blockIndex, 1, 'must NOT land on B (blockIndex 1), the confident-but-wrong value match');
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'value-match-contradicts-reviewed-element', 'v10: the value match DID resolve (to B), just to a different block than reviewedElement -- distinct from the plain "-fallback" reason used when the value match cannot resolve at all');
  assert.equal(out.changes[0].valueMatchBlockIndex, 1, 'names which block the (wrong) value match landed on, for a caller comparing the two paths');
});

test('v10 GREEN (the agreement case): when reviewedElement AND the value match resolve to the SAME block, the row gets the FULL resolution -- object + a non-null identifier, not the reviewedElement-only, identifier:null shape', () => {
  const blocks = [para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'P1')];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'P1', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0, engineInternalId: 'P1' });
  assert.equal(typeof out.changes[0].identifier, 'string', 'both paths agree on block 0 -- this is exactly the LIVE regression #ref fixed: reviewedElement resolving must not cost the identifier when the value match confirms it');
  assert.equal(out.changes[0].unresolvedReason, undefined);
  assert.equal(out.changes[0].valueMatchBlockIndex, undefined);
});

test('RED CONTROL for the above: the SAME fixture, with reviewedElement left unresolvable, genuinely reproduces the hazard (resolves to B via the value match) -- confirms the fixture itself is not an artifact of this one test', () => {
  const blocks = [
    para('Keep SPLITWORD end', [run('Keep ', 0, 5), run('SPLIT', 5, 10), run('WORD', 10, 14), run(' end', 14, 18)], 'A1'),
    para('Elsewhere SPLITWORD alone', [run('Elsewhere ', 0, 10), run('SPLITWORD', 10, 19), run(' alone', 19, 25)], 'B1'),
  ];
  const out = trackedChangesListOf(doc([chg('ReviewerA', 'TextRem', 'SPLITWORD', '2026-11-11T18:45:26Z', 'does-not-match-any-block', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 1, engineInternalId: 'B1' });
});

// ---- GH #479 U2 v6 (a LIVE finding + GO on the card's own comment thread): when the PRIMARY
// engineInternalId match (locateChangeBlockByReviewedElement, above) finds NOTHING, fall back to
// the SAME reviewedElement BY POSITION, against document.topLevelIds (docx-driver.cjs's own
// positional id+classType capture) -- guarded by the THREE conditions in the function's own
// header comment. `docTL(allChanges, topLevelIds)` extends the shared `doc()` fixture helper with
// `document.topLevelIds`, never touching `doc()` itself (every pre-v6 test above stays on the
// unmodified helper, proving the fallback is additive).

function docTL(allChanges, topLevelIds) {
  return { ...doc(allChanges), topLevelIds }; // topLevelIds lives on `document` itself, a sibling of trackChanges -- never nested inside it
}

test('U2 v6 (the exact measured LIVE shape): a deletion whose value is absent AND whose block-level engineInternalId is null (the attachTo() text-match failure) still resolves, by POSITION, against topLevelIds', () => {
  const blockNullId = { ...para('GH393DEL keep  end', [run('GH393DEL keep  end', 0, 19)], 'P1'), engineInternalId: null };
  const blocks = [blockNullId];
  const topLevelIds = [{ index: 0, id: '920', classType: 'paragraph' }];
  const out = trackedChangesListOf(docTL([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', '920', 0)], topLevelIds), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0, engineInternalId: null });
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-reviewed-element-fallback');
});

test('U2 v6, direct: locateChangeBlockByReviewedElement resolves by position when the primary engineInternalId match is empty', () => {
  const blocks = [para('A', [run('A', 0, 1)], null), para('GH393DEL keep  end', [run('GH393DEL keep  end', 0, 19)], null)];
  const topLevelIds = [{ index: 0, id: '915', classType: 'paragraph' }, { index: 1, id: '920', classType: 'paragraph' }];
  const r = locateChangeBlockByReviewedElement('920', blocks, topLevelIds);
  assert.deepEqual(r, { ok: true, blockIndex: 1 });
});

test('U2 v6 RED CONTROL (guard a): topLevelIds.length !== blocks.length never attempts a position match, named revision-location-unresolved', () => {
  const blocks = [{ ...para('X', [run('X', 0, 1)], null) }];
  const topLevelIds = [{ index: 0, id: '920', classType: 'paragraph' }, { index: 1, id: 'EXTRA', classType: 'table' }];
  const r = locateChangeBlockByReviewedElement('920', blocks, topLevelIds);
  assert.deepEqual(r, { ok: false, reason: 'revision-location-unresolved' });
});

test('U2 v6 RED CONTROL (guard c, classType): a topLevelIds match whose own classType is not paragraph stays position-unprovable', () => {
  const blocks = [{ kind: 'table', rows: [], locator: { fingerprint: 'x' }, engineInternalId: null }];
  const topLevelIds = [{ index: 0, id: '920', classType: 'table' }];
  const r = locateChangeBlockByReviewedElement('920', blocks, topLevelIds);
  assert.deepEqual(r, { ok: false, reason: 'reviewed-element-position-unprovable' });
});

test('U2 v6 RED CONTROL (guard c, block kind): classType paragraph but the SAME-index block is a table (the two representations disagree) stays position-unprovable', () => {
  const blocks = [{ kind: 'table', rows: [], locator: { fingerprint: 'x' }, engineInternalId: null }];
  const topLevelIds = [{ index: 0, id: '920', classType: 'paragraph' }];
  const r = locateChangeBlockByReviewedElement('920', blocks, topLevelIds);
  assert.deepEqual(r, { ok: false, reason: 'reviewed-element-position-unprovable' });
});

test('U2 v6 RED CONTROL (guard b): two topLevelIds entries sharing the SAME id stays position-unprovable, never a guess between them', () => {
  const blocks = [para('A', [run('A', 0, 1)], null), para('B', [run('B', 0, 1)], null)];
  const topLevelIds = [{ index: 0, id: '920', classType: 'paragraph' }, { index: 1, id: '920', classType: 'paragraph' }];
  const r = locateChangeBlockByReviewedElement('920', blocks, topLevelIds);
  assert.deepEqual(r, { ok: false, reason: 'reviewed-element-position-unprovable' });
});

test('U2 v6 GREEN: when the PRIMARY engineInternalId match succeeds, the positional fallback is never even consulted (a genuinely ambiguous topLevelIds set would not matter)', () => {
  const blocks = [para('A', [run('A', 0, 1)], 'P1')];
  const topLevelIds = [{ index: 0, id: 'DUP', classType: 'table' }, { index: 1, id: 'DUP', classType: 'table' }]; // wrong length AND ambiguous -- must never be reached
  const r = locateChangeBlockByReviewedElement('P1', blocks, topLevelIds);
  assert.deepEqual(r, { ok: true, blockIndex: 0 });
});

test('U2 v6 GREEN: an AMBIGUOUS primary match (two blocks share the same engineInternalId) stays ambiguous -- the positional fallback never runs for this case, unchanged from before this round', () => {
  const blocks = [para('A', [run('A', 0, 1)], 'DUP'), para('B', [run('B', 0, 1)], 'DUP')];
  const topLevelIds = [{ index: 0, id: 'DUP', classType: 'paragraph' }, { index: 1, id: 'DUP', classType: 'paragraph' }];
  const r = locateChangeBlockByReviewedElement('DUP', blocks, topLevelIds);
  assert.deepEqual(r, { ok: false, reason: 'revision-location-ambiguous', matchedBlockIndexes: [0, 1] });
});

test('U2 v6 GREEN: no topLevelIds at all (a sliced read, or any pre-v6 caller) behaves EXACTLY as before this round', () => {
  const blocks = [para('A', [run('A', 0, 1)], null)];
  const r = locateChangeBlockByReviewedElement('920', blocks, undefined);
  assert.deepEqual(r, { ok: false, reason: 'revision-location-unresolved' });
});

// ---- GH #479 U2 v7 (a LIVE finding + request on the card's own comment thread): ROUND_C still
// refused LIVE after v6 -- the row's own unresolvedReason stayed the PRIMARY
// ambiguous-or-absent-value-match, hiding whether the v6 fallback even ran or which of its own
// guards failed. These two tests prove the fallback's own reason/lengths now surface too. -------

test('U2 v7: when the fallback is attempted and fails, the row carries BOTH the primary reason AND the fallback\'s own reason + lengths -- never silently losing one for the other', () => {
  const blockNullId = { ...para('Keep DELETEME end', [run('Keep DELETEME end', 0, 18)], null) };
  const blocks = [blockNullId];
  const topLevelIds = [{ index: 0, id: 'DIFFERENT-ID', classType: 'paragraph' }]; // present, right length, but no id match
  const out = trackedChangesListOf(docTL([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', '920', 0)], topLevelIds), blocks);
  assert.equal(out.changes[0].object, null);
  assert.equal(out.changes[0].unresolvedReason, 'ambiguous-or-absent-value-match', 'the primary reason stays exactly as before this round');
  assert.equal(out.changes[0].fallbackReason, 'reviewed-element-position-unprovable', 'the fallback\'s OWN reason -- topLevelIds is the right length (guard a passes) but id "920" matched none of its entries');
  assert.equal(out.changes[0].topLevelIdsLength, 1);
  assert.equal(out.changes[0].blocksLength, 1);
});

test('U2 v7: when topLevelIds is absent entirely, fallbackReason/lengths still surface (topLevelIdsLength: null), distinguishing "never attempted the position match" from "attempted and found nothing"', () => {
  const blocks = [{ ...para('Keep DELETEME end', [run('Keep DELETEME end', 0, 18)], null) }];
  const out = trackedChangesListOf(doc([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', '920', 0)]), blocks);
  assert.equal(out.changes[0].unresolvedReason, 'ambiguous-or-absent-value-match');
  assert.equal(out.changes[0].fallbackReason, 'revision-location-unresolved');
  assert.equal(out.changes[0].topLevelIdsLength, null);
  assert.equal(out.changes[0].blocksLength, 1);
});

test('U2 v7 GREEN: when the fallback SUCCEEDS, no fallbackReason/lengths are added -- the existing v6 shape (object resolved, unresolvedReason naming the fallback) is unchanged', () => {
  const blockNullId = { ...para('Keep DELETEME end', [run('Keep DELETEME end', 0, 18)], null) };
  const blocks = [blockNullId];
  const topLevelIds = [{ index: 0, id: '920', classType: 'paragraph' }];
  const out = trackedChangesListOf(docTL([chg('A', 'TextRem', 'DELETEME', '2026-11-11T18:45:26Z', '920', 0)], topLevelIds), blocks);
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-reviewed-element-fallback');
  assert.equal(out.changes[0].fallbackReason, undefined);
  assert.equal(out.changes[0].topLevelIdsLength, undefined);
  assert.equal(out.changes[0].blocksLength, undefined);
});

// ---- GH #479 U2 v7 (a maintainer's point 2 -- the REAL pipeline, never a hand-built primary): proves
// document.topLevelIds survives docx-driver.cjs's own payload shape through
// normalizeInventory's field list (inventory.cjs) -- the gap a maintainer's own LIVE finding pointed at
// (ROUND_C stayed refused because normalizeInventory dropped the field entirely before this
// round, even though docx-driver.cjs's own payload carried it). -------------------------------

test('U2 v7 end-to-end: normalizeInventory preserves document.topLevelIds from a driver-shaped payload', () => {
  const inv = normalizeInventory({
    html: '<p>Keep DELETEME end</p>',
    paragraphs: [], // deliberately NO entry matches the HTML block's text -- attachTo() attaches engineInternalId: null, the EXACT measured LIVE shape
    document: {
      topLevelIds: [{ index: 0, id: '920', classType: 'paragraph' }],
      trackChanges: { trackModeOn: true, pendingRevisionCount: 1, textChanges: { TextAdd: [], TextRem: [{ author: 'A', text: 'DELETEME' }] },
        allChanges: [{ author: 'A', type: 'TextRem', value: 'DELETEME', date: '2026-11-11T18:45:26Z', reviewedElement: '920', authorSeq: 0 }] },
    },
  });
  assert.equal(inv.blocks.length, 1);
  assert.equal(inv.blocks[0].engineInternalId, null, 'the precondition this whole round is about: attachTo() found no unique text match');
  assert.deepEqual(inv.document.topLevelIds, [{ index: 0, id: '920', classType: 'paragraph' }]);

  const out = trackedChangesListOf(inv.document, inv.blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0, engineInternalId: null });
  assert.equal(out.changes[0].unresolvedReason, 'change-identifier-not-supported-for-reviewed-element-fallback', 'the fallback resolves THROUGH the real normalizeInventory pipeline, not just a hand-built primary');
});

test('U2 v7 end-to-end REGRESSION GUARD: a malformed topLevelIds entry (missing id) drops the WHOLE field to null, never a partially-shaped array', () => {
  const inv = normalizeInventory({
    html: '<p>Hello</p>',
    paragraphs: [{ text: 'Hello', props: null, runs: [], nonRunChildren: 0, runsCoverText: true, hyperlinks: null, noteRefs: { footnote: 0, endnote: 0 }, inline: [], engineInternalId: 'P1' }],
    document: { topLevelIds: [{ index: 0, classType: 'paragraph' }] }, // no `id` key at all
  });
  assert.equal(inv.document.topLevelIds, null);
});

test('U2 v7 end-to-end REGRESSION GUARD: no topLevelIds in the payload at all -- document.topLevelIds stays null, never guessed', () => {
  const inv = normalizeInventory({ html: '<p>Hello</p>', paragraphs: [], document: {} });
  assert.equal(inv.document.topLevelIds, null);
});

test('a value that lives only inside a table cell is named value-in-table-or-list-not-revision-processed (v1 boundary)', () => {
  const blocks = [{ kind: 'table', rows: [[{ text: 'TABLEVAL here' }]], locator: { fingerprint: 'x' } }];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'TABLEVAL', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].unresolvedReason, 'value-in-table-or-list-not-revision-processed');
});

test('a value that lives only inside a list item gets the same table-or-list boundary reason', () => {
  const blocks = [{ kind: 'list', ordered: false, items: [{ text: 'LISTVAL here' }], locator: { fingerprint: 'x' } }];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'LISTVAL', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].unresolvedReason, 'value-in-table-or-list-not-revision-processed');
});

test('a resolved-run paragraph whose own engineInternalId is UNOBSERVABLE refuses the identifier but still names the block', () => {
  const blocks = [para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], 'UNOBSERVABLE:no-such-getter')];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.deepEqual(out.changes[0].object, { blockIndex: 0 });
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'paragraph-internal-id-unavailable');
});

test('a resolved-run paragraph whose own engineInternalId is null (never measured) gets the same refusal', () => {
  const blocks = [para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)], null)];
  const out = trackedChangesListOf(doc([chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks);
  assert.equal(out.changes[0].identifier, null);
  assert.equal(out.changes[0].unresolvedReason, 'paragraph-internal-id-unavailable');
});

// The card's own DUPTOKEN case: two distinct insertions, same author/type/value/date/
// reviewedElement, in two DIFFERENT paragraphs -- own fields (here: blockIndex via
// engineInternalId, and the sequence number) still distinguish them. a maintainer's LIVE measurement
//: "distinguishableByOwnFields true".
test('two identical-content changes in two different paragraphs (DUPTOKEN) get two distinct identifiers', () => {
  // SAMEVAL-valued entries, same author/type/date/reviewedElement -- the card's own DUPTOKEN
  // shape. Each entry's `value` must independently resolve to exactly one run document-wide, so
  // the two paragraphs get their OWN unique run text; the point under test is that the resulting
  // identifiers differ because of the PARAGRAPH (engineInternalId), not the value.
  const blocks = [para('Keep UNIQ1 end', [run('Keep ', 0, 5), run('UNIQ1', 5, 10), run(' end', 10, 14)], 'P1'),
    para('Also UNIQ2 here', [run('Also ', 0, 5), run('UNIQ2', 5, 10), run(' here', 10, 15)], 'P2')];
  const out = trackedChangesListOf(doc([
    chg('A', 'TextAdd', 'UNIQ1', '2026-11-11T18:45:26Z', 'rev1', 0),
    chg('A', 'TextAdd', 'UNIQ2', '2026-11-11T18:45:26Z', 'rev1', 1),
  ]), blocks);
  assert.equal(out.changes.length, 2);
  assert.notEqual(out.changes[0].identifier, null);
  assert.notEqual(out.changes[1].identifier, null);
  assert.notEqual(out.changes[0].identifier, out.changes[1].identifier, 'different paragraphs -> different engineInternalId -> different hash, even with identical author/type/date/reviewedElement');
});

test('two resolved changes by the SAME author in the SAME paragraph get sequence-scoped (0, 1) identifiers, never colliding', () => {
  const blocks = [para('Keep FIRSTVAL and SECONDVAL end', [run('Keep ', 0, 5), run('FIRSTVAL', 5, 13), run(' and ', 13, 18), run('SECONDVAL', 18, 27), run(' end', 27, 31)])];
  const out = trackedChangesListOf(doc([
    chg('A', 'TextAdd', 'FIRSTVAL', '2026-11-11T18:45:26Z', 'rev1', 0),
    chg('A', 'TextAdd', 'SECONDVAL', '2026-11-11T18:45:26Z', 'rev1', 1),
  ]), blocks);
  assert.equal(out.changes.length, 2);
  assert.notEqual(out.changes[0].identifier, out.changes[1].identifier);
});

// RED CONTROL: without the sequence/engineInternalId grounding, a naive identifier built ONLY
// from the Builder-API's own exposed fields (type|value|date|reviewedElement|author -- exactly
// the DUPTOKEN case a maintainer's U1 measured, card comment #ref: "a masodperc-felbontasu author+date
// egy kotegben utkozik") WOULD collide for two distinct, resolved changes. This is the defect
// trackedChangesListOf's collision guard exists to catch -- demonstrated directly, not assumed.
test('RED CONTROL: a naive type+value+date+reviewedElement+author identifier (no paragraph/sequence) collides on the DUPTOKEN case', () => {
  const naiveId = e => require('node:crypto').createHash('sha256').update([e.type, e.value, e.date, e.reviewedElement, e.author].join('|')).digest('hex').slice(0, 16);
  const a = chg('A', 'TextAdd', 'SAMEVAL', '2026-11-11T18:45:26Z', 'rev1', 0);
  const b = chg('A', 'TextAdd', 'SAMEVAL', '2026-11-11T18:45:26Z', 'rev1', 1);
  assert.equal(naiveId(a), naiveId(b), 'the RED CONTROL: identical own-exposed-fields -> the naive id cannot tell them apart. The fixed derivedChangeIdentifier (engineInternalId + sequence added) does not -- see the DUPTOKEN test above.');
});

test('a malformed allChanges row (authorSeq not a non-negative integer) never reaches trackedChangesListOf -- dropped by inventory.cjs\'s own filter, not kept with a guessed position', () => {
  const normalized = trackChangesOf({ trackModeOn: false, pendingRevisionCount: 2, textChanges: { TextAdd: [], TextRem: [] },
    allChanges: [chg('A', 'TextAdd', 'GOOD', '2026-11-11T18:45:26Z', 'rev1', 0), chg('A', 'TextAdd', 'BAD', '2026-11-11T18:45:26Z', 'rev1', undefined)] });
  assert.equal(normalized.allChanges.length, 1, 'the row with a non-integer authorSeq is dropped entirely');
  assert.equal(normalized.allChanges[0].value, 'GOOD');
  // pendingRevisionCount (the document-level summary) is UNCHANGED by this filter -- it still
  // names that 2 entries were pending, even though allChanges can only resolve 1 of them; a
  // caller comparing allChangesCount against pendingRevisionCount can see the gap, never hidden.
  assert.equal(normalized.pendingRevisionCount, 2);
});

test('derivedChangeIdentifier is deterministic for the same inputs and differs when any one input differs', () => {
  const base = { type: 'insertion', value: 'X', date: 'D', reviewedElement: 'R', author: 'A', engineInternalId: 'P1', sequence: 0 };
  assert.equal(derivedChangeIdentifier(base), derivedChangeIdentifier({ ...base }));
  assert.notEqual(derivedChangeIdentifier(base), derivedChangeIdentifier({ ...base, sequence: 1 }));
  assert.notEqual(derivedChangeIdentifier(base), derivedChangeIdentifier({ ...base, engineInternalId: 'P2' }));
  assert.notEqual(derivedChangeIdentifier(base), derivedChangeIdentifier({ ...base, author: 'B' }));
});

test('locateChangeBlock: empty value is refused up front, never a vacuous match', () => {
  assert.deepEqual(locateChangeBlock('', 'insertion', [], { addValueCount: new Map(), remValueCount: new Map(), runTextCount: new Map() }), { ok: false, reason: 'empty-value' });
});

test('DOCX_PROJECTIONS.read_tracked_changes wires trackedChangesListOf into the operation catalogue', () => {
  const blocks = [para('Keep INSERTED end', [run('Keep ', 0, 5), run('INSERTED', 5, 13), run(' end', 13, 17)])];
  const out = DOCX_PROJECTIONS.read_tracked_changes({ document: doc([chg('A', 'TextAdd', 'INSERTED', '2026-11-11T18:45:26Z', 'rev1', 0)]), blocks });
  assert.equal(out.changes.length, 1);
  assert.equal(out.changes[0].type, 'insertion');
});

test('DOCX_PROJECTIONS.read_tracked_changes returns null (never an empty array) when trackChanges was never read', () => {
  const out = DOCX_PROJECTIONS.read_tracked_changes({ document: {}, blocks: [] });
  assert.equal(out, null);
});
