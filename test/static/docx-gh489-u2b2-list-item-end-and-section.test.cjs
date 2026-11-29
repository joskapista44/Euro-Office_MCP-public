'use strict';

/**
 * GH #489 U2b-2: insert_image position 'end' and insert_section_break anchored on a LIST ITEM (middle / last), on the shapes the U2b-0 LIVE
 * observation measured: NO list split for either (one list block, the same items); the image row's `paragraph` is the item's own text; the
 * section break puts the items after the anchor into the next section (item sectionIndex [0,0,1,1] after a middle item, [0,0,0,0] and the
 * boundary after the list for the last item). Resolver, classify (APPLY / SATISFIED, track mode), verify (primitive, preservation, whole task),
 * the red cases, and the regression of the paragraph anchors.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const img = require('../../src/adapters/docx/families/image-insert.cjs');
const sec = require('../../src/adapters/docx/families/section-break-insert.cjs');

const obsOf = (html, document = {}) => ({ primary: { blocks: normalizeInventory({ html, paragraphs: [] }).blocks, document } });
const NUM = items => `<ol>${items.map(t => `<li>${t}</li>`).join('')}</ol>`;
const LIST = NUM(['one', 'two', 'three', 'four']);
const BEFORE = `<p>Intro</p>${LIST}<p>Outro</p>`;

// ---- insert_image 'end' on a list item ------------------------------------------------------------

const imageOp = (anchor, extra = {}) => img.plan({ intent: 'insert_image', selector: { afterParagraph: anchor }, source: 'data:image/png;base64,AAAA', widthEmu: 190500, heightEmu: 190500, position: 'end', ...extra }, 0).operation;
const row = (op, paragraph) => ({ paragraph, placement: 'inline', widthEmu: op.widthEmu, heightEmu: op.heightEmu });

for (const anchor of ['two', 'four']) {
  test(`insert_image 'end' on the ${anchor === 'two' ? 'MIDDLE' : 'LAST'} list item "${anchor}": APPLY, then SATISFIED once the image row's paragraph is the item's text`, () => {
    const op = imageOp(anchor);
    const c = img.classify(obsOf(BEFORE, { images: [] }).primary, op);
    assert.equal(c.state, 'APPLY', JSON.stringify(c));
    assert.equal(c.evidence.position, 'end');
    assert.equal(img.classify(obsOf(BEFORE, { images: [row(op, anchor)] }).primary, op).state, 'SATISFIED');
    // an image in ANOTHER paragraph (an empty one, an 'after' image) is not this write
    assert.equal(img.classify(obsOf(BEFORE, { images: [row(op, '')] }).primary, op).state, 'APPLY');
  });

  test(`insert_image 'end' on "${anchor}": verifyPrimitive, verifyPreservation and wholeTaskChecks pass when only the image is new; the list is unchanged`, () => {
    const op = imageOp(anchor);
    const before = obsOf(BEFORE, { images: [] }); const after = obsOf(BEFORE, { images: [row(op, anchor)] });
    assert.equal(img.verifyPrimitive(op, before, after).ok, true);
    const v = img.verifyPreservation(op, before, after);
    assert.equal(v.ok, true, JSON.stringify(v.evidence));
    assert.deepEqual([v.evidence.imagesPreserved, v.evidence.countOk, v.evidence.sameBlockSequence], [true, true, true]);
    assert.equal(img.wholeTaskChecks(op, after).every(x => x.ok), true);
  });
}

test('insert_image \'end\' on a list item RED: the image on the wrong item, a changed item, a list that split, a lost image', () => {
  const op = imageOp('two');
  const before = obsOf(BEFORE, { images: [] });
  const verify = (html, images) => ({ prim: img.verifyPrimitive(op, before, obsOf(html, { images })).ok, pres: img.verifyPreservation(op, before, obsOf(html, { images })) });
  assert.equal(verify(BEFORE, [row(op, 'three')]).prim, false, 'the image sits in another item');
  const changed = verify(`<p>Intro</p>${NUM(['one', 'TWO', 'three', 'four'])}<p>Outro</p>`, [row(op, 'two')]);
  assert.equal(changed.pres.ok, false);
  assert.equal(changed.pres.evidence.sameBlockSequence, false);
  const split = verify(`<p>Intro</p>${NUM(['one', 'two'])}<p></p>${NUM(['three', 'four'])}<p>Outro</p>`, [row(op, 'two')]);
  assert.equal(split.pres.ok, false, 'an end-position image does not split the list');
  assert.equal(verify(BEFORE, []).pres.ok, false, 'no image at all');
});

test('insert_image \'end\': track mode ON refuses a list-item anchor, named; a paragraph anchor keeps its tracked path; the paragraph anchor verifies as before', () => {
  const op = imageOp('two');
  const plain = obsOf(BEFORE, { images: [] }).primary;
  const tracked = { ...plain, document: { ...plain.document, trackChanges: { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] } } };
  const c = img.classify(tracked, op);
  assert.deepEqual([c.state, c.evidence.reason], ['FAIL_CLOSED', 'insert-image-list-item-anchor-track-mode-unsupported']);
  const pop = imageOp('Intro');
  assert.equal(img.classify(obsOf('<p>Intro</p><p>Body</p>', { images: [] }).primary, pop).state, 'APPLY');
  assert.equal(img.verifyPreservation(pop, obsOf('<p>Intro</p><p>Body</p>', { images: [] }), obsOf('<p>Intro</p><p>Body</p>', { images: [row(pop, 'Intro')] })).ok, true);
});

// ---- insert_section_break on a list item -----------------------------------------------------------

const secOp = (anchor, type = 'nextPage') => sec.plan({ intent: 'insert_section_break', selector: { afterParagraph: anchor }, type }, 0).operation;
const SECTION = (type = 'nextPage') => ({ pageWidth: 11906, pageHeight: 16838, margins: { top: 1417, right: 1417, bottom: 1417, left: 1417 }, columnsCount: 1, columnsSpaces: 708, startPageNumber: null, titlePage: false, evenAndOdd: false, type });
const para = (text, sectionIndex) => ({ kind: 'paragraph', text, sectionIndex });
const list = (items, indexes) => ({ kind: 'list', ordered: true, items: items.map((t, i) => ({ text: t, sectionIndex: indexes[i] })) });
/** a body: Intro | the numbered list | Outro, with the per-paragraph / per-item section indexes and the sections list */
const body = (itemIndexes, introIdx, outroIdx, sections) => ({ blocks: [para('Intro', introIdx), list(['one', 'two', 'three', 'four'], itemIndexes), para('Outro', outroIdx)], document: { sections } });
const S1 = [SECTION('nextPage')];
const S2 = [SECTION('nextPage'), SECTION('nextPage')];

test('insert_section_break on a MIDDLE item: APPLY while the item and the next item share a section; the boundary after the item is SATISFIED; another type is a named refusal', () => {
  const op = secOp('two');
  const before = { primary: body([0, 0, 0, 0], 0, 0, S1) };
  const c = sec.classify(before.primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.anchor, 'two');
  const applied = { primary: body([0, 0, 1, 1], 0, 1, S2) };
  assert.equal(sec.classify(applied.primary, op).state, 'SATISFIED');
  const other = sec.classify(applied.primary, secOp('two', 'continuous'));
  assert.deepEqual([other.state, other.evidence.reason], ['FAIL_CLOSED', 'insert-section-break-anchor-already-closed-with-different-type']);
});

test('insert_section_break on a middle item: verifyPrimitive, verifyPreservation (the list and every block unchanged, one new section), wholeTaskChecks', () => {
  const op = secOp('two');
  const before = { primary: body([0, 0, 0, 0], 0, 0, S1) }; const after = { primary: body([0, 0, 1, 1], 0, 1, S2) };
  const p = sec.verifyPrimitive(op, before, after);
  assert.equal(p.ok, true, JSON.stringify(p.evidence));
  assert.deepEqual([p.evidence.sectionCountIncreased, p.evidence.anchorClosesNewBoundary, p.evidence.nextHasRequestedType], [true, true, true]);
  assert.equal(sec.verifyPreservation(op, before, after).ok, true, JSON.stringify(sec.verifyPreservation(op, before, after).evidence));
  assert.equal(sec.wholeTaskChecks(op, after).every(x => x.ok), true);
});

test('insert_section_break on a middle item RED: the boundary in the wrong place, no new section, the wrong type, a changed list item (the body check SEES list items)', () => {
  const op = secOp('two');
  const before = { primary: body([0, 0, 0, 0], 0, 0, S1) };
  assert.equal(sec.verifyPrimitive(op, before, { primary: body([0, 1, 1, 1], 0, 1, S2) }).ok, false, 'the boundary landed after item one');
  assert.equal(sec.verifyPrimitive(op, before, { primary: body([0, 0, 0, 0], 0, 0, S1) }).ok, false, 'no new section');
  assert.equal(sec.verifyPrimitive(op, before, { primary: body([0, 0, 1, 1], 0, 1, [SECTION('nextPage'), SECTION('continuous')]) }).ok, false, 'the wrong type');
  const changed = { primary: { blocks: [para('Intro', 0), list(['one', 'TWO', 'three', 'four'], [0, 0, 1, 1]), para('Outro', 1)], document: { sections: S2 } } };
  const v = sec.verifyPreservation(op, before, changed);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.bodySame, false);
});

test('insert_section_break on the LAST item: the boundary falls after the list (the next block is in section 1); APPLY, SATISFIED, verify', () => {
  const op = secOp('four');
  const before = { primary: body([0, 0, 0, 0], 0, 0, S1) };
  assert.equal(sec.classify(before.primary, op).state, 'APPLY');
  const after = { primary: body([0, 0, 0, 0], 0, 1, S2) };
  assert.equal(sec.classify(after.primary, op).state, 'SATISFIED');
  assert.equal(sec.verifyPrimitive(op, before, after).ok, true, JSON.stringify(sec.verifyPrimitive(op, before, after).evidence));
  assert.equal(sec.verifyPreservation(op, before, after).ok, true);
  assert.equal(sec.wholeTaskChecks(op, after).every(x => x.ok), true);
});

test('insert_section_break: a list that ENDS the document -- the last item is the last content, the new section is the FINAL one (the tail paragraph is the one named body difference)', () => {
  const op = secOp('four');
  const mk = (idx, secs, tail) => ({ primary: { blocks: [para('Intro', 0), list(['one', 'two', 'three', 'four'], idx), ...(tail ? [{ kind: 'paragraph', text: '' }] : [])], document: { sections: secs } } });
  const before = mk([0, 0, 0, 0], S1, false);
  const c = sec.classify(before.primary, op);
  assert.equal(c.state, 'APPLY');
  assert.equal(c.evidence.appendsTrailingParagraph, true);
  const after = mk([0, 0, 0, 0], S2, true);
  assert.equal(sec.classify(after.primary, op).state, 'SATISFIED');
  assert.equal(sec.verifyPrimitive(op, before, after).ok, true, JSON.stringify(sec.verifyPrimitive(op, before, after).evidence));
  assert.equal(sec.verifyPreservation(op, before, after).ok, true, JSON.stringify(sec.verifyPreservation(op, before, after).evidence));
});

test('insert_section_break: an unreadable item sectionIndex is a named refusal, never an APPLY that a retry could repeat; track mode ON refuses a list-item anchor, named', () => {
  const op = secOp('two');
  const unreadable = { blocks: [para('Intro', 0), list(['one', 'two', 'three', 'four'], [0, null, 0, 0]), para('Outro', 0)], document: { sections: S1 } };
  const c = sec.classify(unreadable, op);
  assert.deepEqual([c.state, c.evidence.reason], ['FAIL_CLOSED', 'insert-section-break-section-index-unreadable']);
  const tracked = { ...body([0, 0, 0, 0], 0, 0, S1), document: { sections: S1, trackChanges: { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] } } };
  const t = sec.classify(tracked, op);
  assert.deepEqual([t.state, t.evidence.reason], ['FAIL_CLOSED', 'insert-section-break-list-item-anchor-track-mode-unsupported']);
});

test('insert_section_break: the resolver — a list item, ambiguous with a paragraph of the same text; resolve carries the item text; regression: a paragraph anchor behaves as before', () => {
  const op = secOp('two');
  const r = sec.resolve(body([0, 0, 0, 0], 0, 0, S1), op.selector);
  assert.equal(r.ok, true);
  assert.equal(r.target.anchorText, 'two');
  assert.deepEqual(sec.preDispatchCheck(op, r.target), { ok: true });
  const dup = { blocks: [para('two', 0), list(['one', 'two'], [0, 0])], document: { sections: S1 } };
  assert.equal(sec.resolve(dup, op.selector).ok, false);
  // a paragraph anchor: the existing three-block shape
  const pop = secOp('Intro');
  const pb = { blocks: [para('Intro', 0), para('Body', 0)], document: { sections: S1 } };
  assert.equal(sec.classify(pb, pop).state, 'APPLY');
  const pa = { blocks: [para('Intro', 0), para('Body', 1)], document: { sections: S2 } };
  assert.equal(sec.classify(pa, pop).state, 'SATISFIED');
  assert.equal(sec.verifyPrimitive(pop, { primary: pb }, { primary: pa }).ok, true);
  assert.equal(sec.verifyPreservation(pop, { primary: pb }, { primary: pa }).ok, true);
});

test('insert_section_break: the next indexed unit after a MIDDLE item is the next ITEM, not the next block (a boundary after the THIRD item is not a boundary after the second)', () => {
  const op = secOp('two');
  const before = { primary: body([0, 0, 0, 0], 0, 0, S1) };
  const wrongPlace = { primary: body([0, 0, 0, 1], 0, 1, S2) };   // the boundary fell after "three": Outro is in section 1, but items two and three share section 0
  assert.equal(sec.classify(wrongPlace.primary, op).state, 'APPLY', 'no boundary right after "two" yet');
  const p = sec.verifyPrimitive(op, before, wrongPlace);
  assert.equal(p.ok, false);
  assert.equal(p.evidence.anchorClosesNewBoundary, false);
});

test('insert_section_break: a MIDDLE item of a list that ENDS the document is not "the last content" -- no trailing paragraph is appended for it, the last item is', () => {
  const endsDoc = idx => ({ blocks: [para('Intro', 0), list(['one', 'two', 'three', 'four'], idx)], document: { sections: idx.includes(1) ? S2 : S1 } });
  const mid = sec.classify(endsDoc([0, 0, 0, 0]), secOp('two'));
  assert.equal(mid.state, 'APPLY');
  assert.equal(mid.evidence.appendsTrailingParagraph, undefined);
  assert.equal(sec.classify(endsDoc([0, 0, 0, 0]), secOp('four')).evidence.appendsTrailingParagraph, true);
  // the verification of a middle item must not take the 'last paragraph' shortcut either: a boundary after the THIRD item is not one after the second, even though it is the final section
  const before = { primary: endsDoc([0, 0, 0, 0]) };
  assert.equal(sec.verifyPrimitive(secOp('two'), before, { primary: endsDoc([0, 0, 0, 1]) }).ok, false);
  assert.equal(sec.verifyPrimitive(secOp('two'), before, { primary: endsDoc([0, 0, 1, 1]) }).ok, true);
});

test('insert_section_break: when no later paragraph/item carries a readable index but content (a table) follows the list, the APPLY names the anchor ITEM text', () => {
  const primary = { blocks: [para('Intro', 0), list(['one', 'two'], [0, 0]), { kind: 'table', rows: [[{ text: 'x' }]] }], document: { sections: S1 } };
  const c = sec.classify(primary, secOp('two'));
  assert.equal(c.state, 'APPLY');
  assert.equal(c.evidence.anchor, 'two');
});
