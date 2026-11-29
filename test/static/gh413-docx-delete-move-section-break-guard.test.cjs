'use strict';

/**
 * GH #413 (P1, ELES HIBA, offline): delete_paragraph/move_paragraph_* against a paragraph (or,
 * GH #390, a list item) that carries its own section's closing sectPr -- the RELEASED delete on the
 * KIADOTT uton CSENDBEN osszevonta a ket szakaszt (LIVE, a maintainer's zz-413 probe on the #382 two-section
 * fixture: APPLIED + L1 PASS + FORCESAVE_CONFIRMED, and the stored document.xml carried one section,
 * not two -- section 0's own orientation/columns/footer gone). Fabricated `normalizeInventory`
 * observations, the SAME convention as test/static/docx-section-break-insert.test.cjs's own `obsOf`
 * (the per-paragraph `sectionIndex` field, GH #313 R2) -- no editor, no VM. The LIVE acceptance is
 * test/live/docx-gh413-delete-boundary-product.live.cjs (not run by the author -- zero runs it).
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const pf = require('../../src/adapters/docx/families/paragraph.cjs');

const A = 'GH413 section0 intro';
const B = 'GH413 section0 closer';
const C = 'GH413 section1 only';
const D = 'GH413 section1 second';

/** One page-setup-shaped section fixture (docx-section-break-insert.test.cjs's own `sec()`). */
function sec(fields = {}) {
  return {
    pageWidth: 11906, pageHeight: 16838,
    margins: { top: 1134, right: 850, bottom: 1134, left: 1701 },
    columnsCount: 1, columnsSpaces: [], startPageNumber: -1,
    type: 'nextPage', titlePage: false, evenAndOdd: false,
    ...fields,
  };
}

/** `idx`, when given, is a { paragraphText: sectionIndex } map -- simulates the driver's per-
 * paragraph `sectionIndex` read, the SAME text-match attach path normalizeInventory uses for every
 * other per-paragraph field (docx-section-break-insert.test.cjs's own `obsOf`). Omitted entirely:
 * every block's sectionIndex stays null (simulates an unreadable/never-measured signal). `sections`
 * omitted entirely: `document` itself stays null (simulates document.sections never having been
 * read at all, not just a single default section).
 */
function obsOf(html, sections, idx) {
  const paragraphs = idx ? Object.entries(idx).map(([text, sectionIndex]) => ({ text, sectionIndex })) : undefined;
  const document = sections ? { sections: sections.map((s, i) => ({ ...s, index: i })) } : undefined;
  return normalizeInventory({ html, ...(document ? { document } : {}), ...(paragraphs ? { paragraphs } : {}) });
}

const TWO_SECTION_HTML = `<p>${A}</p><p>${B}</p><p>${C}</p>`;
const TWO_SECTION_IDX = { [A]: 0, [B]: 0, [C]: 1 };
const TWO_SECTIONS = [sec(), sec({ columnsCount: 2, type: 'continuous' })];

// ---- closesSectionBoundary (unit) ---------------------------------------------------------------

test('closesSectionBoundary: the LAST paragraph of a non-final section -> true (it carries that section\'s sectPr)', () => {
  const primary = obsOf(TWO_SECTION_HTML, TWO_SECTIONS, TWO_SECTION_IDX);
  const closer = primary.blocks.find(b => b.text === B);
  assert.equal(pf.closesSectionBoundary(primary, closer), true);
});

test('closesSectionBoundary NEG: an earlier paragraph in the SAME non-final section -> false (a later block is still section 0)', () => {
  const primary = obsOf(TWO_SECTION_HTML, TWO_SECTIONS, TWO_SECTION_IDX);
  const intro = primary.blocks.find(b => b.text === A);
  assert.equal(pf.closesSectionBoundary(primary, intro), false);
});

test('closesSectionBoundary NEG: a paragraph in the FINAL section -> false even though it is the last readable block (its sectPr lives on w:body)', () => {
  const html = `<p>${A}</p><p>${B}</p><p>${C}</p><p>${D}</p>`;
  const idx = { [A]: 0, [B]: 0, [C]: 1, [D]: 1 };
  const primary = obsOf(html, TWO_SECTIONS, idx);
  const last = primary.blocks.find(b => b.text === D);
  assert.equal(pf.closesSectionBoundary(primary, last), false);
});

test('closesSectionBoundary NEG: a genuinely single-section document -> false regardless of position (nothing to merge into)', () => {
  const primary = obsOf(`<p>${A}</p><p>${B}</p>`, [sec()], { [A]: 0, [B]: 0 });
  assert.equal(pf.closesSectionBoundary(primary, primary.blocks.find(b => b.text === B)), false);
});

test('closesSectionBoundary: unreadable per-paragraph sectionIndex, multi-section document -> true (fail closed, cannot prove safety)', () => {
  const primary = obsOf(TWO_SECTION_HTML, TWO_SECTIONS); // no idx given -> every sectionIndex stays null
  assert.equal(pf.closesSectionBoundary(primary, primary.blocks.find(b => b.text === B)), true);
});

test('closesSectionBoundary: document.sections entirely unread -> true (fail closed, not "nothing to merge into")', () => {
  const primary = obsOf(TWO_SECTION_HTML, undefined, TWO_SECTION_IDX); // document itself stays null
  assert.equal(pf.closesSectionBoundary(primary, primary.blocks.find(b => b.text === B)), true);
});

// ---- classifyDelete (GREEN: the fix; RED on the pre-fix code is the git history / HANDOFF note) --

test('GREEN: classifyDelete FAIL_CLOSED, named, for the section-closing paragraph -- the exact shape of the LIVE finding', () => {
  const op = { intent: 'delete_paragraph', selector: { text: B, before: A, after: C } };
  const c = pf.classifyDelete(obsOf(TWO_SECTION_HTML, TWO_SECTIONS, TWO_SECTION_IDX), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'delete-target-carries-section-break');
});

test('NEG: classifyDelete APPLY for a NON-boundary paragraph in the same multi-section document (unaffected by the guard)', () => {
  const html = `<p>GH413 pre</p><p>${A}</p><p>${B}</p><p>${C}</p>`;
  const idx = { 'GH413 pre': 0, [A]: 0, [B]: 0, [C]: 1 };
  const op = { intent: 'delete_paragraph', selector: { text: A, before: 'GH413 pre', after: B } };
  const c = pf.classifyDelete(obsOf(html, TWO_SECTIONS, idx), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('NEG: classifyDelete APPLY for a plain single-section document (the common case, unaffected by the guard)', () => {
  const html = `<p>${A}</p><p>${B}</p><p>${C}</p>`;
  const op = { intent: 'delete_paragraph', selector: { text: B, before: A, after: C } };
  const c = pf.classifyDelete(obsOf(html, [sec()], { [A]: 0, [B]: 0, [C]: 0 }), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

test('GH #390: classifyDelete FAIL_CLOSED, named, when the section-closing unit is a LIST ITEM, not a plain paragraph', () => {
  const ITEM = 'GH413 section0 list closer';
  const html = `<p>${A}</p><ul><li>${ITEM}</li><li>GH413 item two</li></ul><p>${C}</p>`;
  const idx = { [A]: 0, [ITEM]: 0, 'GH413 item two': 0, [C]: 1 };
  const primary = obsOf(html, TWO_SECTIONS, idx);
  const op = { intent: 'delete_paragraph', selector: { text: 'GH413 item two', before: ITEM, after: C } };
  const c = pf.classifyDelete(primary, op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'delete-target-carries-section-break');
});

// ---- classifyMove --------------------------------------------------------------------------------

test('GREEN: classifyMove FAIL_CLOSED, named, when the SOURCE carries a section-closing sectPr', () => {
  const html = `${TWO_SECTION_HTML}<p>GH413 dest</p>`;
  const idx = { ...TWO_SECTION_IDX, 'GH413 dest': 1 };
  const op = { intent: 'move_paragraph_after', selector: { text: B }, destinationSelector: { text: 'GH413 dest' } };
  const c = pf.classify(obsOf(html, TWO_SECTIONS, idx), op);
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'move-source-carries-section-break');
});

test('NEG: classifyMove unaffected (APPLY) when the source is a non-boundary paragraph', () => {
  const html = `<p>GH413 pre</p>${TWO_SECTION_HTML}<p>GH413 dest</p>`;
  const idx = { 'GH413 pre': 0, ...TWO_SECTION_IDX, 'GH413 dest': 1 };
  const op = { intent: 'move_paragraph_after', selector: { text: A }, destinationSelector: { text: 'GH413 dest' } };
  const c = pf.classify(obsOf(html, TWO_SECTIONS, idx), op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
});

// ---- verifyPrimitive / L1 defense in depth (sectionsStructuralCensus) --------------------------

test('GREEN L1: verifyDelete ok:false when the section structure differs before/after, even though the text-level surviving-context proof holds', () => {
  const op = { intent: 'delete_paragraph', selector: { text: B, before: A, after: C } };
  const before = { primary: obsOf(TWO_SECTION_HTML, TWO_SECTIONS, TWO_SECTION_IDX) };
  // the after-state the bug produced: B is gone, A and C are adjacent (surviving context HOLDS),
  // but the document now carries only ONE section (the merge the guard above exists to prevent).
  const after = { primary: obsOf(`<p>${A}</p><p>${C}</p>`, [TWO_SECTIONS[0]], { [A]: 0, [C]: 0 }) };
  const v = pf.verifyPrimitive(op, before, after);
  assert.equal(v.evidence.survivingContext.adjacent, true, 'the text-level proof alone would have said PASS');
  assert.equal(v.evidence.sectionsUnchanged, false);
  assert.equal(v.ok, false, JSON.stringify(v));
});

test('NEG L1: verifyDelete ok:true when nothing about the section structure changed', () => {
  const html = `<p>GH413 pre</p>${TWO_SECTION_HTML}`;
  const idx = { 'GH413 pre': 0, ...TWO_SECTION_IDX };
  const op = { intent: 'delete_paragraph', selector: { text: A, before: 'GH413 pre', after: B } };
  const before = { primary: obsOf(html, TWO_SECTIONS, idx) };
  const after = { primary: obsOf(`<p>GH413 pre</p><p>${B}</p><p>${C}</p>`, TWO_SECTIONS, { 'GH413 pre': 0, [B]: 0, [C]: 1 }) };
  const v = pf.verifyPrimitive(op, before, after);
  assert.equal(v.evidence.sectionsUnchanged, true, JSON.stringify(v));
  assert.equal(v.ok, true, JSON.stringify(v));
});

// ---- sectionsStructuralCensus (unit) -------------------------------------------------------------

test('sectionsStructuralCensus: null when document.sections is entirely unread (never a vacuous [] standing in for it)', () => {
  assert.equal(pf.sectionsStructuralCensus(obsOf(TWO_SECTION_HTML, undefined, TWO_SECTION_IDX)), null);
});

test('sectionsStructuralCensus: titlePage/evenAndOdd are NOT part of the census (Word /3 Bridge noise would otherwise fail this check on unrelated grounds)', () => {
  const primary = obsOf(TWO_SECTION_HTML, TWO_SECTIONS, TWO_SECTION_IDX);
  const census = pf.sectionsStructuralCensus(primary);
  for (const s of census) assert.deepEqual(Object.keys(s).sort(), ['columnsCount', 'columnsSpaces', 'footer', 'header', 'margins', 'pageHeight', 'pageWidth', 'startPageNumber', 'type']);
});
