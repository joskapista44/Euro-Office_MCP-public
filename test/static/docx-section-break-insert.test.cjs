'use strict';

/**
 * GH #313 (write side, offline): the `insert_section_break` family
 * (src/adapters/docx/families/section-break-insert.cjs). plan/classify/resolve/verify against
 * fabricated `normalizeInventory` observations -- no editor, no VM. The commandBody string itself
 * is covered by its own LIVE probe (test/live/docx-gh313-section-break-probe.live.cjs), not here.
 *
 * R2 review correction (internal tracker/#ref, mini-probe PASS): classify/L1/wholeTaskChecks are
 * now anchor-specific, using the per-paragraph `sectionIndex` field (value-based GetPrevious()-
 * chain length, docx-driver.cjs's sectionIndexOf) that inventory.cjs attaches to every
 * paragraph/heading block. `obsOf`'s third argument simulates it: a { text: sectionIndex } map,
 * turned into the `payload.paragraphs` entries attachProperties() text-matches against -- the SAME
 * mechanism the real driver read uses, just fabricated here instead of VM-executed.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const sbi = require('../../src/adapters/docx/families/section-break-insert.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

const ANCHOR = 'GH313 anchor';
const SIBLING = 'GH313 sibling';
const OTHER = 'GH313 other';

/** One page-setup-shaped section fixture, every field defaulted so a test only states what it cares about. */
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
 * paragraph `sectionIndex` read via the SAME text-match attach path normalizeInventory uses for
 * every other per-paragraph field. Omitted entirely: every block's sectionIndex stays null
 * (simulates an unreadable/never-measured signal). */
function obsOf(html, sections, idx) {
  const paragraphs = idx ? Object.entries(idx).map(([text, sectionIndex]) => ({ text, sectionIndex })) : undefined;
  return { primary: normalizeInventory({ html, document: { sections: sections.map((s, i) => ({ ...s, index: i })) }, ...(paragraphs ? { paragraphs } : {}) }) };
}

const noBreak = () => `<p>${OTHER}</p><p>${ANCHOR}</p><p>${SIBLING}</p>`;

// ---- plan -----------------------------------------------------------------------------------------

test('plan: accepts { afterParagraph } + a measured type', () => {
  for (const t of ['nextPage', 'continuous']) {
    const p = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: t }, 0);
    assert.equal(p.ok, true, p.detail);
    assert.equal(p.operation.preservationMode, 'PRIMITIVE_INTEGRAL');
    assert.equal(p.operation.sectionType, t);
  }
});

test('plan: refuses a wrong-shaped selector and an unmeasured/missing type', () => {
  assert.equal(sbi.plan({ intent: 'insert_section_break', selector: {}, type: 'nextPage' }, 0).ok, false);
  assert.equal(sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: '' }, type: 'nextPage' }, 0).ok, false);
  assert.equal(sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR, extra: 1 }, type: 'nextPage' }, 0).ok, false);
  for (const bad of [undefined, '', 'nextColumn', 'EVENPAGE', 'NEXTPAGE']) {
    assert.equal(sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: bad }, 0).ok, false, `type=${bad}`);
  }
});

// ---- classify / resolve ----------------------------------------------------------------------------

test('classify: APPLY when the anchor does not yet close a section boundary (its sectionIndex matches what follows)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 0 };
  const c = sbi.classify(obsOf(noBreak(), [sec()], idx).primary, op);
  assert.equal(c.state, 'APPLY');
});

test('classify: APPLY, GH #488 U2 -- the anchor is the document\'s own LAST paragraph (final section): the trailing-paragraph technique applies, named in the evidence', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0 }; // ANCHOR is the document's own last paragraph -- nothing follows it at all
  const c = sbi.classify(obsOf(`<p>${OTHER}</p><p>${ANCHOR}</p>`, [sec()], idx).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
  assert.equal(c.evidence.appendsTrailingParagraph, true);
});

test('classify: SATISFIED (idempotent retry) -- the LAST-paragraph anchor already closes the second-to-last section and the final section carries the requested type', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0 }; // an appended empty tail would carry no sectionIndex (REAL-SHAPE tests below add it)
  const c = sbi.classify(obsOf(`<p>${OTHER}</p><p>${ANCHOR}</p>`, [sec(), sec({ type: 'continuous' })], idx).primary, op);
  assert.equal(c.state, 'SATISFIED', JSON.stringify(c.evidence));
});

test('classify: FAIL_CLOSED, named -- the LAST-paragraph anchor already closes a boundary, but the final section has a DIFFERENT type (no second append)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0 };
  const c = sbi.classify(obsOf(`<p>${OTHER}</p><p>${ANCHOR}</p>`, [sec(), sec({ type: 'nextPage' })], idx).primary, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'insert-section-break-anchor-already-closed-with-different-type');
});

test('classify: FAIL_CLOSED, named -- the LAST-paragraph anchor sits in neither of the last two sections (inconsistent read), never guessed', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0 };
  const c = sbi.classify(obsOf(`<p>${OTHER}</p><p>${ANCHOR}</p>`, [sec(), sec(), sec()], idx).primary, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'insert-section-break-last-anchor-section-index-inconsistent');
});

test('classify: APPLY (unchanged) when the anchor is NOT the last block, but no LATER block has a readable sectionIndex -- a separate, pre-existing ambiguity GH #414 does not touch', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0 }; // SIBLING exists in the body (noBreak()) but gets NO sectionIndex entry
  const c = sbi.classify(obsOf(noBreak(), [sec()], idx).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
});

test('classify: FAIL_CLOSED (neither SATISFIED nor APPLY) when the anchor sectionIndex is unreadable', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const c = sbi.classify(obsOf(noBreak(), [sec()]).primary, op); // no idx given -> sectionIndex stays null everywhere
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'insert-section-break-section-index-unreadable');
});

test('classify: SATISFIED -- the anchor already closes a section boundary, and the next section already carries the requested type', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 };
  const c = sbi.classify(obsOf(noBreak(), [sec(), sec({ type: 'continuous' })], idx).primary, op);
  assert.equal(c.state, 'SATISFIED', JSON.stringify(c.evidence));
  assert.equal(c.evidence.sectionIndex, 1);
});

test('classify: FAIL_CLOSED, named -- the anchor already closes a section boundary, but with a DIFFERENT type (never silently re-applied or accepted)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 };
  const c = sbi.classify(obsOf(noBreak(), [sec(), sec({ type: 'nextPage' })], idx).primary, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'insert-section-break-anchor-already-closed-with-different-type');
  assert.equal(c.evidence.nextSectionType, 'nextPage');
});

test('classify: FAIL_CLOSED when the anchor is missing or ambiguous, never guessed', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: 'nowhere' }, type: 'nextPage' }, 0).operation;
  assert.equal(sbi.classify(obsOf(noBreak(), [sec()]).primary, op).state, 'FAIL_CLOSED');
  const dup = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  assert.equal(sbi.classify(obsOf(`<p>${ANCHOR}</p><p>${ANCHOR}</p>`, [sec()]).primary, dup).state, 'FAIL_CLOSED');
});

test('resolve / preDispatchCheck: round-trip through the real planOperations pipeline', () => {
  const planned = planOperations({ steps: [{ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }] });
  assert.equal(planned.ok, true, planned.detail);
  const op = planned.operations[0];
  const r = sbi.resolve(obsOf(noBreak(), [sec()]).primary, op.selector);
  assert.equal(r.ok, true);
  assert.equal(r.target.anchorText, ANCHOR);
  assert.equal(sbi.preDispatchCheck(op, r.target).ok, true);
  assert.equal(sbi.preDispatchCheck(op, { kind: 'insert_section_break_anchor', anchorText: 'wrong' }).ok, false);
});

// ---- verifyPrimitive (L1) ---------------------------------------------------------------------------

test('verifyPrimitive: ok when the anchor closes a boundary exactly one past its own index, AND that section carries the requested type', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const before = obsOf(noBreak(), [sec()], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 0 });
  const after = obsOf(noBreak(), [sec(), sec({ type: 'continuous' })], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 });
  const good = sbi.verifyPrimitive(op, before, after);
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
});

test('verifyPrimitive: the semantic-trap regression -- type set on an EXISTING (non-final) section, not the final one -- must FAIL', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const before = obsOf(noBreak(), [sec()], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 0 });
  // the type landed on sections[0] (the anchor's OWN, pre-existing section) instead of sections[1]
  // (the new one, which stays at its inherited default 'nextPage')
  const after = obsOf(noBreak(), [sec({ type: 'continuous' }), sec({ type: 'nextPage' })], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 });
  const trapped = sbi.verifyPrimitive(op, before, after);
  assert.equal(trapped.ok, false, 'type set on the wrong (non-final) section must not verify as ok');
});

test('verifyPrimitive: no new section at all -- FAILS', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const before = obsOf(noBreak(), [sec()], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 0 });
  assert.equal(sbi.verifyPrimitive(op, before, before).ok, false);
});

test('verifyPrimitive: anchor NOT in the last pre-existing section -- verified via the NEXT paragraph, not "the last section" (v2 known limitation, now fixed)', () => {
  const MID = 'GH313 mid';
  const TAIL = 'GH313 tail';
  const html = `<p>${OTHER}</p><p>${ANCHOR}</p><p>${MID}</p><p>${SIBLING}</p><p>${TAIL}</p>`;
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  // before: 3 pre-existing sections (0,1,2); the anchor sits in section 0, which is followed by
  // sections 1 and 2 -- i.e. NOT the last section.
  const before = obsOf(html, [sec({ columnsCount: 1 }), sec({ columnsCount: 2 }), sec({ columnsCount: 4 })],
    { [OTHER]: 0, [ANCHOR]: 0, [MID]: 0, [SIBLING]: 1, [TAIL]: 2 });
  // after: a NEW section (continuous) inserted right after the anchor; MID now belongs to it;
  // everything that used to be section 1/2 shifts to 2/3.
  const after = obsOf(html, [sec({ columnsCount: 1 }), sec({ columnsCount: 1, type: 'continuous' }), sec({ columnsCount: 2 }), sec({ columnsCount: 4 })],
    { [OTHER]: 0, [ANCHOR]: 0, [MID]: 1, [SIBLING]: 2, [TAIL]: 3 });
  const good = sbi.verifyPrimitive(op, before, after);
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
});

// ---- verifyPreservation (L3) ------------------------------------------------------------------------
// UNCHANGED since the R1 review (zero confirmed, #ref): position-agnostic, no sectionIndex needed.

test('verifyPreservation: single pre-existing section -- body unchanged, exactly one new section appended, reproduces before when removed', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const before = obsOf(noBreak(), [sec({ columnsCount: 1, type: 'continuous' })]);
  const after = obsOf(noBreak(), [sec({ columnsCount: 1, type: 'continuous' }), sec({ columnsCount: 1, type: 'nextPage' })]);
  const good = sbi.verifyPreservation(op, before, after);
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
  assert.equal(good.evidence.newSectionIndex, 1);
});

test('verifyPreservation: FAILS if the body text/order changed (a section break must add no visible block)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const before = obsOf(noBreak(), [sec()]);
  const after = obsOf(`<p>${OTHER} CHANGED</p><p>${ANCHOR}</p><p>${SIBLING}</p>`, [sec(), sec({ type: 'nextPage' })]);
  assert.equal(sbi.verifyPreservation(op, before, after).ok, false);
});

test('verifyPreservation: FAILS if a PRE-EXISTING section\'s own fields changed as a side effect', () => {
  // the pre-existing section uses a non-default type/columns combo so it cannot be confused
  // with the newly-inserted one (which legitimately carries the op's requested type).
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const before = obsOf(noBreak(), [sec({ columnsCount: 1, type: 'continuous' })]);
  // index0 = the pre-existing section, corrupted (columns silently 1 -> 3); index1 = the real
  // new section (requested type, but SAME columns as before -- so it can't masquerade as "before").
  const after = obsOf(noBreak(), [sec({ columnsCount: 3, type: 'continuous' }), sec({ columnsCount: 1, type: 'nextPage' })]);
  assert.equal(sbi.verifyPreservation(op, before, after).ok, false);
});

test('verifyPreservation: position-agnostic -- the new section can land anywhere in the after-list, not only at the end', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const before = obsOf(noBreak(), [sec({ columnsCount: 1 }), sec({ columnsCount: 4, startPageNumber: 9 })]);
  // the new section lands BETWEEN the two pre-existing ones, not at the end
  const after = obsOf(noBreak(), [sec({ columnsCount: 1 }), sec({ columnsCount: 2, type: 'continuous' }), sec({ columnsCount: 4, startPageNumber: 9 })]);
  const good = sbi.verifyPreservation(op, before, after);
  assert.equal(good.ok, true, JSON.stringify(good.evidence));
  assert.equal(good.evidence.newSectionIndex, 1);
});

test('verifyPreservation: FAILS if a later, untouched section\'s own fields changed too (not just the one new insertion)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const before = obsOf(noBreak(), [sec({ columnsCount: 1 }), sec({ columnsCount: 4 })]);
  const after = obsOf(noBreak(), [sec({ columnsCount: 1 }), sec({ columnsCount: 2, type: 'continuous' }), sec({ columnsCount: 2 })]); // last section's columns silently changed 4 -> 2
  assert.equal(sbi.verifyPreservation(op, before, after).ok, false);
});

test('verifyPreservation: FAILS if the section count did not increase by exactly one', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const before = obsOf(noBreak(), [sec()]);
  assert.equal(sbi.verifyPreservation(op, before, before).ok, false, 'no new section');
  const twoNew = obsOf(noBreak(), [sec(), sec({ type: 'nextPage' }), sec({ type: 'continuous' })]);
  assert.equal(sbi.verifyPreservation(op, before, twoNew).ok, false, 'two new sections');
});

// ---- wholeTaskChecks (L2) ---------------------------------------------------------------------------

test('wholeTaskChecks: one named check, true only when the section right after the anchor carries the requested type', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'continuous' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 };
  const pass = sbi.wholeTaskChecks(op, obsOf(noBreak(), [sec(), sec({ type: 'continuous' })], idx));
  assert.equal(pass.length, 1);
  assert.equal(pass[0].ok, true);
  // the anchor does not close any boundary here (sectionIndex matches what follows) -- no section
  // "right after" the anchor can be identified, so the check must be false
  const fail = sbi.wholeTaskChecks(op, obsOf(noBreak(), [sec()], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 0 }));
  assert.equal(fail[0].ok, false);
});

test('producedText: a section break is not a text unit a later step can ref', () => {
  assert.equal(sbi.producedText({}), null);
});

// ---- GH #488 U2: the LAST-paragraph anchor -- verify + the command string ---------------------------

const LASTHTML = `<p>${OTHER}</p><p>${ANCHOR}</p>`;
const lastOp = type => sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type }, 0).operation;
const IDX_LAST = { [OTHER]: 0, [ANCHOR]: 0 };

test('verifyPrimitive (last anchor): ok -- section count +1, the anchor closes the second-to-last section, the FINAL section carries the requested type (no empty tail block in this synthetic after-state; the REAL-SHAPE tests below add it)', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(LASTHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST);
  const v = sbi.verifyPrimitive(lastOp('continuous'), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('verifyPrimitive (last anchor) NEG: the final section has the WRONG type -- FAILS', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(LASTHTML, [sec(), sec({ type: 'nextPage' })], IDX_LAST);
  assert.equal(sbi.verifyPrimitive(lastOp('continuous'), before, after).ok, false);
});

test('verifyPrimitive (last anchor) NEG: no new section -- FAILS', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(LASTHTML, [sec()], IDX_LAST);
  assert.equal(sbi.verifyPrimitive(lastOp('nextPage'), before, after).ok, false);
});

test('verifyPrimitive (last anchor) NEG: the new section landed somewhere else (anchor not in the second-to-last section) -- FAILS', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(LASTHTML, [sec(), sec(), sec()], IDX_LAST);
  assert.equal(sbi.verifyPrimitive(lastOp('nextPage'), before, after).ok, false);
});

test('verifyPreservation (last anchor): ok -- body blocks unchanged (this synthetic after-state has no tail block; the REAL-SHAPE tests below carry the empty tail) and exactly one new section appeared', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(LASTHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST);
  const v = sbi.verifyPreservation(lastOp('continuous'), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('wholeTaskChecks (last anchor): true when the FINAL section carries the requested type; false when it does not', () => {
  const good = obsOf(LASTHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST);
  assert.equal(sbi.wholeTaskChecks(lastOp('continuous'), good)[0].ok, true);
  const bad = obsOf(LASTHTML, [sec(), sec({ type: 'nextPage' })], IDX_LAST);
  assert.equal(sbi.wholeTaskChecks(lastOp('continuous'), bad)[0].ok, false);
});

function fakeDoc({ trailing = 0 } = {}) {
  const log = [];
  const secs = [{ id: 0 }];
  const mkPara = text => {
    const self = { _text: text, _sec: null };
    self.GetClassType = () => 'paragraph';
    self.GetText = () => `${self._text}\r\n`;
    self.GetSection = () => self._sec || secs[0];
    self.AddText = t => { self._text = t; };
    return self;
  };
  const other = mkPara(OTHER); const anchor = mkPara(ANCHOR);
  const content = [other, anchor];
  for (let i = 0; i < trailing; i += 1) content.push(mkPara(''));
  const setTypes = [];
  const doc = {
    GetElementsCount: () => content.length,
    GetElement: i => (i < 0 || i >= content.length ? null : content[i]),
    Push: p => { log.push('push'); content.push(p); },
    AddElement: (i, p) => { log.push('add'); content.splice(i, 0, p); },
    CreateSection: a => {
      log.push('createSection');
      const ns = { id: secs.length, SetType: t => { setTypes.push(t); } };
      secs.push(ns);
      const at = content.indexOf(a);
      for (let j = at + 1; j < content.length; j += 1) content[j]._sec = ns;
      return ns;
    },
  };
  return { ctx: { Api: { GetDocument: () => doc, CreateParagraph: () => mkPara('') } }, log, setTypes, content };
}
const runBody = (ctx, body) => vm.runInNewContext(`(function(){ ${body} })()`, ctx);

test('commandBody: the anchor is the LAST body element -- an EMPTY paragraph is appended FIRST, then CreateSection(anchor), then the type lands on the NEW tail section', () => {
  const meta = { family: 'section-break-insert', action: 'insert', anchorText: ANCHOR, sectionType: 'continuous' };
  const body = sbi.commandBody(meta);
  assert.doesNotThrow(() => new vm.Script(`(function(){ ${body} })`));
  const f = fakeDoc();
  runBody(f.ctx, body);
  assert.deepEqual(f.log.filter(x => x !== 'add'), ['push', 'createSection'].filter(x => f.log.includes(x)));
  assert.ok(f.log.indexOf('push') >= 0 || f.log.indexOf('add') >= 0, 'the tail was appended');
  assert.ok(Math.max(f.log.indexOf('push'), f.log.indexOf('add')) < f.log.indexOf('createSection'), 'append BEFORE CreateSection');
  assert.equal(f.content.length, 3);
  assert.equal(f.content[2]._text, '', 'the appended paragraph is EMPTY');
  assert.deepEqual(f.setTypes, ['continuous']);
});

test('commandBody: the anchor is NOT the last body element (a trailing paragraph already follows) -- nothing is appended', () => {
  const meta = { family: 'section-break-insert', action: 'insert', anchorText: ANCHOR, sectionType: 'nextPage' };
  const f = fakeDoc({ trailing: 1 });
  runBody(f.ctx, sbi.commandBody(meta));
  assert.deepEqual(f.log, ['createSection']);
  assert.equal(f.content.length, 3);
  assert.deepEqual(f.setTypes, ['nextPage']);
});

// ---- GH #488 U2 review-fix: the REAL after-shape -- the appended EMPTY tail IS an html block (parseBlocks pushes an empty <p>) ----
// LIVE (prod /10, gh313 ROUND7): the earlier model said the empty tail is invisible to the inventory; it is NOT -- payload.paragraphs
// skips it (so it has no sectionIndex), but the HTML projection keeps an empty paragraph block. Every state below carries it.

const TAILHTML = `<p>${OTHER}</p><p>${ANCHOR}</p><p></p>`;

test('REAL SHAPE classify: SATISFIED -- the anchor is the last CONTENT block (an empty tail follows), the final section carries the requested type', () => {
  const op = lastOp('continuous');
  const c = sbi.classify(obsOf(TAILHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST).primary, op);
  assert.equal(c.state, 'SATISFIED', JSON.stringify(c.evidence));
});

test('REAL SHAPE classify: APPLY -- an existing empty tail already follows the last content block, final section: no second append is announced as needed', () => {
  const c = sbi.classify(obsOf(TAILHTML, [sec()], IDX_LAST).primary, lastOp('nextPage'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
});

test('REAL SHAPE verifyPrimitive: ok -- the empty tail block carries no sectionIndex, the sections list decides', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(TAILHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST);
  const v = sbi.verifyPrimitive(lastOp('continuous'), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('REAL SHAPE verifyPrimitive NEG: the empty tail is there but the final section has the WRONG type -- FAILS', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(TAILHTML, [sec(), sec({ type: 'nextPage' })], IDX_LAST);
  assert.equal(sbi.verifyPrimitive(lastOp('continuous'), before, after).ok, false);
});

test('REAL SHAPE verifyPreservation: ok -- the appended EMPTY tail block is the ONE named difference for a last-content-block anchor', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(TAILHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST);
  const v = sbi.verifyPreservation(lastOp('continuous'), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('REAL SHAPE verifyPreservation NEG: an extra NON-empty block after the anchor is still a body change -- FAILS', () => {
  const before = obsOf(LASTHTML, [sec()], IDX_LAST);
  const after = obsOf(`${LASTHTML}<p>stray text</p>`, [sec(), sec({ type: 'continuous' })], { ...IDX_LAST, 'stray text': 1 });
  assert.equal(sbi.verifyPreservation(lastOp('continuous'), before, after).ok, false);
});

test('REAL SHAPE verifyPreservation NEG: for a NON-last anchor an appended empty block at the END is NOT tolerated (the allowance is only for the last-content-block shape)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const before = obsOf(noBreak(), [sec()], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 0 });
  const after = obsOf(`${noBreak()}<p></p>`, [sec(), sec()], { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 });
  assert.equal(sbi.verifyPreservation(op, before, after).ok, false);
});

test('REAL SHAPE wholeTaskChecks: true with the empty tail block present; false when the final section type is wrong', () => {
  const good = obsOf(TAILHTML, [sec(), sec({ type: 'continuous' })], IDX_LAST);
  assert.equal(sbi.wholeTaskChecks(lastOp('continuous'), good)[0].ok, true);
  const bad = obsOf(TAILHTML, [sec(), sec({ type: 'nextPage' })], IDX_LAST);
  assert.equal(sbi.wholeTaskChecks(lastOp('continuous'), bad)[0].ok, false);
});

// ---- GH #488 U2 v3: the HTML projection serialises the document's LAST paragraph's border style with different keys (LIVE, prod /10, the L3 diagnostic) ----
// BEFORE (the anchor is the last paragraph) vs AFTER (it no longer is): border-left|top|right|bottom:none  <->  mso-border-left|top|right|bottom-alt:none. A SERIALISATION artefact,
// not a formatting change -- the L3 body comparison must not call it a body change, for the anchor of a last-content-block insert ONLY; a real border change must still fail.
const LAST_STYLE = 'margin-top:0pt;margin-bottom:10pt;border:none;border-left:none;border-top:none;border-right:none;border-bottom:none;mso-border-between:none';
const ALT_STYLE = 'margin-top:0pt;margin-bottom:10pt;border:none;mso-border-left-alt:none;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none';
const styled = (style, text) => `<p style="${style}">${text}</p>`;
const beforeLive = () => obsOf2(`${styled(ALT_STYLE, OTHER)}${styled(LAST_STYLE, ANCHOR)}`, [sec()], IDX_LAST);
const afterLive = (anchorStyle = ALT_STYLE, type = 'continuous') => obsOf2(`${styled(ALT_STYLE, OTHER)}${styled(anchorStyle, ANCHOR)}${styled(LAST_STYLE, '')}`, [sec(), sec({ type })], IDX_LAST);
function obsOf2(html, sections, idx) { return obsOf(html, sections, idx); }

test('LIVE STRINGS L3: the anchor\'s last-paragraph border serialisation moving to the mso-border-*-alt form is NOT a body change (the REAL before / after strings)', () => {
  const v = sbi.verifyPreservation(lastOp('continuous'), beforeLive(), afterLive());
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('LIVE STRINGS L3 NEG: a REAL border change on the anchor (single instead of none) still FAILS', () => {
  const real = 'margin-top:0pt;margin-bottom:10pt;border:none;mso-border-left-alt:single;mso-border-top-alt:none;mso-border-right-alt:none;mso-border-bottom-alt:none;mso-border-between:none';
  assert.equal(sbi.verifyPreservation(lastOp('continuous'), beforeLive(), afterLive(real)).ok, false);
});

test('LIVE STRINGS L3 NEG: a non-border style change on the anchor still FAILS (only the border-none serialisation is equated)', () => {
  const other = ALT_STYLE.replace('margin-bottom:10pt', 'margin-bottom:20pt');
  assert.equal(sbi.verifyPreservation(lastOp('continuous'), beforeLive(), afterLive(other)).ok, false);
});

test('LIVE STRINGS L3 NEG: a DIFFERENT (non-anchor) block whose style differs the same way still FAILS -- the allowance is for the anchor only', () => {
  const before = obsOf2(`${styled(LAST_STYLE, OTHER)}${styled(LAST_STYLE, ANCHOR)}`, [sec()], IDX_LAST);
  assert.equal(sbi.verifyPreservation(lastOp('continuous'), before, afterLive()).ok, false);
});

test('LIVE STRINGS L3 NEG: for a NON-last anchor the border-serialisation difference is NOT equated (the allowance is only for the last-content-block shape)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextPage' }, 0).operation;
  const before = obsOf2(`${styled(LAST_STYLE, ANCHOR)}${styled(ALT_STYLE, SIBLING)}`, [sec()], { [ANCHOR]: 0, [SIBLING]: 0 });
  const after = obsOf2(`${styled(ALT_STYLE, ANCHOR)}${styled(ALT_STYLE, SIBLING)}`, [sec(), sec()], { [ANCHOR]: 0, [SIBLING]: 1 });
  assert.equal(sbi.verifyPreservation(op, before, after).ok, false);
});

test('LIVE STRINGS L3 NEG: a REAL border present BEFORE (last-paragraph serialisation, solid) and gone AFTER (none) still FAILS -- only `none` is equated', () => {
  const realBefore = LAST_STYLE.replace('border-left:none', 'border-left:solid');
  const before = obsOf2(`${styled(ALT_STYLE, OTHER)}${styled(realBefore, ANCHOR)}`, [sec()], IDX_LAST);
  assert.equal(sbi.verifyPreservation(lastOp('continuous'), before, afterLive()).ok, false);
});

// ---- GH #455 U2: evenPage / oddPage (LIVE-measured by the u455u1 probe: CreateSection + SetType on the NEW section stores the type) ----

test('GH #455 U2: plan accepts evenPage and oddPage, still refuses the unmeasured ones (nextColumn)', () => {
  for (const t of ['evenPage', 'oddPage']) {
    const p = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: t }, 0);
    assert.equal(p.ok, true, p.detail);
    assert.equal(p.operation.sectionType, t);
  }
  assert.equal(sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'nextColumn' }, 0).ok, false);
  assert.deepEqual([...sbi.TYPES], ['nextPage', 'continuous', 'evenPage', 'oddPage']);
});

test('GH #455 U2: the published input schema enum matches the family TYPES exactly', () => {
  const { DOCX_STEP_SCHEMAS_ALL } = require('../../src/server/docx-write-tools.cjs');
  assert.deepEqual([...DOCX_STEP_SCHEMAS_ALL.insert_section_break.properties.type.enum], [...sbi.TYPES]);
});

test('GH #455 U2: classify/verify treat evenPage like any other type (SATISFIED when the next section already carries it, FAIL_CLOSED on a different one)', () => {
  const op = sbi.plan({ intent: 'insert_section_break', selector: { afterParagraph: ANCHOR }, type: 'evenPage' }, 0).operation;
  const idx = { [OTHER]: 0, [ANCHOR]: 0, [SIBLING]: 1 };
  const html = `<p>${OTHER}</p><p>${ANCHOR}</p><p>${SIBLING}</p>`;
  assert.equal(sbi.classify(obsOf(html, [sec(), sec({ type: 'evenPage' })], idx).primary, op).state, 'SATISFIED');
  assert.equal(sbi.classify(obsOf(html, [sec(), sec({ type: 'oddPage' })], idx).primary, op).state, 'FAIL_CLOSED');
});
