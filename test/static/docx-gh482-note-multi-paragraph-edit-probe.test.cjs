'use strict';

/**
 * GH #482 U2 (an internal branch): offline-only checks
 * on test/live/docx-gh482-note-multi-paragraph-edit-probe.live.cjs -- the harness itself needs a
 * real DS session and is NOT run here. Coverage: the module loads cleanly (node --check
 * equivalent), the raw callCommand bodies parse as valid JS (vm.Script syntax check -- they only
 * ever run inside the DS Builder sandbox, never here), and the ONE pure, offline-testable helper
 * this harness adds (`noteParagraphFormats`, reading bold/italic straight off the SAVED XML --
 * the save+reopen half of every round's own claim).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh482-note-multi-paragraph-edit-probe.live.cjs';
const H377 = '../live/docx-gh377-note-edit-delete-probe.live.cjs';
const skip = needsPrivate(
  'test/live/docx-gh482-note-multi-paragraph-edit-probe.live.cjs',
  'test/live/docx-gh377-note-edit-delete-probe.live.cjs',
);

test('the harness module loads cleanly -- every require it makes resolves (node --check equivalent)', { skip }, () => {
  assert.doesNotThrow(() => require(HARNESS));
});

test('the harness exports the full set of pure helpers + fixture literals it promises (no silent rename)', { skip }, () => {
  const h = require(HARNESS);
  for (const k of ['main', 'setupBody', 'READ_NOTES_RICH_BODY', 'editNoteMultiParagraphCommandBody', 'storedFor', 'noteParagraphFormats',
    'P_ANCHOR_GROW', 'P_ANCHOR_SHRINK', 'P_ANCHOR_SAME', 'P_ANCHOR_MIXED', 'P_ANCHOR_WITNESS_FN', 'P_ANCHOR_WITNESS_EN',
    'GROW_P1', 'GROW_P2', 'SHRINK_P1', 'SHRINK_P2', 'SAME_P1', 'SAME_P2', 'MIXED_BOLD_RUN', 'MIXED_PLAIN_RUN',
    'WITNESS_FN_TEXT', 'WITNESS_EN_TEXT', 'GROW_NEW', 'SHRINK_NEW', 'SAME_NEW', 'MIXED_NEW']) {
    assert.ok(Object.prototype.hasOwnProperty.call(h, k), `missing export: ${k}`);
  }
});

test('the harness reuses GH #377\'s exported noteContentIds/noteRefIds/noteContentText/orphanIds -- never reimplements them', { skip }, () => {
  const h377 = require(H377);
  for (const k of ['noteContentIds', 'noteRefIds', 'noteContentText', 'orphanIds']) {
    assert.equal(typeof h377[k], 'function', `GH#377 must still export ${k} for this harness to reuse`);
  }
});

// ---- fixture literals: no collisions (the SAME no-collision discipline every sibling probe uses) ----

test('the 6 anchor literals + the 4 fixture-text families are pairwise distinct', { skip }, () => {
  const h = require(HARNESS);
  const all = [
    h.P_ANCHOR_GROW, h.P_ANCHOR_SHRINK, h.P_ANCHOR_SAME, h.P_ANCHOR_MIXED, h.P_ANCHOR_WITNESS_FN, h.P_ANCHOR_WITNESS_EN,
    h.GROW_P1, h.GROW_P2, h.SHRINK_P1, h.SHRINK_P2, h.SAME_P1, h.SAME_P2, h.MIXED_BOLD_RUN, h.MIXED_PLAIN_RUN,
    h.WITNESS_FN_TEXT, h.WITNESS_EN_TEXT, ...h.GROW_NEW, ...h.SHRINK_NEW, ...h.SAME_NEW, ...h.MIXED_NEW,
  ];
  assert.equal(new Set(all).size, all.length);
});

// ---- raw callCommand bodies parse as valid JS (vm.Script syntax check) ---------------------------

test('setupBody() composes as valid JS', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.setupBody()}})`));
});

test('READ_NOTES_RICH_BODY() composes as valid JS', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.READ_NOTES_RICH_BODY()}})`));
});

test('editNoteMultiParagraphCommandBody() composes as valid JS for grow/shrink/same-count/mixed shapes', { skip }, () => {
  const h = require(HARNESS);
  const wrap = body => new vm.Script(`(function(){${body}})`);
  assert.doesNotThrow(() => wrap(h.editNoteMultiParagraphCommandBody('footnote', h.GROW_P1, h.GROW_NEW)));
  assert.doesNotThrow(() => wrap(h.editNoteMultiParagraphCommandBody('footnote', h.SHRINK_P1, h.SHRINK_NEW)));
  assert.doesNotThrow(() => wrap(h.editNoteMultiParagraphCommandBody('footnote', h.SAME_P1, h.SAME_NEW)));
  assert.doesNotThrow(() => wrap(h.editNoteMultiParagraphCommandBody('footnote', h.MIXED_BOLD_RUN, h.MIXED_NEW)));
  assert.doesNotThrow(() => wrap(h.editNoteMultiParagraphCommandBody('endnote', h.GROW_P1, h.GROW_NEW)));
});

// ---- noteParagraphFormats: PURE (no engine call), reads bold/italic straight off saved XML -------

const fnBlock = (id, paras) => `<w:footnote w:id="${id}">${paras.map(p => `<w:p>${p}</w:p>`).join('')}</w:footnote>`;
const runXml = (text, { bold, italic } = {}) => {
  const props = [];
  if (bold !== undefined) props.push(`<w:b${bold === false ? ' w:val="0"' : ''}/>`);
  if (italic !== undefined) props.push(`<w:i${italic === false ? ' w:val="0"' : ''}/>`);
  const rPr = props.length ? `<w:rPr>${props.join('')}</w:rPr>` : '';
  return `<w:r>${rPr}<w:t>${text}</w:t></w:r>`;
};
const refRunXml = tag => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:${tag}Ref/></w:r>`;
const whitespaceRunXml = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

test('noteParagraphFormats: one bold paragraph + one italic paragraph, read correctly, in document order', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('5', [runXml('para one', { bold: true }), runXml('para two', { italic: true })]);
  const r = h.noteParagraphFormats(xml, 'footnote', '5');
  assert.equal(r.length, 2);
  assert.deepEqual(r[0], { text: 'para one', bold: true, italic: false, runCount: 1, runs: [{ text: 'para one', bold: true, italic: false, ref: false }] });
  assert.deepEqual(r[1], { text: 'para two', bold: false, italic: true, runCount: 1, runs: [{ text: 'para two', bold: false, italic: true, ref: false }] });
});

test('noteParagraphFormats: an ABSENT <w:b> is false (ECMA-376 default), never guessed true', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('6', [runXml('plain text')]);
  const r = h.noteParagraphFormats(xml, 'footnote', '6');
  assert.equal(r[0].bold, false);
  assert.equal(r[0].italic, false);
});

// RED CONTROL: an explicit `w:val="0"`/`"false"` on <w:b> is EXPLICIT false, the SAME discipline
// docx-stored-content-release-gate.live.cjs's own boldOf() uses -- a reader that treats "the
// element is PRESENT" as "bold" (never checking w:val) would wrongly report true here.
test('RED CONTROL: <w:b w:val="0"/> is explicit false, not true -- presence alone must not decide it', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('7', [runXml('explicitly not bold', { bold: false })]);
  const r = h.noteParagraphFormats(xml, 'footnote', '7');
  assert.equal(r[0].bold, false, '<w:b w:val="0"/> is PRESENT but must read as false');
});

test('noteParagraphFormats: a non-existent content id returns null, never a guessed empty array', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('8', [runXml('x')]);
  const r = h.noteParagraphFormats(xml, 'footnote', '999');
  assert.equal(r, null);
});

test('noteParagraphFormats: a multi-run paragraph carries runCount > 1, and bold/italic read off the FIRST run only (the mixed-formatting edge case this card\'s own U2 R_MIXED round measures)', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('9', [`${runXml('bold part', { bold: true })}${runXml('plain part')}`]);
  const r = h.noteParagraphFormats(xml, 'footnote', '9');
  assert.equal(r.length, 1);
  assert.equal(r[0].runCount, 2);
  assert.equal(r[0].bold, true, 'the FIRST run\'s own format, never averaged or guessed from the second');
  assert.equal(r[0].text, 'bold partplain part');
});

//: the anchor (first) paragraph's own implicit reference-mark run (<w:footnoteRef/>)
// must not be read as the author's own formatting -- its own rPr is a reference STYLE, not bold.
test('noteParagraphFormats: the anchor paragraph\'s reference-mark run is excluded from bold/italic AND runCount, but still appears in `runs`', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('10', [`${refRunXml('footnote')}${runXml('anchor text', { bold: true })}`]);
  const r = h.noteParagraphFormats(xml, 'footnote', '10');
  assert.equal(r.length, 1);
  assert.equal(r[0].runCount, 1, 'the ref-mark run does not count as content');
  assert.equal(r[0].bold, true, 'read off the first CONTENT run, not the ref-mark run');
  assert.equal(r[0].runs.length, 2, 'the full, unfiltered run list still carries the ref-mark run');
  assert.equal(r[0].runs[0].ref, true);
  assert.equal(r[0].runs[1].ref, false);
});

//: a whitespace-only separator run (between the ref-mark and the real content) must
// not be mistaken for the author's content run either.
test('noteParagraphFormats: a whitespace-only run (between the ref-mark and the real text) is excluded from bold/italic AND runCount', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('11', [`${refRunXml('footnote')}${whitespaceRunXml(' ')}${runXml('real text', { italic: true })}`]);
  const r = h.noteParagraphFormats(xml, 'footnote', '11');
  assert.equal(r.length, 1);
  assert.equal(r[0].runCount, 1, 'neither the ref-mark run nor the whitespace-only run counts as content');
  assert.equal(r[0].italic, true, 'read off the real text run, not the ref-mark or the whitespace run');
  assert.equal(r[0].runs.length, 3);
});

// NEG CONTROL (a maintainer's own request): if the real content run is NOT bold, the function must say
// so -- proving it discriminates, rather than defaulting to true once a ref-mark run is skipped.
test('NEG CONTROL: an anchor paragraph whose real content run is NOT bold reports bold=false, not a guessed true', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('12', [`${refRunXml('footnote')}${runXml('plain anchor text')}`]);
  const r = h.noteParagraphFormats(xml, 'footnote', '12');
  assert.equal(r[0].runCount, 1);
  assert.equal(r[0].bold, false, 'the content run really is not bold -- skipping the ref-mark run must not fabricate a true');
});

// POSITIVE CONTROL: an anchor paragraph whose ONLY run is the reference mark (no content run at
// all) must not crash and must not fabricate a format off the ref-mark's own rPr.
test('noteParagraphFormats: an anchor paragraph with ONLY a reference-mark run (no content run) reports runCount 0, bold/italic false', { skip }, () => {
  const h = require(HARNESS);
  const xml = fnBlock('13', [refRunXml('footnote')]);
  const r = h.noteParagraphFormats(xml, 'footnote', '13');
  assert.equal(r[0].runCount, 0);
  assert.equal(r[0].bold, false);
  assert.equal(r[0].italic, false);
  assert.equal(r[0].runs.length, 1);
  assert.equal(r[0].runs[0].ref, true);
});
