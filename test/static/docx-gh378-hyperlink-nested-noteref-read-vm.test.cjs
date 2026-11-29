'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { propertyQuery } = require('../../src/drivers/eurooffice/docx-driver.cjs');

/**
 * GH #378 U2b-2 review fix (point 3): the paragraph-level note-reference read
 * (docx-rich-read-noterefs-named-vm.test.cjs's own subject) only looked at the paragraph's DIRECT
 * children -- a footnote/endnote-reference run sitting INSIDE a <w:hyperlink> (nested, not a
 * sibling) read as 0, not 1. remove_link's own L3 (families/hyperlink-remove.cjs verifyPreservation)
 * compares this count before vs after the unwrap: BEFORE the removal the ref is nested (read: 0,
 * the bug), AFTER it is a direct sibling again (read: 1) -- a false "the ref moved" FAIL on a
 * removal that in fact preserved it exactly, every round. The fake driver (test/fakes/
 * fake-docx-driver.cjs) does not reproduce this: its own noteRefs model is paragraph-level
 * (`p.refs`), independent of `p.links`, so its own offline acceptance test stayed green throughout
 * -- this file is the REAL propertyQuery() string, run in a vm, the ONLY way to reach the bug.
 *
 * FIXED: the hyperlink branch now walks ITS OWN children with the SAME direct-style classification
 * the paragraph-level loop already uses, adding to the SAME noteRefs counters.
 */

const run = doc => {
  const sandbox = { Api: { GetDocument: () => doc }, result: undefined };
  vm.createContext(sandbox);
  return JSON.parse(JSON.stringify(vm.runInContext(`(function(){ ${propertyQuery()} })()`, sandbox)));
};
const noteRun = style => ({ GetClassType: () => 'run', GetRange: () => ({ GetTextPr: () => ({}) }), GetText: () => '', GetTextPr: () => ({ GetStyle: () => ({ GetName: () => style }) }) });
const plainRun = () => ({ GetClassType: () => 'run', GetTextPr: () => ({}) });
const hyperlink = children => ({
  GetClassType: () => 'hyperlink',
  GetLinkedText: () => 'link text', GetScreenTipText: () => 'tip', GetDisplayedText: () => 'link text',
  GetRange: () => ({ GetTextPr: () => ({ GetStyle: () => ({ GetName: () => 'Hyperlink' }) }) }),
  GetElementsCount: () => children.length, GetElement: j => children[j],
});
const para = (text, children) => ({ GetClassType: () => 'paragraph', GetText: () => `${text}\r\n`, GetElementsCount: () => children.length, GetElement: j => { const c = children[j]; if (c instanceof Error) throw c; return c; } });
const docOf = paragraphs => ({ GetElementsCount: () => paragraphs.length, GetElement: i => paragraphs[i], Search: () => [], GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => [], GetEndNotesFirstParagraphs: () => [], GetCurrentFootEndnote: () => null });
const entry = (r, text) => r.paragraphs.find(p => p.text === text);

test('GREEN (was RED before the fix): a footnote-reference run NESTED INSIDE a hyperlink is counted exactly like a direct sibling, same style check, no undercount', () => {
  const r = run(docOf([
    para('P footnote in link', [hyperlink([noteRun('footnote reference')])]),
    para('P endnote in link', [hyperlink([plainRun(), noteRun('endnote reference')])]),
  ]));
  assert.equal(r.error, undefined);
  assert.deepEqual(entry(r, 'P footnote in link').noteRefs, { footnote: 1, endnote: 0 });
  assert.deepEqual(entry(r, 'P endnote in link').noteRefs, { footnote: 0, endnote: 1 });
});

test('GH #378 U2b-2 scenario: BEFORE (nested, inside the hyperlink) and AFTER (sibling, unwrapped) read the SAME count -- the exact comparison remove_link\'s own L3 makes', () => {
  const before = run(docOf([para('P', [hyperlink([noteRun('footnote reference')])])]));
  const after = run(docOf([para('P', [noteRun('footnote reference')])])); // the ref, now a direct sibling, after an unwrap
  assert.deepEqual(entry(before, 'P').noteRefs, entry(after, 'P').noteRefs, 'before/after must agree for L3 to pass on a correct removal');
});

test('REGRESSION: a hyperlink with NO reference-styled child inside it leaves noteRefs byte-for-byte unchanged (a plain link, or one wrapping ordinary text, counts nothing extra)', () => {
  const withNoRef = run(docOf([para('P plain link', [hyperlink([plainRun(), plainRun()])])]));
  assert.deepEqual(entry(withNoRef, 'P plain link').noteRefs, { footnote: 0, endnote: 0 });
  const mixed = run(docOf([para('P mixed', [noteRun('footnote reference'), hyperlink([plainRun()]), noteRun('endnote reference')])]));
  assert.deepEqual(entry(mixed, 'P mixed').noteRefs, { footnote: 1, endnote: 1 }, 'sibling refs outside the link still count exactly as before');
});

test('a hyperlink child whose own GetElementsCount/GetElement throws names the WHOLE paragraph child as unobservable, never a silent undercount (the same per-element guard the outer loop already uses)', () => {
  const brokenHyperlink = { ...hyperlink([noteRun('footnote reference')]), GetElementsCount: () => { throw new Error('nested walk failed'); } };
  const r = run(docOf([para('P broken nested walk', [brokenHyperlink])]));
  assert.equal(entry(r, 'P broken nested walk').noteRefs, 'UNOBSERVABLE:child 0: nested walk failed');
  assert.equal(entry(r, 'P broken nested walk').hyperlinks, 'UNOBSERVABLE:child 0: nested walk failed');
});
