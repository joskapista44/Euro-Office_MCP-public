'use strict';

/**
 * GH #489 U2a: insert_paragraphs anchored on a MIDDLE list item. The resolver opt-in (allowMidList), classify (APPLY, never SATISFIED
 * for a middle anchor, an applied state resolves through the last-item branch), the split-list preservation (head + the new blocks +
 * tail), the retry/idempotency state, track mode (not part of this unit), and the regression: insert_table keeps refusing a middle
 * anchor, every non-middle anchor behaves as before.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { resolveAfterParagraphAnchor } = require('../../src/adapters/docx/families/paragraph-list-anchor.cjs');
const pi = require('../../src/adapters/docx/families/paragraphs-insert.cjs');

const obsOf = html => ({ primary: normalizeInventory({ html, paragraphs: [] }) });
const items = texts => texts.map(text => ({ text }));
const op = (anchor, texts = ['new1', 'new2']) => pi.plan({ intent: 'insert_paragraphs', selector: { afterParagraph: anchor }, paragraphs: items(texts) }, 0).operation;
const LIST = '<ol><li>one</li><li>two</li><li>three</li><li>four</li></ol>';
const BEFORE = `<p>Intro</p>${LIST}<p>Outro</p>`;
/** what the observation shows after the write: the list split in two around the new paragraphs */
const AFTER = `<p>Intro</p><ol><li>one</li><li>two</li></ol><p>new1</p><p>new2</p><ol><li>three</li><li>four</li></ol><p>Outro</p>`;

test('resolver: a middle item resolves ONLY with allowMidList -- midList + listItemIndex; the default is the old refusal, byte for byte', () => {
  const primary = obsOf(BEFORE).primary;
  const refused = resolveAfterParagraphAnchor(primary, 'two');
  assert.deepEqual([refused.ok, refused.ambiguity], [false, 'LIST_ITEM_NOT_LAST']);
  const r = resolveAfterParagraphAnchor(primary, 'two', { allowMidList: true });
  assert.equal(r.ok, true);
  assert.equal(r.midList, true);
  assert.equal(r.listItemIndex, 1);
  assert.equal(r.target.kind, 'list');
  assert.equal(r.anchorText, 'two');
  // the first item, and the last item (which is not "middle")
  assert.equal(resolveAfterParagraphAnchor(primary, 'one', { allowMidList: true }).listItemIndex, 0);
  const last = resolveAfterParagraphAnchor(primary, 'four', { allowMidList: true });
  assert.equal(last.ok, true);
  assert.equal(last.midList, undefined);
  // ambiguity is still ambiguity
  const dup = resolveAfterParagraphAnchor(obsOf('<ul><li>dup</li><li>x</li></ul><p>b</p><ol><li>dup</li></ol>').primary, 'dup', { allowMidList: true });
  assert.deepEqual([dup.ok, dup.ambiguity], [false, 'AMBIGUOUS']);
});

test('classify: a middle item APPLIES (midList) -- even when the block after the list happens to equal the requested paragraphs (never a false SATISFIED)', () => {
  const c = pi.classify(obsOf(BEFORE).primary, op('two'));
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.midList, true);
  assert.equal(c.evidence.listItemIndex, 1);
  const lookalike = obsOf('<ol><li>one</li><li>two</li><li>three</li></ol><p>new1</p><p>new2</p>');
  assert.equal(pi.classify(lookalike.primary, op('two')).state, 'APPLY', 'the paragraphs after the WHOLE list are not the paragraphs after the middle item');
});

test('classify: the already-applied state resolves through the last-item branch -> SATISFIED (a retry never writes twice)', () => {
  assert.equal(pi.classify(obsOf(AFTER).primary, op('two')).state, 'SATISFIED');
});

test('classify: track mode ON refuses a middle anchor, named; a last-item anchor keeps its tracked path', () => {
  const plain = obsOf(BEFORE).primary;
  const tracked = { ...plain, document: { ...(plain.document || {}), trackChanges: { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] } } };
  const c = pi.classify(tracked, op('two'));
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'insert-paragraphs-mid-list-track-mode-unsupported');
  assert.notEqual((pi.classify(tracked, op('four')).evidence || {}).reason, 'insert-paragraphs-mid-list-track-mode-unsupported');
});

test('resolve: the target is tagged midList; preDispatchCheck is unchanged', () => {
  const r = pi.resolve(obsOf(BEFORE).primary, { afterParagraph: 'two' });
  assert.equal(r.ok, true);
  assert.equal(r.target.midList, true);
  assert.deepEqual(pi.preDispatchCheck(op('two'), r.target), { ok: true });
  assert.equal(pi.resolve(obsOf(BEFORE).primary, { afterParagraph: 'four' }).target.midList, undefined);
});

test('verify: the list split around the new paragraphs is the exact expected result (verifyPrimitive, verifyPreservation, wholeTaskChecks)', () => {
  const before = obsOf(BEFORE); const after = obsOf(AFTER);
  assert.equal(pi.verifyPrimitive(op('two'), before, after).ok, true);
  const v = pi.verifyPreservation(op('two'), before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.deepEqual([v.evidence.headOk, v.evidence.tailOk, v.evidence.newBlocksOk, v.evidence.prefixSame, v.evidence.restSame, v.evidence.lengthOk], [true, true, true, true, true, true]);
  assert.equal(pi.wholeTaskChecks(op('two'), after).every(x => x.ok), true);
  // the first item as the anchor: a head of ONE item
  const afterFirst = obsOf('<p>Intro</p><ol><li>one</li></ol><p>new1</p><p>new2</p><ol><li>two</li><li>three</li><li>four</li></ol><p>Outro</p>');
  assert.equal(pi.verifyPreservation(op('one'), before, afterFirst).ok, true);
});

test('verify RED: every way the result can be wrong is caught, and named', () => {
  const before = obsOf(BEFORE);
  const red = (html, key) => { const v = pi.verifyPreservation(op('two'), before, obsOf(html)); assert.equal(v.ok, false, html); if (key) assert.equal(v.evidence[key], false, `${html} -> ${key}`); };
  red('<p>Intro</p><ol><li>one</li><li>two</li></ol><p>new1</p><p>new2</p><ol><li>three</li></ol><p>Outro</p>', 'tailOk');                       // a tail item lost
  red('<p>Intro</p><ol><li>one</li></ol><p>new1</p><p>new2</p><ol><li>two</li><li>three</li><li>four</li></ol><p>Outro</p>', 'headOk');      // inserted after the wrong item
  red('<p>Intro</p><ol><li>one</li><li>two</li><li>three</li><li>four</li></ol><p>new1</p><p>new2</p><p>Outro</p>', 'tailOk');              // inserted after the WHOLE list (the old last-item behaviour)
  red('<p>Intro</p><ol><li>one</li><li>two</li></ol><p>new1</p><p>NEW2</p><ol><li>three</li><li>four</li></ol><p>Outro</p>', 'newBlocksOk'); // wrong text
  red('<p>Intro</p><ol><li>one</li><li>two</li></ol><p>new1</p><ol><li>three</li><li>four</li></ol><p>Outro</p>', 'newBlocksOk');             // a paragraph missing
  red('<p>INTRO</p><ol><li>one</li><li>two</li></ol><p>new1</p><p>new2</p><ol><li>three</li><li>four</li></ol><p>Outro</p>', 'prefixSame'); // the prefix changed
  red('<p>Intro</p><ol><li>one</li><li>two</li></ol><p>new1</p><p>new2</p><ol><li>three</li><li>four</li></ol><p>OUTRO</p>', 'restSame');   // the rest changed
  red('<p>Intro</p><ul><li>one</li><li>two</li></ul><p>new1</p><p>new2</p><ol><li>three</li><li>four</li></ol><p>Outro</p>', 'headOk');      // the head turned into a bullet list
  red('<p>Intro</p><ol><li>one</li><li>TWO</li></ol><p>new1</p><p>new2</p><ol><li>three</li><li>four</li></ol><p>Outro</p>', 'headOk');      // an item mutated
  red('<p>Intro</p><ol><li>one</li><li>two</li></ol><p>new1</p><p>new2</p><ol><li>three</li><li>four</li></ol><p>Outro</p><p>extra</p>', 'lengthOk'); // an extra block
});

test('regression: a paragraph anchor and a last-item anchor behave as before (insert_table on a middle item is GH #489 U2a-2)', () => {
  // a plain paragraph anchor: the block-level verify, unchanged
  const b = obsOf('<p>Intro</p><p>Body</p><p>Outro</p>');
  const a = obsOf('<p>Intro</p><p>Body</p><p>new1</p><p>new2</p><p>Outro</p>');
  assert.equal(pi.classify(b.primary, op('Body')).state, 'APPLY');
  assert.equal(pi.verifyPreservation(op('Body'), b, a).ok, true);
  assert.equal(pi.classify(a.primary, op('Body')).state, 'SATISFIED');
  // the last item of a list: new content after the WHOLE list, unchanged
  const lb = obsOf(BEFORE); const la = obsOf(`<p>Intro</p>${LIST}<p>new1</p><p>new2</p><p>Outro</p>`);
  assert.equal(pi.classify(lb.primary, op('four')).state, 'APPLY');
  assert.equal(pi.verifyPreservation(op('four'), lb, la).ok, true);
});

test('lower: the engine script is the SAME for a middle anchor (the anchor text is the whole contract; the list numbering is not touched)', () => {
  const r = pi.resolve(obsOf(BEFORE).primary, { afterParagraph: 'two' });
  const mid = pi.lower(op('two'), r.target);
  const last = pi.lower(op('four'), pi.resolve(obsOf(BEFORE).primary, { afterParagraph: 'four' }).target);
  assert.equal(mid.kind, 'callCommand');
  assert.equal(mid.body.replace(/two/g, 'X').replace(/four/g, 'X'), last.body.replace(/two/g, 'X').replace(/four/g, 'X'));
  assert.doesNotMatch(mid.body, /SetNumbering|CreateNumbering/);
});
