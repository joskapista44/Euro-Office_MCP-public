'use strict';

/**
 * GH #489 U2a-2: insert_table anchored on a MIDDLE list item. On the shape the U2a-2 LIVE probe measured: the list splits into TWO list blocks around
 * the TABLE block (2 + 2 items), the DS puts NO empty paragraph after the table, the block after the table is the list tail. Resolver opt-in (the
 * shared resolver still refuses by default), classify (APPLY, never SATISFIED for a middle anchor; an applied state resolves through the last-item
 * branch; track mode refuses by name), the split-list preservation, and the regressions: a paragraph anchor, a last-item anchor (with its measured
 * trailing empty paragraph), the tracked path of a non-list anchor.
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { resolveAfterParagraphAnchor } = require('../../src/adapters/docx/families/paragraph-list-anchor.cjs');
const ti = require('../../src/adapters/docx/families/table-insert.cjs');

const obsOf = html => ({ primary: normalizeInventory({ html, paragraphs: [] }).blocks ? { blocks: normalizeInventory({ html, paragraphs: [] }).blocks, document: {} } : null });
const NUM = items => `<ol>${items.map(t => `<li>${t}</li>`).join('')}</ol>`;
const LIST = NUM(['one', 'two', 'three', 'four']);
const CELLS = [['a1', 'b1'], ['a2', 'b2']];
const TBL = `<table>${CELLS.map(r => `<tr>${r.map(c => `<td>${c}</td>`).join('')}</tr>`).join('')}</table>`;
const op = anchor => ti.plan({ intent: 'insert_table', selector: { afterParagraph: anchor }, rows: 2, cols: 2, cells: CELLS }, 0).operation;
const BEFORE = `<p>Intro</p>${LIST}<p>Outro</p>`;
const AFTER_MID = `<p>Intro</p>${NUM(['one', 'two'])}${TBL}${NUM(['three', 'four'])}<p>Outro</p>`;

test('resolver: a middle item resolves only with allowMidList; insert_table opts in, the shared default stays the old refusal', () => {
  const primary = obsOf(BEFORE).primary;
  assert.equal(resolveAfterParagraphAnchor(primary, 'two').ambiguity, 'LIST_ITEM_NOT_LAST');
  const r = ti.resolveAnchor(primary, 'two');
  assert.deepEqual([r.ok, r.midList, r.listItemIndex, r.anchorText], [true, true, 1, 'two']);
});

test('classify: a middle item APPLIES (midList) -- even when the block after the whole list is already the table; the applied state (split list around the table) is SATISFIED', () => {
  const o = op('two');
  const c = ti.classify(obsOf(BEFORE).primary, o);
  assert.equal(c.state, 'APPLY', JSON.stringify(c));
  assert.equal(c.evidence.midList, true);
  assert.equal(ti.classify(obsOf(`<p>Intro</p>${LIST}${TBL}<p>Outro</p>`).primary, o).state, 'APPLY', 'a table after the WHOLE list is not a table after the middle item');
  assert.equal(ti.classify(obsOf(AFTER_MID).primary, o).state, 'SATISFIED');
});

test('classify: track mode ON refuses a middle anchor, named; a last-item / paragraph anchor does not', () => {
  const plain = obsOf(BEFORE).primary;
  const tracked = { ...plain, document: { ...plain.document, trackChanges: { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] } } };
  const c = ti.classify(tracked, op('two'));
  assert.deepEqual([c.state, c.evidence.reason], ['FAIL_CLOSED', 'insert-table-mid-list-track-mode-unsupported']);
  assert.notEqual((ti.classify(tracked, op('four')).evidence || {}).reason, 'insert-table-mid-list-track-mode-unsupported');
});

test('resolve: the target carries the item text; preDispatchCheck accepts it; lower is the SAME script as for a last item (the anchor text is the whole contract)', () => {
  const o = op('two');
  const r = ti.resolve(obsOf(BEFORE).primary, o.selector);
  assert.equal(r.ok, true);
  assert.equal(r.target.anchorText, 'two');
  assert.deepEqual(ti.preDispatchCheck(o, r.target), { ok: true });
  const mid = ti.lower(o, r.target);
  const last = ti.lower(op('four'), ti.resolve(obsOf(BEFORE).primary, op('four').selector).target);
  assert.equal(mid.body.replace(/"two"/g, 'X').replace(/"four"/g, 'X'), last.body.replace(/"two"/g, 'X').replace(/"four"/g, 'X'));
});

test('verify: the list split around the table is the exact expected result (primitive, preservation, whole task); the first item as anchor too', () => {
  const o = op('two');
  const before = obsOf(BEFORE); const after = obsOf(AFTER_MID);
  assert.equal(ti.verifyPrimitive(o, before, after).ok, true);
  const v = ti.verifyPreservation(o, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
  assert.deepEqual([v.evidence.midList, v.evidence.tableOk, v.evidence.headOk, v.evidence.tailOk, v.evidence.lengthOk], [true, true, true, true, true]);
  assert.equal(ti.wholeTaskChecks(o, after).every(x => x.ok), true);
  const first = obsOf(`<p>Intro</p>${NUM(['one'])}${TBL}${NUM(['two', 'three', 'four'])}<p>Outro</p>`);
  assert.equal(ti.verifyPreservation(op('one'), before, first).ok, true);
});

test('verify RED: every way the list around the table can be wrong is caught, and named', () => {
  const o = op('two');
  const before = obsOf(BEFORE);
  const red = (html, key) => { const v = ti.verifyPreservation(o, before, obsOf(html)); assert.equal(v.ok, false, html); if (key) assert.equal(v.evidence[key], false, `${html} -> ${key}`); };
  red(`<p>Intro</p>${NUM(['one', 'two'])}${TBL}${NUM(['three'])}<p>Outro</p>`, 'tailOk');                              // a tail item lost
  red(`<p>Intro</p>${NUM(['one'])}${TBL}${NUM(['two', 'three', 'four'])}<p>Outro</p>`, 'headOk');                       // after the wrong item
  red(`<p>Intro</p>${LIST}${TBL}<p>Outro</p>`, 'headOk');                                                                // after the WHOLE list (the old last-item shape)
  red(`<p>Intro</p><ul><li>one</li><li>two</li></ul>${TBL}${NUM(['three', 'four'])}<p>Outro</p>`, 'headOk');            // the head turned into a bullet list
  red(`<p>INTRO</p>${NUM(['one', 'two'])}${TBL}${NUM(['three', 'four'])}<p>Outro</p>`, 'prefixSame');                    // the prefix changed
  red(`<p>Intro</p>${NUM(['one', 'two'])}${TBL}${NUM(['three', 'four'])}<p>OUTRO</p>`, 'restSame');                      // the rest changed
  red(`<p>Intro</p>${NUM(['one', 'two'])}${TBL}${NUM(['three', 'four'])}<p>Outro</p><p>extra</p>`, 'lengthOk');          // an extra block
  red(`<p>Intro</p>${NUM(['one', 'two'])}<p>text</p>${NUM(['three', 'four'])}<p>Outro</p>`, 'tableOk');                  // no table
  red(`<p>Intro</p>${NUM(['one', 'two'])}${TBL}<p></p>${NUM(['three', 'four'])}<p>Outro</p>`, 'tailOk');                // an UNEXPECTED empty paragraph (the LIVE shape has none)
});

test('regression: a paragraph anchor and a last-item anchor (with the measured trailing empty paragraph) verify exactly as before', () => {
  const pb = obsOf('<p>Intro</p><p>Body</p><p>Outro</p>');
  const pa = obsOf(`<p>Intro</p><p>Body</p>${TBL}<p>Outro</p>`);
  assert.equal(ti.classify(pb.primary, op('Body')).state, 'APPLY');
  assert.equal(ti.verifyPreservation(op('Body'), pb, pa).ok, true);
  assert.equal(ti.classify(pa.primary, op('Body')).state, 'SATISFIED');
  // the last item of a list that is NOT the document's last element: the table right after the list, no empty paragraph
  const lb = obsOf(BEFORE); const la = obsOf(`<p>Intro</p>${LIST}${TBL}<p>Outro</p>`);
  assert.equal(ti.classify(lb.primary, op('four')).state, 'APPLY');
  assert.equal(ti.verifyPreservation(op('four'), lb, la).ok, true);
  assert.equal(ti.verifyPreservation(op('four'), lb, la).evidence.midList, undefined);
  // the last item of a list that ENDS the document: the measured trailing empty paragraph
  const eb = obsOf(`<p>Intro</p>${LIST}`); const ea = obsOf(`<p>Intro</p>${LIST}${TBL}<p></p>`);
  const ev = ti.verifyPreservation(op('four'), eb, ea);
  assert.equal(ev.ok, true, JSON.stringify(ev.evidence));
  assert.equal(ev.evidence.wasLast, true);
});
