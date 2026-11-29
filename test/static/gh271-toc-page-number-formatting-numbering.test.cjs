'use strict';

/**
 * GH #422 v15 (the review decision's own LIVE finding, gh271 normal #g422j-gh271-toc1):
 * update_table_of_contents legitimately rewrites a TOC entry's trailing page number -- v12 already
 * reduced that churn out of read_text's own `toc` atom (tocEntryHeadingText), but the SAME churn
 * reaches `formatting` (its own unit carries the SAME `toc` pass-through) and `numbering` (whose
 * unit carries no `toc` field at all, matched instead by exact text against the same snapshot's
 * own toc:true read_text block texts). These are pure-logic cases: no DS session, no fixture,
 * calling the exported `atoms`/`preservationDiffs` directly against hand-built facets.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/gh271-final-docx-readwrite-acceptance.live.cjs';
const skip = needsPrivate('test/live/gh271-final-docx-readwrite-acceptance.live.cjs');

test('formatting: a toc:true unit whose text differs ONLY in the trailing page number produces no diff', { skip }, () => {
  const h = require(HARNESS);
  const pre = { read_formatting: { units: [{ text: 'Q681eN toc heading two\t1', toc: true, format: {}, runs: [] }] } };
  const post = { read_formatting: { units: [{ text: 'Q681eN toc heading two\t5', toc: true, format: {}, runs: [] }] } };
  assert.deepEqual(h.preservationDiffs(pre, post, [], [], []), []);
});

test('formatting: a toc:false unit with the SAME trailing-tab-number shape still reports a text change (the reduction is keyed on toc, not on shape)', { skip }, () => {
  const h = require(HARNESS);
  const pre = { read_formatting: { units: [{ text: 'Random note\t3', toc: false, format: {}, runs: [] }] } };
  const post = { read_formatting: { units: [{ text: 'Random note\t9', toc: false, format: {}, runs: [] }] } };
  const out = h.preservationDiffs(pre, post, [], [], []);
  assert.equal(out.length, 1);
  assert.match(out[0], /^formatting:changed@/);
});

test('numbering: an item whose text matches a toc:true read_text block (same snapshot) is reduced the SAME way -- no diff on a page-number-only change', { skip }, () => {
  const h = require(HARNESS);
  const pre = {
    read_text: { blocks: [{ kind: 'heading', level: 2, toc: true, text: 'Q681eN toc heading two\t1' }] },
    read_numbering: { items: [{ text: 'Q681eN toc heading two\t1', kind: 'heading', numbering: { present: false } }] },
  };
  const post = {
    read_text: { blocks: [{ kind: 'heading', level: 2, toc: true, text: 'Q681eN toc heading two\t5' }] },
    read_numbering: { items: [{ text: 'Q681eN toc heading two\t5', kind: 'heading', numbering: { present: false } }] },
  };
  assert.deepEqual(h.preservationDiffs(pre, post, [], [], []), []);
});

test('numbering NEG CONTROL: an ordinary tab+number-ending paragraph that is NOT a toc:true read_text block is left unreduced -- a real change on it still surfaces', { skip }, () => {
  const h = require(HARNESS);
  const pre = {
    read_text: { blocks: [{ kind: 'paragraph', level: null, toc: false, text: 'Not a TOC\t1' }] },
    read_numbering: { items: [{ text: 'Not a TOC\t1', kind: 'paragraph', numbering: { present: false } }] },
  };
  const post = {
    read_text: { blocks: [{ kind: 'paragraph', level: null, toc: false, text: 'Not a TOC\t1' }] },
    read_numbering: { items: [{ text: 'Not a TOC\t9', kind: 'paragraph', numbering: { present: false } }] },
  };
  const out = h.preservationDiffs(pre, post, [], [], []);
  assert.equal(out.length, 1);
  assert.match(out[0], /^numbering:changed@/);
});
