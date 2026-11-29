'use strict';

/**
 * GH #377: delete_footnote/delete_endnote FAIL_CLOSED on `docx-note-reference-map-unverified` on a
 * representative document, but the receipt's failure object carried only the bare reason -- the classify
 * evidence (refTotal/listLength/unreadable, notes.cjs classify()) was dropped by failureOf()'s
 * pickScalars(), which (a) only forwards a fixed, unrelated key list and (b) drops `null` scalars outright
 * -- and refTotal is legitimately `null` for the unreadable-paragraph cause, so that drop erased exactly
 * the fact that distinguishes it from a map-count mismatch. The evidence is now carried on
 * failure.refTotal / failure.listLength / failure.unreadable.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const W = require('../../src/server/write-tools.cjs');

const ev = inner => ({ status: 'FAILED', evidence: { stage: 'classification', state: 'FAIL_CLOSED', evidence: inner } });

test('GH #377: failureOf carries refTotal/listLength for docx-note-reference-map-unverified, including refTotal === null', () => {
  const f = W.failureOf(ev({ reason: 'docx-note-reference-map-unverified', refTotal: null, listLength: 3 }), { l1: null, l3: null });
  assert.equal(f.reason, 'docx-note-reference-map-unverified');
  assert.equal(f.refTotal, null);
  assert.equal(f.listLength, 3);
});

test('GH #377: failureOf carries the unreadable block pointer when present, bounded to scalar fields', () => {
  const f = W.failureOf(ev({
    reason: 'docx-note-reference-map-unverified', refTotal: null, listLength: 3,
    unreadable: { blockIndex: 7, blockKind: 'paragraph', noteRefsValue: { footnotes: 'x' } },
  }), { l1: null, l3: null });
  assert.deepEqual(f.unreadable, { blockIndex: 7, blockKind: 'paragraph', noteRefsValue: JSON.stringify({ footnotes: 'x' }) });
});

test('GH #377: no refTotal/listLength/unreadable key for an unrelated reason (NEG. KONTROLL)', () => {
  const f = W.failureOf(ev({ reason: 'docx-note-target-not-found' }), { l1: null, l3: null });
  assert.equal('refTotal' in f, false);
  assert.equal('listLength' in f, false);
  assert.equal('unreadable' in f, false);
});

test('GH #377: no unreadable key when absent', () => {
  const f = W.failureOf(ev({ reason: 'docx-note-reference-map-unverified', refTotal: 4, listLength: 4 }), { l1: null, l3: null });
  assert.equal('unreadable' in f, false);
});
