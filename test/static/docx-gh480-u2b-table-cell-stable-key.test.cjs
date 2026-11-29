'use strict';
/**
 * GH #480 U2 B (parent #467, tracker #370): a table-cell tracked change that
 * `byReviewedElement` already places (GH #479 U10's own `tableCellIds` mechanism, see
 * docx-gh479-u10.v8-table-revision-locator.test.cjs) carries no LIVE identifier at all
 * (`change-identifier-not-supported-for-reviewed-element-fallback`, GH #470 v14: the LIVE
 * identifier is document-unstable across a save/reload). This unit's own `storedTableCellChangeKey`
 * (inventory.cjs) derives a key from the STORED `w:id` + author + second-precision date + the
 * cell's own anchor text instead -- offline fixtures only, same `tableCellIds`/`topLevelIds`
 * convention docx-gh479-u10.v8's own file uses, extended with `document.storedTableCellRevisions`
 * (table-list-revision-view-xml.cjs's own `[tableOrdinal][row][col] = revisions[]` shape).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeInventory, trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const cell = t => ({ text: t, paragraphs: 1, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const GRID = [['A1', 'B1'], ['A2', 'B2']];
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
// GH #480 U2 B kor2 (a maintainer's LIVE finding #ref, u480u2): the LIVE `e.date` is an EPOCH-
// MILLISECOND NUMBER (measured: 1795375055000) -- the kor1 fixture here copied
// docx-gh469-tracked-changes-list.test.cjs's own ISO-string date, which was NEVER itself
// measured LIVE for this field and turned out wrong. `1794422726500` is a millisecond WITHIN
// the same second as the stored fixtures' own `'2026-11-11T18:45:26.123Z'` (Date.parse ->
// 1794422726123) -- same second, different millisecond, so a match here proves the
// second-precision comparison, not byte-identical inputs.
const LIVE_DATE_SAME_SECOND = 1794422726500;
const rev = (type, el, i, date) => ({ type, author: 'A', date: date === undefined ? LIVE_DATE_SAME_SECOND : date, reviewedElement: el, value: type === 'TextAdd' ? `v${i}` : '', authorSeq: i });
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TBL', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }];
const CELLS = [{ tableIndex: 0, row: 0, col: 0, id: 'c00' }, { tableIndex: 0, row: 0, col: 1, id: 'c01' }, { tableIndex: 0, row: 1, col: 0, id: 'c10' }, { tableIndex: 0, row: 1, col: 1, id: 'c11' }];
// normalizeInventory whitelists `document`'s own fields (measured: an unknown key is silently
// dropped) -- `storedTableCellRevisions` is attached AFTER it here, same as the real readOnce
// does (it is never part of the live inventory read, only the stored-package attach step).
const primaryFor = (rows, storedTableCellRevisions) => {
  const p = normalizeInventory({
    html: `<p>intro</p>${htmlOf(GRID)}<p>tail</p>`,
    document: { tables: [{ rows: GRID.map(r => r.map(cell)), gridCalc: null, format: {} }], trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, topLevelIds: TOP, tableCellIds: CELLS, protection: PROT, shapes: [], charts: [], images: [] },
    paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
  });
  return storedTableCellRevisions ? { ...p, document: { ...p.document, storedTableCellRevisions } } : p;
};
const changesOf = p => trackedChangesListOf(p.document, p.blocks).changes;
// table ordinal 0, matching CELLS' shape: [row][col] = revisions[]
const storedRevisions = (row, col, entry) => {
  const t = [[[], []], [[], []]];
  t[row][col] = [entry];
  return [t];
};

test('a table-cell change (TextAdd, c11 -> row1/col1) carries object.inTable + cell, and a stableKey when the stored w:id/author/date/text agree', () => {
  const stored = storedRevisions(1, 1, { kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const p = primaryFor([rev('TextAdd', 'c11', 2)], stored);
  const ch = changesOf(p);
  assert.equal(ch[0].object.blockIndex, 1);
  assert.equal(ch[0].object.inTable, true);
  assert.deepEqual(ch[0].object.cell, { row: 1, col: 1 });
  assert.equal(ch[0].identifier, null, 'the LIVE identifier stays out of scope, unchanged');
  assert.equal(typeof ch[0].stableKey, 'string');
  assert.equal(ch[0].stableKey.length, 16);
  assert.equal(ch[0].stableKeyScope, 'stored-w-id:author:date-to-second:cell-anchor-text');
});

test('two DIFFERENT table-cell changes (different cells) get DIFFERENT stableKeys -- uniqueness', () => {
  const stored = [[[[], []], [[], []]]];
  stored[0][1][1] = [{ kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' }];
  stored[0][0][0] = [{ kind: 'ins', id: 'W3', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v9' }];
  const p = primaryFor([rev('TextAdd', 'c11', 2), rev('TextAdd', 'c00', 9)], stored);
  const ch = changesOf(p);
  assert.equal(typeof ch[0].stableKey, 'string'); assert.equal(typeof ch[1].stableKey, 'string');
  assert.notEqual(ch[0].stableKey, ch[1].stableKey);
});

test('NEG. CONTROLS: stableKey stays null (never a guess) when storedTableCellRevisions is absent, the author/date/type does not match, or two stored entries match', () => {
  // no storedTableCellRevisions at all
  const noStored = changesOf(primaryFor([rev('TextAdd', 'c11', 2)]));
  assert.equal(noStored[0].object.inTable, true, 'the cell position is still attached (independent of the key)');
  assert.equal(noStored[0].stableKey, null);
  // author mismatch
  const wrongAuthor = storedRevisions(1, 1, { kind: 'ins', id: 'W7', author: 'SOMEONE-ELSE', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'c11', 2)], wrongAuthor))[0].stableKey, null);
  // date mismatch (different second)
  const wrongDate = storedRevisions(1, 1, { kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:27.000Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'c11', 2)], wrongDate))[0].stableKey, null);
  // type mismatch (stored is a deletion, live row is an insertion)
  const wrongKind = storedRevisions(1, 1, { kind: 'del', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'c11', 2)], wrongKind))[0].stableKey, null);
  // two stored entries in the same cell both matching author/type/second -- ambiguous, refuse
  const dupT = [[[[], []], [[], []]]];
  dupT[0][1][1] = [
    { kind: 'ins', id: 'W7', author: 'A', date: '2026-11-11T18:45:26.100Z', text: 'v2' },
    { kind: 'ins', id: 'W8', author: 'A', date: '2026-11-11T18:45:26.900Z', text: 'v2b' },
  ];
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'c11', 2)], dupT))[0].stableKey, null);
  // a stored entry with no w:id at all is never a candidate
  const noId = storedRevisions(1, 1, { kind: 'ins', id: null, author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'c11', 2)], noId))[0].stableKey, null);
});

test('a NON-table-cell change (byReviewedElement ok but inTable !== true) never gets a tableCell/stableKey field at all', () => {
  // ParaPr/ParaAdd land unmapped ('other') -- a different branch entirely; use the existing
  // table-level (not cell-level) placement instead, to exercise `byReviewedElement.ok &&
  // !inTable` on the mapped-type branch this unit touched.
  const ch = changesOf(primaryFor([rev('TextAdd', 'TBL', 1)]));
  assert.equal(ch[0].object.blockIndex, 1);
  assert.equal('inTable' in ch[0].object, false, 'a table-LEVEL (not cell-level) placement carries no inTable flag');
  assert.equal('stableKey' in ch[0], false, 'the additive stableKey fields are omitted entirely when there is no cell to key on');
});
