'use strict';
/**
 * GH #480 U3 B (parent #467, tracker #370), the list-item sibling of
 * docx-gh480-u2b-table-cell-stable-key.test.cjs. U2 B's own card comment named a driver-level
 * GAP for list items: `locateChangeBlockByReviewedElement` only ever received `tableCellIds` /
 * `drawingContentIds` / `sdtContentIds` -- no `listItemContentIds` capture exists on the driver
 * side. This unit does NOT add one: a list item is its own top-level paragraph at the engine
 * level (OOXML has no wrapper element for a list -- only `numPr` on the `<w:p>`), so its own
 * `engineInternalId` is already attached by the EXISTING, generic attachProperties() mechanism
 * (positional when document-wide proven, text-match otherwise -- see inventory.cjs's own
 * attachProperties/positionalUnits header comments) -- `locateChangeBlockByReviewedElement`'s
 * PRIMARY scan is extended to also check each list block's OWN items for this id, never a new
 * driver field. The stable-key derivation (`storedListItemChangeKey`) is the cell version's exact
 * sibling: stored `w:id` + author + second-precision date + the item's own anchor text, against
 * `document.storedListItemRevisions` ([listOrdinal][item] = revisions[]).
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeInventory, trackedChangesListOf, locateChangeBlockByReviewedElement } = require('../../src/adapters/docx/inventory.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const LIVE_DATE_SAME_SECOND = 1794422726500; // same second as '2026-11-11T18:45:26.123Z' (Date.parse -> 1794422726123), different millisecond
const rev = (type, el, i, date) => ({ type, author: 'A', date: date === undefined ? LIVE_DATE_SAME_SECOND : date, reviewedElement: el, value: type === 'TextAdd' ? `v${i}` : '', authorSeq: i });
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: null, classType: 'paragraph' }, { index: 2, id: 'pt', classType: 'paragraph' }];
// two list items, each its own top-level paragraph at the engine level -- 'li0'/'li1' are their
// OWN engineInternalId, resolved by normalizeInventory's text-match attach (the html <li> text
// matches the flat `paragraphs` entry's text exactly, uniquely).
const primaryFor = (rows, storedListItemRevisions) => {
  const p = normalizeInventory({
    html: '<p>intro</p><ul><li>item A</li><li>item B</li></ul><p>tail</p>',
    document: { trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, topLevelIds: TOP, tableCellIds: [], protection: PROT, shapes: [], charts: [], images: [] },
    paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'item A', engineInternalId: 'li0' }, { text: 'item B', engineInternalId: 'li1' }, { text: 'tail', engineInternalId: 'pt' }],
  });
  return storedListItemRevisions ? { ...p, document: { ...p.document, storedListItemRevisions } } : p;
};
const changesOf = p => trackedChangesListOf(p.document, p.blocks).changes;
// list ordinal 0, matching the ONE <ul> block: [item] = revisions[]
const storedRevisions = (item, entry) => {
  const l = [[], []];
  l[item] = [entry];
  return [l];
};

test('a list-item change (TextAdd, li1 -> item index 1) carries object.inList + listItem, and a stableKey when the stored w:id/author/date/text agree', () => {
  const stored = storedRevisions(1, { kind: 'ins', id: 'W9', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  const p = primaryFor([rev('TextAdd', 'li1', 2)], stored);
  const ch = changesOf(p);
  assert.equal(ch[0].object.blockIndex, 1, 'the ONE list block, not a paragraph');
  assert.equal(ch[0].object.inList, true);
  assert.equal(ch[0].object.listItem, 1);
  assert.equal(ch[0].identifier, null, 'the LIVE identifier stays out of scope, unchanged -- same as the cell case');
  assert.equal(typeof ch[0].stableKey, 'string');
  assert.equal(ch[0].stableKey.length, 16);
  assert.equal(ch[0].stableKeyScope, 'stored-w-id:author:date-to-second:item-anchor-text');
});

test('two DIFFERENT list-item changes (different items) get DIFFERENT stableKeys -- uniqueness', () => {
  const stored = [[
    [{ kind: 'ins', id: 'W9', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' }],
    [{ kind: 'ins', id: 'W3', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v9' }],
  ]];
  const p = primaryFor([rev('TextAdd', 'li0', 9), rev('TextAdd', 'li1', 2)], stored);
  const ch = changesOf(p);
  assert.equal(typeof ch[0].stableKey, 'string'); assert.equal(typeof ch[1].stableKey, 'string');
  assert.notEqual(ch[0].stableKey, ch[1].stableKey);
});

test('NEG. CONTROLS: stableKey stays null (never a guess) when storedListItemRevisions is absent, the author/date/type does not match, or two stored entries match', () => {
  const noStored = changesOf(primaryFor([rev('TextAdd', 'li1', 2)]));
  assert.equal(noStored[0].object.inList, true, 'the item position is still attached (independent of the key) -- same as the cell case');
  assert.equal(noStored[0].stableKey, null);
  const wrongAuthor = storedRevisions(1, { kind: 'ins', id: 'W9', author: 'SOMEONE-ELSE', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'li1', 2)], wrongAuthor))[0].stableKey, null);
  const wrongDate = storedRevisions(1, { kind: 'ins', id: 'W9', author: 'A', date: '2026-11-11T18:45:27.000Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'li1', 2)], wrongDate))[0].stableKey, null);
  const wrongKind = storedRevisions(1, { kind: 'del', id: 'W9', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'li1', 2)], wrongKind))[0].stableKey, null);
  const dupT = [[[], []]];
  dupT[0][1] = [
    { kind: 'ins', id: 'W9', author: 'A', date: '2026-11-11T18:45:26.100Z', text: 'v2' },
    { kind: 'ins', id: 'W8', author: 'A', date: '2026-11-11T18:45:26.900Z', text: 'v2b' },
  ];
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'li1', 2)], dupT))[0].stableKey, null, 'two stored entries both matching author/type/second -- ambiguous, refuse');
  const noId = storedRevisions(1, { kind: 'ins', id: null, author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v2' });
  assert.equal(changesOf(primaryFor([rev('TextAdd', 'li1', 2)], noId))[0].stableKey, null, 'a stored entry with no w:id at all is never a candidate');
});

test('a NON-list-item change (a plain paragraph, byReviewedElement ok but inList/inTable !== true) never gets a listItem/stableKey field at all', () => {
  const ch = changesOf(primaryFor([rev('TextAdd', 'pi', 1)]));
  assert.equal(ch[0].object.blockIndex, 0);
  assert.equal('inList' in ch[0].object, false);
  assert.equal('stableKey' in ch[0], false, 'the additive stableKey fields are omitted entirely when there is no cell/item to key on');
});

test('tableCell and listItem are mutually exclusive -- a table-cell change (GH #480 U2 B shape) still carries ONLY inTable/cell, never inList, even when storedListItemRevisions is also present', () => {
  const p = normalizeInventory({
    html: '<p>intro</p><table><tr><td>A1</td></tr></table><p>tail</p>',
    document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, allChanges: [rev('TextAdd', 'c00', 1)] }, topLevelIds: [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TBL', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }], tableCellIds: [{ tableIndex: 0, row: 0, col: 0, id: 'c00' }], protection: PROT, shapes: [], charts: [], images: [] },
    paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
  });
  const withBoth = {
    ...p,
    document: {
      ...p.document,
      storedTableCellRevisions: [[[[{ kind: 'ins', id: 'c-id', author: 'A', date: '2026-11-11T18:45:26.123Z', text: 'v1' }]]]],
      storedListItemRevisions: [[[{ kind: 'ins', id: 'ZZ', author: 'A', date: LIVE_DATE_SAME_SECOND, text: 'v1' }]]],
    },
  };
  const ch = changesOf(withBoth);
  assert.equal(ch[0].object.inTable, true);
  assert.equal('inList' in ch[0].object, false);
  assert.equal(ch[0].stableKeyScope, 'stored-w-id:author:date-to-second:cell-anchor-text', 'the cell path is used, never the list one, even though storedListItemRevisions happens to be present too');
});

// ---- locateChangeBlockByReviewedElement, direct calls (no driver capture, no document.* id list) ----

test('direct: a list item\'s OWN engineInternalId resolves it, inList + item, with NO tableCellIds/topLevelIds at all', () => {
  const blocks = [
    { kind: 'paragraph', text: 'intro', engineInternalId: 'pi' },
    { kind: 'list', ordered: false, items: [{ text: 'item A', engineInternalId: 'li0' }, { text: 'item B', engineInternalId: 'li1' }] },
  ];
  const r = locateChangeBlockByReviewedElement('li1', blocks, undefined, undefined, undefined, undefined);
  assert.deepEqual(r, { ok: true, blockIndex: 1, inList: true, item: 1 });
});

test('direct: a list block itself never carries an engineInternalId (attachTo is per-item, never per-block) -- the primary scan does not match on the LIST container', () => {
  const blocks = [{ kind: 'list', ordered: false, items: [{ text: 'item A', engineInternalId: 'li0' }] }];
  const r = locateChangeBlockByReviewedElement('li0', blocks);
  assert.deepEqual(r, { ok: true, blockIndex: 0, inList: true, item: 0 }, 'resolves via the ITEM, never a block-level match (the list block has no own id)');
});

test('direct: the SAME id on a top-level block AND a list item is ambiguous -- refuses, names both', () => {
  const blocks = [
    { kind: 'paragraph', text: 'x', engineInternalId: 'DUP' },
    { kind: 'list', ordered: false, items: [{ text: 'item A', engineInternalId: 'DUP' }] },
  ];
  const r = locateChangeBlockByReviewedElement('DUP', blocks);
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'revision-location-ambiguous');
  assert.deepEqual(r.matchedBlockIndexes, [0]);
  assert.deepEqual(r.matchedListItems, [{ blockIndex: 1, item: 0 }]);
});

test('direct: the SAME id on TWO different list items (even across two list blocks) is ambiguous -- refuses, never guesses either', () => {
  const blocks = [
    { kind: 'list', ordered: false, items: [{ text: 'item A', engineInternalId: 'DUP' }] },
    { kind: 'list', ordered: false, items: [{ text: 'item B', engineInternalId: 'DUP' }] },
  ];
  const r = locateChangeBlockByReviewedElement('DUP', blocks);
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'revision-location-ambiguous');
  assert.deepEqual(r.matchedBlockIndexes, []);
  assert.deepEqual(r.matchedListItems, [{ blockIndex: 0, item: 0 }, { blockIndex: 1, item: 0 }]);
});

test('direct: an UNOBSERVABLE: item engineInternalId never ties a change to that item (the SAME guard the top-level scan already applies)', () => {
  const blocks = [{ kind: 'list', ordered: false, items: [{ text: 'item A', engineInternalId: 'UNOBSERVABLE:read-failed' }] }];
  const r = locateChangeBlockByReviewedElement('UNOBSERVABLE:read-failed', blocks);
  assert.equal(r.ok, false);
  assert.equal(r.reason, 'revision-location-unresolved', 'no engineInternalId match at all (the UNOBSERVABLE guard excludes it) and no topLevelIds passed -- the pre-existing no-fallback-data reason, unchanged');
});
