'use strict';
// GH #479 U10.15: set_numbering joins the scoped intents (host = every list block on the target's numbering), and the scoping compares the unplaced change's element id
// with the HOST blocks' own ids (a list item is a top-level paragraph the locator cannot place on a `list` block; U10.13 only tested the inserted text).
const test = require('node:test');
const assert = require('node:assert/strict');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const M = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const item = (text, numId) => ({ text, numbering: { present: true, numId } });
const list = (id, text, numId) => ({ kind: 'list', engineInternalId: id, items: [item(text, numId)] });
const para = (text, id) => ({ kind: 'paragraph', text, engineInternalId: id, numbering: { present: false }, hyperlinks: [], props: {} });
const BLOCKS = [para('intro', 'p0'), list('lA', 'item A', 'n1'), list('lB', 'item B', 'n2'), para('tail', 'p3')];
const TOP = [{ index: 0, id: 'p0', classType: 'paragraph' }, { index: 1, id: 'lA', classType: 'paragraph' }, { index: 2, id: 'lB', classType: 'paragraph' }, { index: 3, id: 'p3', classType: 'paragraph' }];
const ch = (type, el, value, i = 0) => ({ type, author: 'A', date: 1000 + i, reviewedElement: el, value, authorSeq: i });
// blocks[1] engineInternalId is deliberately NOT what the change names, so the locator leaves the change unplaced (the LIVE shape: a list item, "unprovable")
const primaryFor = (rows, over = {}) => ({
  blocks: BLOCKS.map(b => (b.kind === 'list' ? { ...b, engineInternalId: null } : b)),
  document: { trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, protection: PROT, bookmarks: [], inMainBody: true, topLevelIds: TOP, tableCellIds: [], ...over },
});
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const SN = () => opOf({ intent: 'set_numbering', selector: { text: 'item A' }, start: 5 });
const BM = () => opOf({ intent: 'add_bookmark', selector: { text: 'item A' }, name: 'bm1' });
const gate = (rows, over, op = SN(), hosts = [1]) => M.pendingRevisionTargetGate(primaryFor(rows, over), op, hosts);

test('set_numbering: the LIVE shape (a tracked list item + its ParaAdd on ANOTHER list / paragraph) no longer blocks', () => {
  assert.equal(gate([ch('TextAdd', 'lB', 'item B'), ch('ParaAdd', 'lB', '', 1)]), null);
  assert.equal(gate([ch('ParaAdd', 'p3', '')]), null);
});

test('NEG. CONTROLS: an unplaced change whose id IS a host list item (ParaAdd, empty value) still refuses -- set_numbering AND add_bookmark (the U10.13 hole)', () => {
  assert.equal(gate([ch('ParaAdd', 'lA', '')]).evidence.reason, 'pending-revision-location-unproven');
  assert.equal(gate([ch('TextAdd', 'lA', 'item A'), ch('ParaAdd', 'lA', '', 1)]).evidence.reason, 'pending-revision-location-unproven');
  assert.equal(gate([ch('ParaAdd', 'lA', '')], undefined, BM()).evidence.reason, 'pending-revision-location-unproven', 'add_bookmark on a list item: the id is the host');
  assert.equal(gate([ch('TextAdd', 'lB', 'item A')]).evidence.reason, 'pending-revision-location-unproven', 'text found in the host');
  assert.equal(gate([ch('ParaAdd', null, '')]).evidence.reason, 'pending-revision-location-unproven', 'null id');
  assert.equal(gate([ch('ParaAdd', 'lB', '')], { topLevelIds: undefined }).evidence.reason, 'pending-revision-location-unproven', 'ids not read');
  assert.equal(gate([ch('ParaAdd', 'lB', '')], { topLevelIds: TOP.slice(0, 3) }).evidence.reason, 'pending-revision-location-unproven', 'ids misaligned');
});

test('a host TABLE cell id is a host id', () => {
  const blocks = [{ kind: 'table', rows: [[{ text: 'cell' }]] }, para('x', 'p1')];
  const pr = rows => ({ blocks, document: { trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, protection: PROT, bookmarks: [], inMainBody: true, topLevelIds: [{ index: 0, id: 'tb', classType: 'table' }, { index: 1, id: 'p1', classType: 'paragraph' }], tableCellIds: [{ tableIndex: 0, row: 0, col: 0, id: 'c1' }] } });
  const op = opOf({ intent: 'add_bookmark', selector: { text: 'cell' }, name: 'bm2' });
  assert.equal(M.pendingRevisionTargetGate(pr([ch('ParaAdd', 'c1', '')]), op, [0]).evidence.reason, 'target-in-pending-change', 'the locator places a cell-paragraph change on its table: a located hit');
  assert.equal(M.pendingRevisionTargetGate(pr([ch('ParaAdd', 'zz', '')]), op, [0]), null);
});

// ---- U10.16: a host table holding a NESTED table keeps the full fail-closed rule (the cell-id list does not walk nested tables) ------------------------
test('a host table with a nested table: an unplaced empty-valued change stays refused (NEG); the same table without one lets it through (POZ)', () => {
  const mk = nested => ({ blocks: [{ kind: 'table', rows: [[{ text: 'cell', ...(nested === undefined ? {} : { nestedTables: nested }) }]] }, para('x', 'p1')], document: { trackChanges: { trackModeOn: false, pendingRevisionCount: 1, allChanges: [ch('ParaAdd', 'zz', '')] }, protection: PROT, bookmarks: [], inMainBody: true, topLevelIds: [{ index: 0, id: 'tb', classType: 'table' }, { index: 1, id: 'p1', classType: 'paragraph' }], tableCellIds: [{ tableIndex: 0, row: 0, col: 0, id: 'c1' }] } });
  const op = opOf({ intent: 'add_bookmark', selector: { text: 'cell' }, name: 'bm3' });
  const R = nested => M.pendingRevisionTargetGate(mk(nested), op, [0]);
  assert.equal(R(undefined), null, 'POZ: no nested table');
  assert.equal(R([]), null, 'POZ: an empty nested list');
  assert.equal(R([{ rows: [[{ text: 'inner' }]] }]).evidence.reason, 'pending-revision-location-unproven', 'NEG: a nested table');
  assert.equal(R('UNOBSERVABLE:read-failed').evidence.reason, 'pending-revision-location-unproven', 'NEG: an unreadable nested read');
});
