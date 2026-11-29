'use strict';
// GH #479 U10.11 v14 (LIVE): (1) an edit_header / edit_footer gate proves location only for the TARGET part -- an unplaced change that cannot sit in the
// target part no longer blocks; (2) update_table_of_contents carries its own L3 (preservation layer) with the pending-revision re-proof.
const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const M = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const tocFam = require('../../src/adapters/docx/families/table-of-contents.cjs');
const { planOperations, docxAdapter } = require('../../src/adapters/docx/adapter.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const rev = (type, el, i = 0) => ({ type, author: 'A', date: 1000 + i, reviewedElement: el, value: type === 'TextAdd' ? `v${i}` : '', authorSeq: i });
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'TOC', classType: 'blockLvlSdt' }];
const P = (id, cls = 'paragraph', part = 'header') => ({ part, section: 0, variant: 'default', id, cls });
const primaryFor = (rows, parts) => normalizeInventory({
  html: '<p>intro</p><p>toc entry</p>',
  document: { tables: [], trackChanges: { trackModeOn: false, pendingRevisionCount: rows.length, allChanges: rows }, topLevelIds: TOP, tableCellIds: [], drawingContentIds: [], partContentIds: parts, sdtContentIds: [{ hostIndex: 1, id: 't1' }], toc: { present: true, index: 1, gallery: 'Table of Contents', entryTexts: ['toc entry'] }, protection: PROT, shapes: [], charts: [], images: [] },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'toc entry', engineInternalId: 'TOC' }],
});
const opOf = step => planOperations({ steps: [step] }).operations[0];
const HOP = () => opOf({ intent: 'edit_header', section: { index: 0, of: 1 }, text: 'new header' });
const gate = (rows, parts, op = HOP()) => M.pendingRevisionTargetGate(primaryFor(rows, parts), op, [], M.partHostsOf(op));

test('part-scoped gate: unplaced changes that name an id outside a fully read, paragraphs-only target part do not block (LIVE finding 1)', () => {
  const parts = [P('h1'), P('f1', 'paragraph', 'footer')];
  assert.equal(gate([rev('ParaAdd', 'x1'), rev('TextRem', 'x2', 1)], parts), null);
});

test('part-scoped gate, NEG. CONTROLS: null element id, a table in the target part, unread/legacy part list, or an id the target carries (ambiguous) keep the refusal', () => {
  assert.equal(gate([rev('ParaAdd', null)], [P('h1')]).evidence.reason, 'pending-revision-location-unproven', 'no element id -> cannot be shown outside');
  assert.equal(gate([rev('ParaAdd', 'x1')], [P('h1'), P('tbl', 'table')]).evidence.reason, 'pending-revision-location-unproven', 'a table may hide cell paragraphs');
  assert.equal(gate([rev('ParaAdd', 'x1')], [{ part: 'header', section: 0, variant: 'default', id: 'h1' }]).evidence.reason, 'pending-revision-location-unproven', 'no class info -> not proven');
  assert.equal(gate([rev('ParaAdd', 'x1')], null).evidence.reason, 'pending-revision-location-unproven', 'unread list');
  assert.equal(gate([rev('ParaAdd', 'h1')], [P('h1')]).evidence.reason, 'target-in-pending-change', 'a hit in the target part still refuses');
});

test('part-scoped relaxation does NOT apply to a TOC (not part-scoped) or a body intent', () => {
  const op = opOf({ intent: 'update_table_of_contents' });
  assert.equal(M.pendingRevisionTargetGate(primaryFor([rev('ParaAdd', 'x1')], [P('h1')]), op, M.tocHostBlocks(primaryFor([], [])), []).evidence.reason, 'pending-revision-location-unproven');
});

test('TOC: the plan places an L3 after the primitive, the family ships verifyPreservation and the adapter calls it', async () => {
  const op = opOf({ intent: 'update_table_of_contents' });
  assert.equal(op.preservationMode, 'POST_PRIMITIVE');
  assert.equal(tocFam.ownsPostPrimitivePreservation, true);
  const before = { primary: primaryFor([rev('TextAdd', 'pi', 0)], [P('h1')]) };
  const after = { primary: primaryFor([rev('TextAdd', 'pi', 0)], [P('h1')]) };
  const l3 = await docxAdapter.verifyPreservation(null, op, before, after);
  assert.ok(l3 && typeof l3.ok === 'boolean', 'a preservation verdict exists (was null before v14)');
  assert.equal(l3.evidence && l3.evidence.pendingRevisionPreservation && l3.evidence.pendingRevisionPreservation.beforeCount, 1);
});

test('TOC L3: a CHANGED pending-revision set fails; a clean (no revision) document still gets an L3 verdict from the outcome proof', async () => {
  const op = opOf({ intent: 'update_table_of_contents' });
  const before = { primary: primaryFor([rev('TextAdd', 'pi', 0), rev('TextAdd', 'pi', 1)], [P('h1')]) };
  const lost = tocFam.verifyPreservation(op, before, { primary: primaryFor([rev('TextAdd', 'pi', 0)], [P('h1')]) });
  assert.equal(lost.ok, false);
  const clean = tocFam.verifyPreservation(op, { primary: primaryFor([], [P('h1')]) }, { primary: primaryFor([], [P('h1')]) });
  assert.equal(typeof clean.ok, 'boolean');
});
