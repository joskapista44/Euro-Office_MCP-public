'use strict';

/**
 * GH #479 U11.3c-2 (a LIVE finding, named a PRE-EXISTING boundary by the U11.3c card's own review
 * before it was fixed here): adapter.cjs's own `adapterTrackChangesGate`
 * deliberately leaves `revision-state-unobservable` OUT of its blanket refusal (its own header
 * comment, GH #418 v4) -- by design, so it never masks a MORE-SPECIFIC family-level refusal for the
 * 8 EXACT_PARAGRAPH_LOOKUP-based families, each of which carries its OWN copy of the
 * `trackChangesRefusal`-wrapping classify(). table-insert.cjs never had one: an unreadable
 * revision state (e.g. a non-boolean trackModeOn) reached NEITHER gate, and classify() dispatched
 * APPLY regardless.
 *
 * RED CONTROL (offline, on main@21e36cbf, BEFORE this file's fix -- not re-run here, since the
 * fixture is identical to the GREEN test below and the base commit is no longer checked out in
 * this worktree): `docxAdapter.classifyOperation(primary, insertTableOp)` returned
 * `{ state: 'APPLY', evidence: { anchor: ... } }` for every malformed-trackChanges shape this file
 * now asserts FAIL_CLOSED -- confirmed via the production `normalizeInventory` pipeline (not a
 * hand-rolled shape): a non-boolean trackModeOn collapses to the string
 * `'UNOBSERVABLE:trackChanges: malformed shape'` (inventory.cjs's own `trackChangesOf`), which
 * table-insert.cjs's old classify() never looked at at all.
 *
 * GH #479 U11.3c-2's own enumeration of EVERY family reached via a TRACK_MODE_DEFERRED_* list
 * (adapter.cjs, the six lists just above `adapterTrackChangesGate`'s final return):
 *   rewrite_paragraph                                    text.cjs            already protected (own trackChangesRefusal copy)
 *   insert_paragraph_before/after, delete_paragraph       paragraph.cjs       already protected (own trackChangesRefusal copy)
 *   format_text                                          formatting.cjs      already protected (own trackChangesRefusal copy)
 *   remove_list                                          list.cjs            already protected (own trackChangesRefusal copy)
 *   insert_paragraphs                                     paragraphs-insert.cjs  already protected (own trackChangesRefusal copy, GH #418 v4's own comment names it explicitly)
 *   insert_table_row_after                                table-row.cjs       already protected, INCIDENTALLY: its own classify() never calls trackChangesRefusal either,
 *                                                                              but every intent this family handles is `isExemptTable`, so classify() always also runs
 *                                                                              `pendingRevisionTargetGate` on APPLY -- and THAT gate's own first check
 *                                                                              (`typeof tc !== 'object'`) happens to reject the SAME collapsed-string shape too (reason
 *                                                                              `pending-revision-location-unproven`, not `revision-state-unobservable` -- a different name,
 *                                                                              same fail-closed destination). Confirmed below (NEG control); left UNTOUCHED -- not broken,
 *                                                                              and renaming an already-correct reason is out of this card's own scope.
 *   insert_table                                          table-insert.cjs    *** THE GAP THIS FILE FIXES *** -- classify() called neither gate at all.
 *
 * OUT OF SCOPE: content-control-value (a separate, in-progress U11.3e-2) is a DIFFERENT family
 * (content-control.cjs) on a DIFFERENT exemption axis
 * (PENDING_REVISIONS_EXEMPT_ANCHORED_INTENTS, not any TRACK_MODE_DEFERRED_* list) -- named here,
 * not touched.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');

const ANCHOR = 'GH479U11.3c-2 anchor';
const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const CLEAN_TC = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [] };
const primaryWith = tc => normalizeInventory({
  paragraphs: [{ text: ANCHOR, sectionIndex: 0 }, { text: 'GH479U11.3c-2 tail', sectionIndex: 0 }],
  html: `<p>${ANCHOR}</p><p>GH479U11.3c-2 tail</p>`,
  document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tc, protection: PROT },
});
const STEP = { intent: 'insert_table', selector: { afterParagraph: ANCHOR }, rows: 1, cols: 1, cells: [['x']] };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('GREEN: insert_table refuses, named revision-state-unobservable, no dispatch -- a non-boolean trackModeOn', () => {
  const primary = primaryWith({ trackModeOn: 'yes', pendingRevisionCount: 0, allChanges: [] });
  // the real pipeline collapses this to the string sentinel -- confirm the fixture is realistic, not a hand-rolled shape the production path never produces.
  assert.equal(primary.document.trackChanges, 'UNOBSERVABLE:trackChanges: malformed shape');
  const r = docxAdapter.classifyOperation(primary, opOf(STEP));
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r));
  assert.equal(r.evidence.reason, 'revision-state-unobservable');
});

test('GREEN: the same refusal for every other unreadable shape (not a boolean trackModeOn, not an integer pendingRevisionCount, negative count)', () => {
  const cases = [
    { trackModeOn: 'not-a-boolean', pendingRevisionCount: 0 },
    { trackModeOn: false, pendingRevisionCount: 'not-a-number' },
    { trackModeOn: false, pendingRevisionCount: -1 },
    'UNOBSERVABLE:trackChanges: IsTrackRevisions did not return a boolean',
  ];
  for (const tc of cases) {
    const primary = primaryWith(tc);
    const r = docxAdapter.classifyOperation(primary, opOf(STEP));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(tc));
    assert.equal(r.evidence.reason, 'revision-state-unobservable', JSON.stringify(tc));
  }
});

test('POSITIVE CONTROL: a confirmed-clean document (track mode off, zero pending revisions) still dispatches APPLY, unaffected', () => {
  const primary = primaryWith(CLEAN_TC);
  const r = docxAdapter.classifyOperation(primary, opOf(STEP));
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
});

test('POSITIVE CONTROL: a document that never asked about tracked changes at all (trackChanges undefined) still dispatches APPLY, unaffected', () => {
  const primary = primaryWith(undefined);
  assert.equal(primary.document.trackChanges, undefined);
  const r = docxAdapter.classifyOperation(primary, opOf(STEP));
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
});

test('NEG CONTROL: insert_table_row_after (table-row.cjs) was ALREADY fail-closed on the same unreadable shape, incidentally, via pendingRevisionTargetGate -- left untouched by this card', () => {
  const cell = t => ({ text: t, paragraphs: 1, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
  const grid = [['A1', 'B1']];
  const htmlOf = g => `<table>${g.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
  const idsOf = g => g.flatMap((r, ri) => r.map((_, ci) => ({ tableIndex: 0, row: ri, col: ci, id: `cell-${ri}-${ci}` })));
  const primary = normalizeInventory({
    html: `<p>${ANCHOR}</p>${htmlOf(grid)}<p>tail</p>`,
    document: {
      tables: [{ rows: grid.map(r => r.map(cell)), gridCalc: null, format: {} }], trackChanges: { trackModeOn: 'yes', pendingRevisionCount: 0, allChanges: [] }, protection: PROT,
      shapes: [], charts: [], images: [],
      topLevelIds: [{ index: 0, id: 'pa', classType: 'paragraph' }, { index: 1, id: 'tb', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }], tableCellIds: idsOf(grid),
    },
    paragraphs: [{ text: ANCHOR, engineInternalId: 'pa' }, { text: 'tail', engineInternalId: 'pt' }],
  });
  const op = opOf({ intent: 'insert_table_row_after', selector: { tableCell: { text: 'A1', tableAnchor: 'B1' } }, terminalRowCount: 2 });
  const r = docxAdapter.classifyOperation(primary, op);
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r));
  assert.equal(r.evidence.reason, 'pending-revision-location-unproven', 'a different name than revision-state-unobservable, same fail-closed destination -- not this card\'s to rename');
});

test('RED CONTROL (regression guard for the TRACKED path): track mode ON (a readable, true boolean) still steps aside to the tracked-bracket write, unchanged by this fix', () => {
  const primary = primaryWith({ trackModeOn: true, pendingRevisionCount: 0, allChanges: [] });
  const r = docxAdapter.classifyOperation(primary, opOf(STEP));
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
});
