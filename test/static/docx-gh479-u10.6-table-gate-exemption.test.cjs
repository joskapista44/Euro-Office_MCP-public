'use strict';
// GH #479 U10.6 (track mode OFF only): the nine table-structure / cell-content intents on a document with pending tracked changes --
// the exemption from `document-has-pending-revisions` (only), the dispatch-BEFORE target gate (host = the target table's block), and the
// pending-revision L3 re-proof wrapped around each family's own verifyPreservation.
const test = require('node:test');
const assert = require('node:assert/strict');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const tableCell = require('../../src/adapters/docx/families/table.cjs');
const tableRow = require('../../src/adapters/docx/families/table-row.cjs');
const tableColumn = require('../../src/adapters/docx/families/table-column.cjs');
const tableMergeSplit = require('../../src/adapters/docx/families/table-merge-split.cjs');
const m = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const rows = n => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author: 'A', date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const cell = t => ({ text: t, paragraphs: 1, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const GRID = [['A1', 'B1', 'C1'], ['A2', 'B2', 'C2']];
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
// block 0 = 'intro' (engineInternalId pi), block 1 = the table, block 2 = 'tail' (engineInternalId pt)
const primaryFor = tc => normalizeInventory({
  html: `<p>intro</p>${htmlOf(GRID)}<p>tail</p>`,
  document: { tables: [{ rows: GRID.map(r => r.map(cell)), gridCalc: null, format: {} }], ...(tc === undefined ? {} : { trackChanges: tc }), protection: PROT, shapes: [], charts: [], images: [] },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const sel = (text, tableAnchor) => ({ tableCell: { text, tableAnchor } });
const STEPS = {
  replace_table_cell: { intent: 'replace_table_cell', selector: sel('A1', 'C2'), text: 'X1' },
  insert_table_row_before: { intent: 'insert_table_row_before', selector: sel('A1', 'C2'), terminalRowCount: 3 },
  insert_table_row_after: { intent: 'insert_table_row_after', selector: sel('A1', 'C2'), terminalRowCount: 3 },
  delete_table_row: { intent: 'delete_table_row', selector: sel('A1', 'C2'), terminalRowCount: 1 },
  insert_table_column_before: { intent: 'insert_table_column_before', selector: sel('A1', 'C2'), terminalColumnCount: 4 },
  insert_table_column_after: { intent: 'insert_table_column_after', selector: sel('A1', 'C2'), terminalColumnCount: 4 },
  delete_table_column: { intent: 'delete_table_column', selector: sel('A1', 'C2'), terminalColumnCount: 2 },
  merge_table_cells: { intent: 'merge_table_cells', selector: sel('A1', 'C2'), endSelector: { tableCell: { text: 'B1' } }, terminalMergedText: 'A1 B1', terminalMergedSpan: { rows: 1, cols: 2 } },
  split_table_cell: { intent: 'split_table_cell', selector: sel('A1', 'C2'), splitRows: 1, splitCols: 2 },
};
const FAMILY = { replace_table_cell: tableCell, insert_table_row_before: tableRow, insert_table_row_after: tableRow, delete_table_row: tableRow, insert_table_column_before: tableColumn, insert_table_column_after: tableColumn, delete_table_column: tableColumn, merge_table_cells: tableMergeSplit, split_table_cell: tableMergeSplit };
const opOf = intent => { const p = planOperations({ steps: [STEPS[intent]] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const NONE = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [] };
const UNLOCATED = { trackModeOn: false, pendingRevisionCount: 4, allChanges: rows(4) };
const LOCATED_ELSEWHERE = { trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ ...rows(1)[0], reviewedElement: 'pi' }] };
const TRACK_ON = { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] };
const INTENTS = Object.keys(STEPS);

test('the table exemption list is exactly the nine intents, disjoint from the earlier lists, and every one is target-gated', () => {
  assert.deepEqual([...m.PENDING_REVISIONS_EXEMPT_TABLE_INTENTS].sort(), [...INTENTS].sort());
  for (const other of [m.PENDING_REVISIONS_EXEMPT_DOC_INTENTS, m.PENDING_REVISIONS_EXEMPT_OBJECT_INTENTS, m.PENDING_REVISIONS_EXEMPT_INSERT_INTENTS, m.PENDING_REVISIONS_EXEMPT_REMOVAL_INTENTS]) {
    assert.equal(m.PENDING_REVISIONS_EXEMPT_TABLE_INTENTS.filter(i => other.includes(i)).length, 0);
  }
  for (const i of INTENTS) assert.ok(m.PENDING_REVISIONS_TARGET_GATED_INTENTS.includes(i), i);
  assert.equal(m.PENDING_REVISIONS_TARGET_GATED_INTENTS.length, 28, 'the six object/boundary + the nine table + the four text-anchored (U10.9) + the three part intents (U10.11) + the six note intents (U10.10)');
});

for (const intent of INTENTS) {
  test(`${intent}: a clean-state fixture reaches APPLY (control -- the fixture and the step shape are real)`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(NONE), opOf(intent));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });
  test(`${intent}: a pending change located OUTSIDE the table does not stop it (the exemption opened, the gate has no objection)`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(LOCATED_ELSEWHERE), opOf(intent));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  });
  test(`${intent}: a pending change that cannot be LOCATED is refused BEFORE dispatch, named pending-revision-location-unproven, with the table host and the unlocated types`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(UNLOCATED), opOf(intent));
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'pending-revision-location-unproven');
    assert.deepEqual(r.evidence.hostBlockIndexes, [1], 'the host is the table block');
    assert.equal(r.evidence.unresolvedCount, 4);
    assert.equal(r.evidence.pendingRevisionCount, 4);
    assert.ok(r.evidence.unresolved.length > 0 && r.evidence.unresolved.length <= 5);
  });
  test(`RED CONTROL: ${intent} on a TRACK-MODE-ON document ${intent === 'insert_table_row_after' ? 'now reaches APPLY (GH #479 U11.3b opened it, tracked bracket)' : intent === 'replace_table_cell' ? 'now reaches APPLY (GH #479 U12.1c opened it, tracked bracket)' : 'STILL refuses document-track-changes-on-unsupported'}`, () => {
    const r = docxAdapter.classifyOperation(primaryFor(TRACK_ON), opOf(intent));
    if (intent === 'insert_table_row_after' || intent === 'replace_table_cell') { assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence)); return; }
    assert.equal(r.state, 'FAIL_CLOSED');
    assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  });
  test(`${intent}: L3 -- the family's own verifyPreservation reports a changed revision count by name, and an unreadable count as unmeasured`, () => {
    const family = FAMILY[intent];
    const op = opOf(intent);
    const before = { primary: primaryFor({ trackModeOn: false, pendingRevisionCount: 4, allChanges: rows(4) }) };
    const lost = family.verifyPreservation(op, before, { primary: primaryFor({ trackModeOn: false, pendingRevisionCount: 2, allChanges: rows(2) }) });
    assert.equal(lost.ok, false);
    assert.equal(lost.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
    const unread = family.verifyPreservation(op, before, { primary: primaryFor(undefined) });
    assert.equal(unread.evidence.pendingRevisionPreservation.unmeasured, true);
  });
}

test('a pending change located IN a host block is target-in-pending-change (the gate is the shared one: host = the block index list the family computed)', () => {
  const op = opOf('delete_table_row');
  const r = m.pendingRevisionTargetGate(primaryFor(LOCATED_ELSEWHERE), op, [0]);
  assert.equal(r.evidence.reason, 'target-in-pending-change');
  assert.deepEqual(r.evidence.hostBlockIndexes, [0]);
  assert.equal(m.pendingRevisionTargetGate(primaryFor(LOCATED_ELSEWHERE), op, [1]), null, 'located in block 0 only; the table block (1) is the host');
});

test('tableHostsOf: the ti-th table maps to its own top-level block; an unknown index maps to nothing', () => {
  const primary = primaryFor(NONE);
  assert.deepEqual(m.tableHostsOf(primary, 0), [1]);
  assert.deepEqual(m.tableHostsOf(primary, 1), []);
  assert.deepEqual(m.tableHostsOf(primary, null), []);
});

test('a document that never asked for its revision state has nothing to gate on (same convention as the other gated intents)', () => {
  for (const intent of INTENTS) assert.equal(docxAdapter.classifyOperation(primaryFor(undefined), opOf(intent)).state, 'APPLY', intent);
});
