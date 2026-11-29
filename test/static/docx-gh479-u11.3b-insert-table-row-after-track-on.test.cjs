'use strict';

/**
 * GH #479 U11.3b (parent #467, track mode ON, opening #2 of the 9 REVERSIBLE families): insert_table_row_after no longer refuses `document-track-changes-on-unsupported`; the family's OWN unchanged
 * command body runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (the rows + cell texts as before, new revisions bound to the target
 * table, no before-state revision lost). Offline gate: the decision, the tag, the body shape (fake Builder: the order of the engine calls), and the verify shapes. The LIVE decides whether the engine does
 * what U11.1b measured (reject_all == before, accept_all == the track-OFF write) -- nothing here claims it. insert_table_row_before / delete_table_row (same family) keep refusing.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const tableRow = require('../../src/adapters/docx/families/table-row.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const cell = t => ({ text: t, paragraphs: 1, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
const GRID = [['A1', 'B1', 'C1'], ['A2', 'B2', 'C2']];
const GRID_AFTER = [['A1', 'B1', 'C1'], ['', '', ''], ['A2', 'B2', 'C2']];
const idsOf = grid => grid.flatMap((r, ri) => r.map((_, ci) => ({ tableIndex: 0, row: ri, col: ci, id: `cell-${ri}-${ci}` })));
// block 0 = 'intro' (engineInternalId pi), block 1 = the table, block 2 = 'tail' (engineInternalId pt)
const primaryFor = (grid, tc) => normalizeInventory({
  html: `<p>intro</p>${htmlOf(grid)}<p>tail</p>`,
  document: { tables: [{ rows: grid.map(r => r.map(cell)), gridCalc: null, format: {} }], trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [],
    topLevelIds: [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'tb', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }], tableCellIds: idsOf(grid) },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: [], TextRem: [] }, allChanges: changes });
const chg = (type, author, reviewedElement, i, value = 'v') => ({ type, author, date: 1000 + i, reviewedElement, value, authorSeq: i });
const PRIOR = chg('TextAdd', 'Other', 'pi', 0, 'intro');
const NEWROW = [chg('RowAdd', 'Me', 'cell-1-0', 1), chg('RowAdd', 'Me', 'cell-1-1', 2)];
const sel = (text, tableAnchor) => ({ tableCell: { text, tableAnchor } });
const STEP = { intent: 'insert_table_row_after', selector: sel('A1', 'C2'), terminalRowCount: 3 };
const STEP_BEFORE = { intent: 'insert_table_row_before', selector: sel('A1', 'C2'), terminalRowCount: 3 };
const STEP_DELETE = { intent: 'delete_table_row', selector: sel('A1', 'C2'), terminalRowCount: 1 };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('classify: insert_table_row_after under track mode ON reaches APPLY through the adapter, with and without a prior revision elsewhere', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) {
    const r = docxAdapter.classifyOperation(primaryFor(GRID, tc), opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  }
});
test('NEG: insert_table_row_before and delete_table_row (the same family) and an unreadable revision state keep refusing under track mode ON', () => {
  for (const step of [STEP_BEFORE, STEP_DELETE]) {
    const r = docxAdapter.classifyOperation(primaryFor(GRID, tcOf(true, [])), opOf(step));
    assert.equal(r.state, 'FAIL_CLOSED', step.intent); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  }
  const r2 = docxAdapter.classifyOperation(primaryFor(GRID, { trackModeOn: 'yes', pendingRevisionCount: 0 }), opOf(STEP));
  assert.equal(r2.state, 'FAIL_CLOSED', 'an unreadable revision state is never APPLY (the family\'s own pending-revision gate refuses it)');
});
test('resolve tags the target ONLY under track mode ON and ONLY for insert_table_row_after; lower() brackets exactly then, the untracked body is byte-identical to today\'s', () => {
  const op = opOf(STEP);
  const on = tableRow.resolve(primaryFor(GRID, tcOf(true, [])), STEP.selector, { operation: op }); const off = tableRow.resolve(primaryFor(GRID, tcOf(false, [])), STEP.selector, { operation: op });
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  const before = opOf(STEP_BEFORE);
  assert.equal('__trackedWrite' in tableRow.resolve(primaryFor(GRID, tcOf(true, [])), STEP_BEFORE.selector, { operation: before }).target, false, 'insert_table_row_before is not opened');
  assert.deepEqual(tableRow.preDispatchCheck(op, on.target), { ok: true });
  const lowOff = tableRow.lower(op, off.target);
  assert.equal(lowOff.body, tableRow.commandBody(lowOff.meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = tableRow.lower(op, on.target);
  assert.ok(lowOn.body.includes(tableRow.commandBody({ ...lowOn.meta, tracked: undefined, sessionAuthor: undefined })), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('t.AddRow') && lowOn.body.indexOf('t.AddRow') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
});

// ---- a fake Builder: the ORDER of the engine calls ----
function run(body, over = {}) {
  const log = []; let track = over.startTrack === true;
  const cellObj = t => ({ GetContent: () => ({ GetText: () => t, GetElement: () => ({ AddText: x => log.push(`AddText(${x})`) }), GetElementsCount: () => 1 }) });
  const grid = GRID.map(r => r.map(cellObj));
  const row = r => ({ GetCellsCount: () => grid[r].length, GetCell: c => grid[r][c] });
  const table = { GetRowsCount: () => grid.length, GetRow: r => row(r), AddRow: (c, before) => { log.push(`AddRow(before=${before},track=${track})`); grid.splice(1, 0, ['', '', ''].map(cellObj)); return true; } };
  const doc = { GetAllTables: () => [table], IsTrackRevisions: () => track, SetTrackRevisions: v => { if (over.restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const fn = vm.runInNewContext('(function(Api, window){' + body + '})', {});
  const out = fn({ GetDocument: () => doc }, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
const lowered = () => { const op = opOf(STEP); const t = tableRow.resolve(primaryFor(GRID, tcOf(true, [])), STEP.selector, { operation: op }).target; return tableRow.lower(op, t); };
test('tracked body: track ON before AddRow, the row added INSIDE the bracket after the target row, flag restored, the family receipt kept', () => {
  const r = run(lowered().body);
  assert.equal(r.out.ok, true, JSON.stringify(r.out)); assert.equal(r.out.addOk, 'true');
  assert.deepEqual(r.log.filter(x => x.startsWith('AddRow')), ['AddRow(before=false,track=true)']);
  assert.equal(r.log[0], 'track=true'); assert.equal(r.log[r.log.length - 1], 'track=false'); assert.equal(r.track, false);
});
test('tracked body: a restore that did not take is a NAMED failure; a prior track-ON flag is restored to ON; a target miss is the family\'s own named stage with the flag still restored', () => {
  const r = run(lowered().body, { restoreFails: true });
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'track-restore-failed'); assert.equal(r.out.stage, 'TRACK_RESTORE');
  const on = run(lowered().body, { startTrack: true });
  assert.equal(on.out.ok, true); assert.equal(on.track, true);
  const op = opOf({ ...STEP, selector: sel('NOT THERE', 'C2') });
  const miss = run(tableRow.lower(op, { kind: 'table_row', text: 'NOT THERE', tableAnchor: 'C2', __trackedWrite: true }).body);
  assert.equal(miss.out.ok, false); assert.equal(miss.out.stage, 'target-identity'); assert.equal(miss.log[miss.log.length - 1], 'track=false');
});

// ---- verify ----
const before = changes => ({ primary: primaryFor(GRID, tcOf(true, changes)) });
const after = (changes, grid = GRID_AFTER) => ({ primary: primaryFor(grid, tcOf(true, changes)) });
test('verify (tracked): the new empty row + the prior revision kept + new revisions bound to the table = ok, at L1 and L3', () => {
  const op = opOf(STEP); const b = before([PRIOR]); const a = after([PRIOR, ...NEWROW]);
  const l1 = tableRow.verifyPrimitive(op, b, a); const l3 = tableRow.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2); assert.equal(l1.evidence.rowsOk, true);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});
test('verify (tracked) NEG: no new revision (an UNTRACKED silent write), a LOST prior revision, a revision outside the table, and a wrong row shape each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = tableRow.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0); assert.equal(none.evidence.rowsOk, true, 'the rows alone are fine -- the missing revision is what fails');
  const lost = tableRow.verifyPreservation(op, b, after([...NEWROW]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
  const stray = tableRow.verifyPrimitive(op, b, after([PRIOR, ...NEWROW, chg('TextAdd', 'Me', 'pt', 9, 'tail')]));
  assert.equal(stray.ok, false); assert.ok(stray.evidence.unboundNewRevisions >= 1 || stray.evidence.newRevisions >= 3, JSON.stringify(stray.evidence));
  const wrong = tableRow.verifyPrimitive(op, b, after([PRIOR, ...NEWROW], [['A1', 'B1', 'C1'], ['A2', 'B2', 'C2'], ['', '', '']]));
  assert.equal(wrong.ok, false); assert.equal(wrong.evidence.rowsOk, false, 'the new row is on the wrong side');
  const unloc = tableRow.verifyPrimitive(op, b, after([PRIOR, chg('RowAdd', 'Me', 'nowhere', 1)]));
  assert.equal(unloc.ok, false); assert.ok(Array.isArray(unloc.evidence.unboundDetail) && unloc.evidence.unboundDetail[0].located === false, 'an unlocated revision is NOT bound, and the evidence names why');
});
test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: primaryFor(GRID, tcOf(false, [])) }; const a = { primary: primaryFor(GRID_AFTER, tcOf(false, [])) };
  const l1 = tableRow.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(tableRow.verifyPreservation(op, b, a).ok, true);
});
