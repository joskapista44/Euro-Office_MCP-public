'use strict';

/**
 * GH #479 U12.1c (parent #467, issue #492, track mode ON): replace_table_cell no longer refuses `document-track-changes-on-unsupported`. The family's tracked body (U12.1b measured REVERSIBLE: the old text of every
 * paragraph deleted through the paragraph range Delete = a TRACKED deletion, the new text inserted the way the untracked body does -- ONE run with the first paragraph's text properties read BEFORE the deletion) runs inside the
 * family-neutral tracked bracket (families/track-on-bracket.cjs); verify re-proves the write (the target cell reads the new text, new revisions bound to the target table, no before-state revision lost).
 * Offline gate: the decision, the tag, the body shape (fake Builder: the ORDER of the engine calls, multi-paragraph and mixed-property cells included), and the verify shapes. The LIVE decides whether the engine does what
 * U12.1b measured (reject_all == before, accept_all == the track-OFF write) -- nothing here claims it. The other families keep refusing.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const table = require('../../src/adapters/docx/families/table.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const cell = (t, paragraphs = 1) => ({ text: t, paragraphs, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
const GRID = [['A1', 'B1', 'C1'], ['A2', 'B2', 'C2']];
const idsOf = grid => grid.flatMap((r, ri) => r.map((_, ci) => ({ tableIndex: 0, row: ri, col: ci, id: `cell-${ri}-${ci}` })));
// block 0 = 'intro' (engineInternalId pi), block 1 = the table, block 2 = 'tail' (engineInternalId pt)
const primaryFor = (grid, tc, cellOf = cell) => normalizeInventory({
  html: `<p>intro</p>${htmlOf(grid)}<p>tail</p>`,
  document: { tables: [{ rows: grid.map(r => r.map(t => cellOf(t))), gridCalc: null, format: {} }], trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [],
    topLevelIds: [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'tb', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }], tableCellIds: idsOf(grid) },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: [], TextRem: [] }, allChanges: changes });
const chg = (type, author, reviewedElement, i, value = 'v') => ({ type, author, date: 1000 + i, reviewedElement, value, authorSeq: i });
const PRIOR = chg('TextAdd', 'Other', 'pi', 0, 'intro');
const NEWREV = [chg('TextRem', 'Me', 'cell-0-0', 1, 'A1'), chg('TextAdd', 'Me', 'cell-0-0', 2, 'A1 NEW')];
const sel = (text, tableAnchor) => ({ tableCell: { text, tableAnchor } });
const STEP = { intent: 'replace_table_cell', selector: sel('A1', 'C2'), text: 'A1 NEW' };
const STEP_POS = { intent: 'replace_table_cell', selector: { tableCell: { tableAnchor: 'C2', row: 0, column: 0, currentText: 'A1' } }, text: 'A1 NEW' };
const STEP_ROW_BEFORE = { intent: 'insert_table_row_before', selector: sel('A1', 'C2'), terminalRowCount: 3 };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const resolveOf = (step, primary) => table.resolve(primary, step.selector, { operation: opOf(step) });

test('classify: replace_table_cell under track mode ON reaches APPLY through the adapter, with and without a prior revision elsewhere, text and position addressed', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) for (const step of [STEP, STEP_POS]) {
    const r = docxAdapter.classifyOperation(primaryFor(GRID, tc), opOf(step));
    assert.equal(r.state, 'APPLY', `${step.selector.tableCell.row === undefined ? 'text' : 'position'}: ${JSON.stringify(r.evidence)}`);
  }
});

test('NEG: the other table families (insert_table_row_before) and an unreadable revision state keep refusing under track mode ON; a pending revision INSIDE the target table is refused too', () => {
  const r = docxAdapter.classifyOperation(primaryFor(GRID, tcOf(true, [])), opOf(STEP_ROW_BEFORE));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  const r2 = docxAdapter.classifyOperation(primaryFor(GRID, { trackModeOn: 'yes', pendingRevisionCount: 0 }), opOf(STEP));
  assert.equal(r2.state, 'FAIL_CLOSED', 'an unreadable revision state is never APPLY');
  const inTable = docxAdapter.classifyOperation(primaryFor(GRID, tcOf(true, [chg('TextAdd', 'Other', 'cell-1-1', 5, 'B2')])), opOf(STEP));
  assert.equal(inTable.state, 'FAIL_CLOSED', 'a prior revision located in the target table stays refused (the family\'s own pending-revision gate)');
});

test('track mode OFF is unchanged: replace_table_cell classifies APPLY exactly as before', () => {
  assert.equal(docxAdapter.classifyOperation(primaryFor(GRID, tcOf(false, [])), opOf(STEP)).state, 'APPLY');
});

test('resolve tags the target ONLY under track mode ON, in both addressing modes; lower() brackets exactly then, the untracked body is byte-identical to today\'s', () => {
  for (const step of [STEP, STEP_POS]) {
    const op = opOf(step);
    const on = resolveOf(step, primaryFor(GRID, tcOf(true, []))); const off = resolveOf(step, primaryFor(GRID, tcOf(false, [])));
    assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
    assert.deepEqual(table.preDispatchCheck(op, on.target), { ok: true });
    const lowOff = table.lower(op, off.target);
    const bodyOf = op.mode === 'position' ? table.commandBodyPosition : table.commandBody;
    assert.equal(lowOff.body, bodyOf(lowOff.meta)); assert.equal(lowOff.meta.tracked, undefined);
    assert.match(lowOff.body, /RemoveAllElements\(\)/); assert.doesNotMatch(lowOff.body, /range\.Delete\(\)/);
    const lowOn = table.lower(op, on.target);
    assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
    assert.ok(lowOn.body.includes(bodyOf(lowOn.meta)), 'the family\'s tracked body runs inside the bracket');
    assert.doesNotMatch(lowOn.body, /RemoveAllElements\(\)/); assert.doesNotMatch(lowOn.body, /RemoveElement\(/, 'no structural removal in the tracked body');
    assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('range.Delete()') && lowOn.body.indexOf('range.Delete()') < lowOn.body.indexOf('first.AddElement(run)') && lowOn.body.indexOf('first.AddElement(run)') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
    new vm.Script(`(async function(){${lowOn.body}})`);
  }
});

// ---- a fake Builder: the ORDER of the engine calls ----
function run(body, { paragraphs = ['A1'], startTrack = false, restoreFails = false, deleteFails = false } = {}) {
  const log = []; let track = startTrack;
  const PR = { tag: 'pr' };
  const runOf = t => ({ GetClassType: () => 'run', GetText: () => t, GetRange: () => ({ GetTextPr: () => ({ GetFontFamily: () => 'Arial' }) }) });
  const paraOf = (t, idx) => ({
    GetClassType: () => 'paragraph', GetText: () => t, GetElementsCount: () => (t.length ? 1 : 0), GetElement: () => runOf(t),
    GetRange: (a, b) => (a === undefined ? { GetTextPr: () => { log.push(`readPr(${idx})`); return PR; } } : { Delete: () => { log.push(`Delete(${idx},${a}-${b})`); return !deleteFails; } }),
    AddElement: r => { log.push(`AddElement(${idx})`); void r; },
  });
  const paras = paragraphs.map(paraOf);
  const content = { GetText: () => paragraphs.join('\r\n'), GetElementsCount: () => paras.length, GetElement: i => paras[i] };
  const cellObj = { GetContent: () => content };
  const other = { GetContent: () => ({ GetText: () => 'C2', GetElementsCount: () => 1, GetElement: () => paraOf('C2', 9) }) };
  const grid = [[cellObj, other]];
  const row = { GetCellsCount: () => grid[0].length, GetCell: c => grid[0][c] };
  const tbl = { GetRowsCount: () => 1, GetRow: () => row };
  const doc = { GetAllTables: () => [tbl], IsTrackRevisions: () => track, SetTrackRevisions: v => { if (restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const Api = { GetDocument: () => doc, CreateRun: () => ({ AddText: t => log.push(`run.AddText(${t})`), SetTextPr: p => log.push(`run.SetTextPr(${p === PR ? 'pr' : '?'})`), SetFontFamily: f => log.push(`run.SetFontFamily(${f})`) }) };
  const fn = vm.runInNewContext('(function(Api, window){' + body + '})', {});
  const out = fn(Api, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
const loweredFor = (step, grid = GRID, selText) => {
  const s = selText ? { ...step, selector: sel(selText, 'C2') } : step;
  const op = opOf(s); const t = resolveOf(s, primaryFor(grid, tcOf(true, []))).target; return table.lower(op, t);
};

test('tracked body: track ON, the old text deleted through the paragraph range, the pr read BEFORE the deletion, the new run appended to the first paragraph, flag restored, the receipt ok', () => {
  const r = run(loweredFor(STEP).body);
  assert.equal(r.out.ok, true, JSON.stringify(r.out));
  assert.deepEqual(r.log, ['track=true', 'readPr(0)', 'Delete(0,0-2)', 'run.AddText(A1 NEW)', 'run.SetTextPr(pr)', 'run.SetFontFamily(Arial)', 'AddElement(0)', 'track=false']);
  assert.equal(r.track, false);
});

test('tracked body, MULTI-PARAGRAPH / MIXED cell: EVERY non-empty paragraph is deleted (tracked), the new text goes into the FIRST paragraph, an empty paragraph is skipped', () => {
  const grid = [['A1 second line', 'B1', 'C1'], ['A2', 'B2', 'C2']];
  const step = { intent: 'replace_table_cell', selector: sel('A1 second line', 'C2'), text: 'A1 NEW' };
  const low = loweredFor(step, grid);
  const r = run(low.body, { paragraphs: ['A1', '', 'second line'] });
  assert.equal(r.out.ok, true, JSON.stringify(r.out));
  const deletes = r.log.filter(x => x.startsWith('Delete'));
  assert.deepEqual(deletes, ['Delete(0,0-2)', 'Delete(2,0-11)'], 'both text paragraphs deleted, the empty one skipped');
  assert.ok(r.log.indexOf('readPr(0)') < r.log.indexOf(deletes[0]), 'the first paragraph pr is read before ANY deletion');
  assert.equal(r.log[r.log.indexOf('AddElement(0)')], 'AddElement(0)'); assert.ok(!r.log.some(x => x === 'AddElement(2)'));
});

test('tracked body: a failed deletion is a NAMED stage with the flag still restored (never a silent insert on top of the old text); a restore that did not take is a NAMED failure; a prior ON flag is restored to ON', () => {
  const low = loweredFor(STEP);
  const bad = run(low.body, { deleteFails: true });
  assert.equal(bad.out.ok, false); assert.equal(bad.out.reason, 'table-cell-tracked-delete-failed'); assert.equal(bad.out.stage, 'DELETE');
  assert.ok(!bad.log.some(x => x.startsWith('AddElement')), 'no insertion after a failed deletion'); assert.equal(bad.log[bad.log.length - 1], 'track=false');
  const rf = run(low.body, { restoreFails: true });
  assert.equal(rf.out.ok, false); assert.equal(rf.out.reason, 'track-restore-failed'); assert.equal(rf.out.stage, 'TRACK_RESTORE');
  const on = run(low.body, { startTrack: true });
  assert.equal(on.out.ok, true); assert.equal(on.track, true);
});

// ---- verify ----
const before = changes => ({ primary: primaryFor(GRID, tcOf(true, changes)) });
const after = (changes, grid, cellOf) => ({ primary: primaryFor(grid || [['A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']], tcOf(true, changes), cellOf) });

test('verify (tracked): the new text in the target cell + the prior revision kept + new revisions bound to the table = ok at L1 and L3, text and position addressed', () => {
  for (const step of [STEP, STEP_POS]) {
    const op = opOf(step); const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
    const l1 = table.verifyPrimitive(op, b, a); const l3 = table.verifyPreservation(op, b, a);
    assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.textShape, 'final-only'); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2); assert.equal(l1.evidence.tracked, true);
    assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
  }
});

test('verify (tracked): the read may carry the deleted old text before the new one (deleted-plus-final), and the paragraph count may be the original one; both are NAMED shapes', () => {
  const op = opOf(STEP); const b = before([]);
  const dpf = after([...NEWREV], [['A1A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']]);
  const l1 = table.verifyPrimitive(op, b, dpf);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.textShape, 'deleted-plus-final');
  const multiBefore = { primary: primaryFor(GRID, tcOf(true, []), t => cell(t, t === 'A1' ? 2 : 1)) };
  const two = after([...NEWREV], undefined, t => cell(t, t === 'A1 NEW' ? 2 : 1));
  const l1b = table.verifyPrimitive(op, multiBefore, two);
  assert.equal(l1b.ok, true, JSON.stringify(l1b)); assert.equal(l1b.evidence.paragraphs, 2); assert.equal(l1b.evidence.paragraphsBefore, 2);
  const three = after([...NEWREV], undefined, t => cell(t, t === 'A1 NEW' ? 3 : 1));
  assert.equal(table.verifyPrimitive(op, multiBefore, three).ok, false, 'a paragraph count that is neither 1 nor the original one is not claimed');
});

test('verify (tracked) NEG: an UNTRACKED silent write (no new revision), a LOST prior revision, a revision outside the table, a wrong text and a changed shape each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = table.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0); assert.equal(none.evidence.textShape, 'final-only', 'the text alone is fine -- the missing revision is what fails');
  const lost = table.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
  const stray = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('TextAdd', 'Me', 'pt', 9, 'tail')]));
  assert.equal(stray.ok, false); assert.ok(stray.evidence.unboundNewRevisions >= 1, JSON.stringify(stray.evidence));
  const wrong = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], [['A1 OTHER', 'B1', 'C1'], ['A2', 'B2', 'C2']]));
  assert.equal(wrong.ok, false); assert.equal(wrong.evidence.textShape, null);
  const shape = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], [['A1 NEW', 'B1'], ['A2', 'B2', 'C2']]));
  assert.equal(shape.ok, false);
  const unloc = table.verifyPrimitive(op, b, after([PRIOR, chg('TextAdd', 'Me', 'nowhere', 1, 'A1 NEW')]));
  assert.equal(unloc.ok, false); assert.ok(Array.isArray(unloc.evidence.unboundDetail) && unloc.evidence.unboundDetail[0].located === false);
});

test('verify (tracked) L3 still sees a changed OTHER cell: the target-only claim is not loosened', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const l3 = table.verifyPreservation(op, b, after([PRIOR, ...NEWREV], [['A1 NEW', 'B1 CHANGED', 'C1'], ['A2', 'B2', 'C2']]));
  assert.equal(l3.ok, false); assert.deepEqual(l3.evidence.changedCells, ['0:0:1']);
});

test('whole-task check (tracked): exactly one cell reads the new text (final-only or deleted-plus-final); none or two do not; position addressed too', () => {
  const op = opOf(STEP); const fin = g => ({ primary: primaryFor(g, tcOf(true, [PRIOR, ...NEWREV])) });
  assert.equal(table.wholeTaskChecks(op, fin([['A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']]))[0].ok, true);
  assert.equal(table.wholeTaskChecks(op, fin([['A1A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']]))[0].ok, true);
  assert.equal(table.wholeTaskChecks(op, fin(GRID))[0].ok, false);
  assert.equal(table.wholeTaskChecks(op, fin([['A1 NEW', 'A1 NEW', 'C1'], ['A2', 'B2', 'C2']]))[0].ok, false, 'two cells reading the new text is ambiguous');
  assert.equal(table.wholeTaskChecks(opOf(STEP_POS), fin([['A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']]))[0].ok, true);
});

test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok, no tracked fields appear, and the strict old-0/new-1 whole-task check still applies', () => {
  const op = opOf(STEP);
  const b = { primary: primaryFor(GRID, tcOf(false, [])) }; const a = { primary: primaryFor([['A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']], tcOf(false, [])) };
  const l1 = table.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(table.verifyPreservation(op, b, a).ok, true);
  assert.equal(table.wholeTaskChecks(op, a)[0].ok, true);
  const dpf = { primary: primaryFor([['A1A1 NEW', 'B1', 'C1'], ['A2', 'B2', 'C2']], tcOf(false, [])) };
  assert.equal(table.wholeTaskChecks(op, dpf)[0].ok, false, 'deleted-plus-final is a TRACKED shape only; an untracked read of it is not the new text');
});
