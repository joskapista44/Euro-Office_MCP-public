'use strict';

/**
 * GH #479 U12.1d (parent #467, issue #492): the U12.1c LIVE on a TWO-paragraph, mixed-formatting cell showed the engine side REVERSIBLE (reject == original, accept == track OFF) while the product's tracked verify failed (L1 FAIL ->
 * DISPATCHED_OUTCOME_UNKNOWN -> no save), and the receipt did not say why. Two things, both gated offline here:
 *   (1) the failing tracked L1 / L3 carry `reason` + `detail` in the WHITELISTED fields (write-tools.cjs failureOf keeps only those scalars on the DISPATCHED_OUTCOME_UNKNOWN branch), with the four L1 proofs separate;
 *   (2) the text shape of a deleted two-paragraph cell: the new run sits in the FIRST paragraph and the pending-deleted text of every paragraph is still read, so the new text lands BETWEEN the deleted paragraphs. That is a
 *       NAMED shape (deleted-with-final-spliced: the OLD text with the new text inserted ONCE -- removing it once leaves EXACTLY the old text), accepted by L1 and by the whole-task check; nothing looser is.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const table = require('../../src/adapters/docx/families/table.cjs');
const { mapExecutionResult } = require('../../src/server/write-tools.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const cell = (t, paragraphs = 1) => ({ text: t, paragraphs, simple: true, format: {}, inline: [], paraFormats: [{ text: t, format: {} }] });
const htmlOf = grid => `<table>${grid.map(r => `<tr>${r.map(t => `<td>${t}</td>`).join('')}</tr>`).join('')}</table>`;
const idsOf = grid => grid.flatMap((r, ri) => r.map((_, ci) => ({ tableIndex: 0, row: ri, col: ci, id: `cell-${ri}-${ci}` })));
const primaryFor = (grid, tc, cellOf = cell) => normalizeInventory({
  html: `<p>intro</p>${htmlOf(grid)}<p>tail</p>`,
  document: { tables: [{ rows: grid.map(r => r.map(t => cellOf(t))), gridCalc: null, format: {} }], trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [],
    topLevelIds: [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'tb', classType: 'table' }, { index: 2, id: 'pt', classType: 'paragraph' }], tableCellIds: idsOf(grid) },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: [], TextRem: [] }, allChanges: changes });
const chg = (type, author, reviewedElement, i, value = 'v') => ({ type, author, date: 1000 + i, reviewedElement, value, authorSeq: i });
const PRIOR = chg('TextAdd', 'Other', 'pi', 0, 'intro');
const NEWREV = [chg('TextRem', 'Me', 'cell-0-0', 1, 'first'), chg('TextRem', 'Me', 'cell-0-0', 2, 'second'), chg('TextAdd', 'Me', 'cell-0-0', 3, 'NEW')];
// the two-paragraph cell: paragraphs "first" and "second" read joined and whitespace-normalized
const OLD = 'first second';
const STEP = { intent: 'replace_table_cell', selector: { tableCell: { text: OLD, tableAnchor: 'C2' } }, text: 'NEW' };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const grid = t => [[t, 'B1', 'C1'], ['A2', 'B2', 'C2']];
const before = changes => ({ primary: primaryFor(grid(OLD), tcOf(true, changes), t => cell(t, t === OLD ? 2 : 1)) });
const after = (changes, text, paragraphs = 2) => ({ primary: primaryFor(grid(text), tcOf(true, changes), t => cell(t, t === text ? paragraphs : 1)) });

// the shape function is internal; it is observed through verifyPrimitive's evidence.textShape and the whole-task check
const shapeOf = text => table.verifyPrimitive(opOf(STEP), before([PRIOR]), after([PRIOR, ...NEWREV], text)).evidence.textShape;

test('verify (tracked) on the LIVE two-paragraph shape: the new text in the FIRST paragraph, both deleted paragraphs still read => deleted-with-final-spliced, ok at L1 and L3', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  for (const text of ['firstNEW second', 'NEWfirst second', 'first secondNEW', 'first NEW second']) {
    const a = after([PRIOR, ...NEWREV], text);
    const l1 = table.verifyPrimitive(op, b, a);
    assert.equal(l1.ok, true, `${text}: ${JSON.stringify(l1.evidence)}`);
    assert.ok(['deleted-with-final-spliced', 'deleted-plus-final'].includes(l1.evidence.textShape), `${text}: ${l1.evidence.textShape}`);
    assert.equal('reason' in l1.evidence, false, 'a passing verify carries no failure reason');
    assert.equal(table.verifyPreservation(op, b, a).ok, true, text);
  }
  assert.equal(shapeOf('firstNEW second'), 'deleted-with-final-spliced');
  assert.equal(shapeOf('NEW'), 'final-only');
  assert.equal(shapeOf('first secondNEW'), 'deleted-plus-final');
});

test('NEG: the spliced shape is EXACT -- text that is not the old text plus the new text once is NOT accepted (a lost word, an extra word, the new text twice, an unrelated text)', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  for (const text of ['firstNEW', 'firstNEW second extra', 'firstNEW secondNEW', 'NEW NEW', 'other text', 'firstNEWsecond X']) {
    const l1 = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], text));
    assert.equal(l1.ok, false, text); assert.equal(l1.evidence.textShape, null, text); assert.equal(l1.evidence.reason, 'table-cell-tracked-text-not-matched', text);
  }
});

test('the whole-task check accepts the same NAMED shapes and nothing looser: spliced ok, the old text alone / the new text twice / an unrelated cell not', () => {
  const op = opOf(STEP); const fin = text => ({ primary: primaryFor(grid(text), tcOf(true, [PRIOR, ...NEWREV])) });
  assert.equal(table.wholeTaskChecks(op, fin('firstNEW second'))[0].ok, true);
  assert.equal(table.wholeTaskChecks(op, fin('NEW'))[0].ok, true);
  assert.equal(table.wholeTaskChecks(op, fin(OLD))[0].ok, false, 'the untouched old text is not the new text');
  assert.equal(table.wholeTaskChecks(op, fin('firstNEW secondNEW'))[0].ok, false);
});

test('the failing tracked L1 names WHICH proof failed in `reason` (first failing) + `detail`, the four proofs carried separately; a passing L1 carries neither', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const text = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], 'other text'));
  assert.equal(text.evidence.reason, 'table-cell-tracked-text-not-matched'); assert.equal(text.evidence.textMatched, false); assert.equal(text.evidence.bound, true);
  assert.match(text.evidence.detail, /^shape=true;textShape=null;cellText=other text;oldText=first second;newText=NEW;paragraphs=2\/2;revisionsBound=true;newRevisions=3;unbound=0;lost=0;types=/);
  const para = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], 'firstNEW second', 3));
  assert.equal(para.evidence.reason, 'table-cell-tracked-paragraph-count'); assert.equal(para.evidence.paragraphsOk, false); assert.match(para.evidence.detail, /paragraphs=3\/2/);
  const none = table.verifyPrimitive(op, b, after([PRIOR], 'firstNEW second'));
  assert.equal(none.evidence.reason, 'table-cell-tracked-no-new-revision'); assert.equal(none.evidence.textMatched, true); assert.equal(none.evidence.bound, false);
  const lost = table.verifyPrimitive(op, b, after([...NEWREV], 'firstNEW second'));
  assert.equal(lost.evidence.reason, 'table-cell-tracked-prior-revision-lost'); assert.match(lost.evidence.detail, /lost=1/);
  const stray = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('TextAdd', 'Me', 'pt', 9, 'tail')], 'firstNEW second'));
  assert.equal(stray.evidence.reason, 'table-cell-tracked-revisions-unbound'); assert.match(stray.evidence.detail, /unbound=1;/); assert.match(stray.evidence.detail, /unboundDetail=\[/);
  const shape = table.verifyPrimitive(op, b, { primary: primaryFor([['firstNEW second', 'B1'], ['A2', 'B2', 'C2']], tcOf(true, [PRIOR, ...NEWREV])) });
  assert.equal(shape.evidence.reason, 'table-cell-tracked-shape-changed');
});

test('the failing tracked L3 carries its own reason + detail (the unchanged-core half and the revision half are named apart); a passing L3 carries neither', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const changedOther = { primary: primaryFor([['firstNEW second', 'B1 CHANGED', 'C1'], ['A2', 'B2', 'C2']], tcOf(true, [PRIOR, ...NEWREV]), t => cell(t, t === 'firstNEW second' ? 2 : 1)) };
  const l3 = table.verifyPreservation(op, b, changedOther);
  assert.equal(l3.ok, false); assert.equal(l3.evidence.reason, 'table-cell-tracked-core-preservation-failed'); assert.match(l3.evidence.detail, /^core=false;changedCells=\["0:0:1"\];/);
  const lost = table.verifyPreservation(op, b, after([...NEWREV], 'firstNEW second'));
  assert.equal(lost.evidence.reason, 'table-cell-tracked-prior-revision-lost'); assert.match(lost.evidence.detail, /core=true;.*bound=false;.*lost=1/);
  const ok = table.verifyPreservation(op, b, after([PRIOR, ...NEWREV], 'firstNEW second'));
  assert.equal(ok.ok, true); assert.equal('reason' in ok.evidence, false); assert.equal('detail' in ok.evidence, false);
});

// ---- the receipt: the DISPATCHED_OUTCOME_UNKNOWN failure keeps only the whitelisted scalars ----
const receiptOf = evidence => mapExecutionResult({
  openFailure: null, ok: false, editOk: false, outcome: 'x', documentOutcome: 'FAILED', mutationCertainty: 'UNCERTAIN', authority: 'DISPATCH_ONLY', noOp: false,
  persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: null, cleanupOutcome: 'SUCCESS', persistence: { ok: true },
  execution: {
    appliedOperations: [{ operationId: 's0', status: 'DISPATCHED_OUTCOME_UNKNOWN', evidence: { ok: false, evidence, operationId: 's0' }, uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', dispatchEvidence: { ok: true } } }],
    primitiveVerification: [{ evidence: { operationId: 's0' }, verdict: 'FAIL' }], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null,
  },
}, { fileId: 'f1', task: { id: 't1', steps: [{}] } }).operations[0];

test('the receipt\'s DISPATCHED_OUTCOME_UNKNOWN failure now carries the tracked diagnosis (failure.verifyEvidence.reason + .detail); the generic uncertainty reason is unchanged', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const l1 = table.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], 'other text'));
  const rec = receiptOf(l1.evidence);
  assert.equal(rec.failure.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
  assert.equal(rec.failure.verifyEvidence.reason, 'table-cell-tracked-text-not-matched');
  assert.match(rec.failure.verifyEvidence.detail, /textShape=null;cellText=other text;/);
  // RED control: the U12.1c evidence shape (no reason / detail) left the receipt failure with no verifyEvidence at all
  assert.equal(receiptOf({ at: '0:0:0', sameShape: true, textShape: null, paragraphs: 2, paragraphsBefore: 2, tracked: true, newRevisions: 3, unboundNewRevisions: 0, lostRevisions: 0, types: ['TextAdd'] }).failure.verifyEvidence, undefined);
});
