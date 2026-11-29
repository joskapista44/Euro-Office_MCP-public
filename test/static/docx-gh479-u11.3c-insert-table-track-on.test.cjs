'use strict';

/**
 * GH #479 U11.3c (parent #467, track mode ON, opening #2 of the 9 REVERSIBLE families): insert_table no longer refuses `document-track-changes-on-unsupported`; the family's OWN
 * unchanged command body runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (new revisions bound to the NEW TABLE's own
 * block index -- never a text match, a table has no single "text" of its own -- no before-state revision lost). Offline gate: the decision, the tag, the body shape (fake Builder: the
 * order of the engine calls), and the verify shapes. The LIVE decides whether the engine does what U11.1b measured (reject_all == before, accept_all == the track-OFF write) -- nothing
 * here claims it. Mirrors test/static/docx-gh479-u11.3a-insert-paragraphs-track-on.test.cjs (the sibling family already opened).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const ti = require('../../src/adapters/docx/families/table-insert.cjs');
const bracket = require('../../src/adapters/docx/families/track-on-bracket.cjs');

const ANCHOR = 'GH479U11.3c anchor';
const row = (type, value, i, author = 'A', reviewedElement) => ({ type, author, date: 1000 + i, reviewedElement: reviewedElement !== undefined ? reviewedElement : `e${i}`, value, authorSeq: i });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
// hand-built blocks (the u11.3a convention): a resolvable change row is a block with an engineInternalId and a row whose reviewedElement equals it -- the PRIMARY byReviewedElement
// match (inventory.cjs locateChangeBlockByReviewedElement), the SAME mechanism that resolves a real tblPrChange/insEmpty/ins row to the table's own top-level block index.
const pBlk = (t, i) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `pf${i}` } });
const tblBlk = (i, rows) => ({ kind: 'table', rows: rows.map(r => r.map(c => ({ text: c, span: 1, rowspan: 1 }))), engineInternalId: `T${i}`, locator: { fingerprint: `tf${i}` } });
const primaryOf = (blocks, tc) => ({ blocks, document: { trackChanges: tc, sections: [{ header: {}, footer: {} }] } });
const STEP = { intent: 'insert_table', selector: { afterParagraph: ANCHOR }, rows: 1, cols: 1, cells: [['x']] };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operation ? p.operation : p.operations[0]; };
const BEFORE_BLOCKS = [pBlk(ANCHOR, 0), pBlk('GH479U11.3c tail', 1)];
const AFTER_BLOCKS = [pBlk(ANCHOR, 0), tblBlk(1, [['x']]), pBlk('GH479U11.3c tail', 1)];

test('classify: insert_table under track mode ON reaches APPLY at the adapter gate (table-insert.cjs\'s own classify() never calls trackChangesRefusal, so the adapter gate alone decides)', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [row('TextAdd', 'GH479U11.3c tail', 0, 'Other', 'P1')])]) {
    const p = { blocks: BEFORE_BLOCKS, document: { trackChanges: tc, sections: [{ header: {}, footer: {} }] } };
    const op = opOf(STEP);
    const r = docxAdapter.classifyOperation(p, op);
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  }
});
test('NEG: a still-closed family keeps refusing under track mode ON', () => {
  const p = { blocks: BEFORE_BLOCKS, document: { trackChanges: tcOf(true, []), sections: [{ header: {}, footer: {} }] } };
  const bookmark = opOf({ intent: 'add_bookmark', selector: { text: ANCHOR }, name: 'gh479u113cbm' });
  const r = docxAdapter.classifyOperation(p, bookmark);
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});
// GH #479 U11.3c-2 (fixed the boundary this comment used to describe as NOT asserted here): table-insert.cjs's own classify() now carries the same trackChangesRefusal
// wrapper insert_paragraphs already had, so an UNOBSERVABLE revision state (e.g. a non-boolean trackModeOn) is now a named FAIL_CLOSED (revision-state-unobservable), not a
// dispatch -- see test/static/docx-gh479-u11.3c-2-unobservable-revision-state.test.cjs for the RED/GREEN proof.
test('resolve tags the target ONLY under track mode ON; lower() brackets exactly then, and the untracked body is byte-identical to today\'s', () => {
  const on = ti.resolve({ blocks: BEFORE_BLOCKS, document: { trackChanges: tcOf(true, []) } }, STEP.selector);
  const off = ti.resolve({ blocks: BEFORE_BLOCKS, document: { trackChanges: tcOf(false, []) } }, STEP.selector);
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  const op = opOf(STEP);
  assert.deepEqual(ti.preDispatchCheck(op, on.target), { ok: true });
  const meta = { family: 'table-insert', action: 'insert', anchorText: ANCHOR, rows: op.rows, cols: op.cols, cells: op.cells };
  const lowOff = ti.lower(op, off.target);
  assert.equal(lowOff.body, ti.commandBody(meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = ti.lower(op, on.target);
  assert.ok(lowOn.body.includes(ti.commandBody(meta)), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('doc.AddElement') && lowOn.body.indexOf('doc.AddElement') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
});

// ---- a fake Builder: the ORDER of the engine calls ----
function run(body, over = {}) {
  const log = []; let track = over.startTrack === true;
  const mkCell = () => ({ GetContent: () => ({ GetElement: () => ({ AddElement: () => log.push('p.AddElement(run)') }) }) });
  const mkRow = () => ({ GetCell: () => mkCell() });
  const mkTable = () => ({ GetRow: () => mkRow() });
  const els = [{ GetClassType: () => 'paragraph', GetText: () => ANCHOR + '\n' }, { GetClassType: () => 'paragraph', GetText: () => 'tail' }];
  const doc = { GetElementsCount: () => els.length, GetElement: i => els[i], AddElement: (i, t) => { log.push(`AddElement(${i},track=${track})`); els.splice(i, 0, { GetClassType: () => 'table', GetText: () => '' }); },
    GetStyle: () => null, IsTrackRevisions: () => track, SetTrackRevisions: v => { if (over.restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const api = { GetDocument: () => doc, CreateTable: () => { log.push('CreateTable'); return mkTable(); }, CreateRun: () => ({ AddText: t => log.push(`run.AddText(${t})`) }) };
  const fn = vm.runInNewContext('(function(Api, window){' + body + '})', {});
  const out = fn(api, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
test('tracked body: track ON before CreateTable/AddElement, the table built and inserted INSIDE the bracket, flag restored, receipt {ok:true}', () => {
  const op = opOf(STEP); const t = ti.resolve({ blocks: BEFORE_BLOCKS, document: { trackChanges: tcOf(true, []) } }, STEP.selector).target;
  const r = run(ti.lower(op, t).body);
  assert.deepEqual(r.out, { ok: true });
  assert.ok(r.log.indexOf('track=true') < r.log.indexOf('CreateTable'), 'track is ON before the table is even created');
  assert.ok(r.log.indexOf('CreateTable') < r.log.indexOf('AddElement(1,track=true)'), 'the table is built before it is inserted');
  assert.equal(r.log[0], 'track=true'); assert.equal(r.log[r.log.length - 1], 'track=false'); assert.equal(r.track, false);
});
test('tracked body: a restore that did not take is a NAMED failure, never a silent leave-behind; a prior track-ON flag is restored to ON', () => {
  const op = opOf(STEP); const t = ti.resolve({ blocks: BEFORE_BLOCKS, document: { trackChanges: tcOf(true, []) } }, STEP.selector).target;
  const bad = run(ti.lower(op, t).body, { startTrack: true, restoreFails: false });
  assert.deepEqual(bad.out, { ok: true }); assert.equal(bad.track, true, 'the document was ON before: restored ON');
  const r = run(ti.lower(op, t).body, { restoreFails: true });
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'track-restore-failed'); assert.equal(r.out.stage, 'TRACK_RESTORE');
});
test('bracket: an inner throw is a NAMED WRITE failure and the restore still runs (shared with insert_paragraphs -- not re-tested per family beyond this one smoke)', () => {
  const b = bracket.trackedBracketBody('throw new Error("boom");', { receiptOnUndefined: true, writeFailureReason: 'x-threw' });
  const r = run(b);
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'x-threw'); assert.equal(r.out.stage, 'WRITE'); assert.equal(r.log[r.log.length - 1], 'track=false');
});

// ---- verify ----
const before = changes => ({ primary: primaryOf(BEFORE_BLOCKS, tcOf(true, changes)) });
const after = changes => ({ primary: primaryOf(AFTER_BLOCKS, tcOf(true, changes)) });
const PRIOR = row('TextAdd', 'GH479U11.3c tail', 0, 'Other', 'P1');
// the table's own after-write block index is 1 (AFTER_BLOCKS[1]); its engineInternalId is 'T1' -- a reviewedElement of 'T1' resolves to it via the PRIMARY byReviewedElement match,
// the same mechanism a real tblPrChange/insEmpty/ins row's reviewedElement resolves through (inventory.cjs's own GH #479 U10 table-id/table-cell-id support), never a text match.
const NEWREV = [row('other', undefined, 1, 'Me', 'T1'), row('TextAdd', '', 2, 'Me', 'T1'), row('TextAdd', 'x', 3, 'Me', 'T1')];
test('verify (tracked): the table landed + new revisions bound to the table\'s own block + the prior revision kept = ok, at L1 and L3', () => {
  const op = opOf(STEP);
  const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
  const l1 = ti.verifyPrimitive(op, b, a); const l3 = ti.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 3);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});
test('verify (tracked) NEG: no new revision (UNTRACKED silent write), a LOST prior revision, and an unbound new revision each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = ti.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
  const lost = ti.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
  const stray = ti.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, row('TextAdd', 'GH479U11.3c tail', 9, 'Me', 'P1-stray')]));
  assert.equal(stray.ok, false); assert.ok(stray.evidence.unboundNewRevisions >= 1, JSON.stringify(stray.evidence));
});
test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: primaryOf(BEFORE_BLOCKS, tcOf(false, [])) }; const a = { primary: primaryOf(AFTER_BLOCKS, tcOf(false, [])) };
  const l1 = ti.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true); assert.equal('tracked' in l1.evidence, false);
  assert.equal(ti.verifyPreservation(op, b, a).ok, true);
});
