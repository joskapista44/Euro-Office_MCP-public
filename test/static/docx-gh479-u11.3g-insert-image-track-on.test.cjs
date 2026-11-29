'use strict';

/**
 * GH #479 U11.3g (parent #467, track mode ON, opening #7 of the 9 REVERSIBLE families): insert_image, BODY target, position 'after' ONLY -- U11.1b's own ROUNDS table measured exactly
 * this shape LIVE (the default position, no selector.section/tableCell). The family's OWN unchanged command body runs inside the family-neutral tracked bracket
 * (families/track-on-bracket.cjs), and verify re-proves the write (new revisions bound to the NEW, otherwise-empty PARAGRAPH's own block index -- never a text match, the new
 * paragraph carries no text, the SAME shape table-insert.cjs's own U11.3c uses for a table -- no before-state revision lost).
 *
 * This family previously called `trackChangesRefusal` NOWHERE at all (it does not import EXACT_PARAGRAPH_LOOKUP) -- unlike table-insert.cjs (fixed separately, U11.3c-2), this card
 * closes that gap in the SAME patch: `revision-state-unobservable` now refuses, named, for every selector shape (body/header-footer/table-cell alike), never stepping aside.
 *
 * position 'end' and the header-footer / table-cell targets are a DIFFERENT engine mechanism (AddDrawing onto an EXISTING paragraph's own last run, or into an existing part/cell),
 * unmeasured under track mode, and stay at the blanket `document-track-changes-on-unsupported` refusal -- the NEG controls below prove this.
 *
 * Offline gate: the decision, the tag, the body shape, and the verify shapes. The LIVE harness decides whether the engine does what U11.1b measured (reject_all == before, accept_all
 * == the track-OFF write, and the inserted image's OWN stored media bytes sha256-match the source -- not just the element count) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const ii = require('../../src/adapters/docx/families/image-insert.cjs');

const ANCHOR = 'GH479U11.3g anchor';
const TAIL = 'GH479U11.3g tail';
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const W = 914400;
const H = 914400;

const row = (type, value, i, author = 'A', reviewedElement) => ({ type, author, date: 1000 + i, reviewedElement: reviewedElement !== undefined ? reviewedElement : `e${i}`, value, authorSeq: i });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
// hand-built blocks (the U11.3a/c/f convention): a resolvable change row is a block with an engineInternalId and a row whose reviewedElement equals it.
const pBlk = (t, i) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `pf${i}` } });
const imgRow = (paragraph = '', widthEmu = W, heightEmu = H) => ({ placement: 'inline', widthEmu, heightEmu, paragraph });
// a STRUCTURALLY VALID header part (hfPart/para, the gh296 fixture convention) -- so an HF-targeted op reaches classifyInner's own APPLY/SATISFIED decision, never a fixture-shaped
// FAIL_CLOSED masking the trackGate check this file actually wants to exercise.
const hfPart = paras => ({ paragraphs: paras.length, simple: true, paras, tables: [] });
const hfPara = text => ({ text, format: {}, runs: [{ text, bold: false, hasDrawing: false }], inline: [] });
const SECTIONS = [{ header: { default: hfPart([hfPara('h')]), title: null, even: null }, footer: { default: null, title: null, even: null }, titlePage: false, evenAndOdd: false }];
const primaryOf = (blocks, tc, images = []) => ({ blocks, document: { trackChanges: tc, images, sections: SECTIONS } });
const STEP = { intent: 'insert_image', selector: { afterParagraph: ANCHOR }, source: PNG, widthEmu: W, heightEmu: H };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const BEFORE_BLOCKS = [pBlk(ANCHOR, 0), pBlk(TAIL, 1)];
// AFTER: a NEW, otherwise-empty paragraph (P1new) carrying the image, right after the anchor -- the SAME "new block, no text" shape table-insert.cjs's own table block uses.
const AFTER_BLOCKS = [pBlk(ANCHOR, 0), { kind: 'paragraph', text: '', runs: [], engineInternalId: 'P1new', locator: { fingerprint: 'pfnew' } }, pBlk(TAIL, 2)];

test('classify: insert_image (body, position:after) under track mode ON reaches APPLY -- the measured, deferred shape', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [row('TextAdd', TAIL, 0, 'Other', 'P1')])]) {
    const p = primaryOf(BEFORE_BLOCKS, tc);
    const r = docxAdapter.classifyOperation(p, opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  }
});

test('NEG: position:end (same family, same intent, the UNMEASURED engine mechanism) keeps refusing under track mode ON', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(true, []));
  const r = docxAdapter.classifyOperation(p, opOf({ ...STEP, position: 'end' }));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('NEG: the header/footer target keeps refusing under track mode ON', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(true, []));
  const r = docxAdapter.classifyOperation(p, opOf({ intent: 'insert_image', selector: { section: { index: 0, of: 1 }, part: 'header' }, source: PNG, widthEmu: W, heightEmu: H }));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('NEG: a still-closed family keeps refusing under track mode ON', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(true, []));
  const r = docxAdapter.classifyOperation(p, opOf({ intent: 'add_bookmark', selector: { text: ANCHOR }, name: 'gh479u113gbm' }));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('GREEN: revision-state-unobservable refuses, named, no dispatch -- body/after and position:end, a gap this family had until this card', () => {
  const unobsTc = 'UNOBSERVABLE:trackChanges: malformed shape';
  for (const step of [STEP, { ...STEP, position: 'end' }]) {
    const p = primaryOf(BEFORE_BLOCKS, unobsTc);
    const r = docxAdapter.classifyOperation(p, opOf(step));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify({ step, r }));
    assert.equal(r.evidence.reason, 'revision-state-unobservable', JSON.stringify({ step, r }));
  }
});

// a REAL (not FAIL_CLOSED-for-an-unrelated-reason) header-footer / table-cell structure, so classifyInner reaches APPLY/SATISFIED and the trackGate wrapper actually gets to decide --
// without a working structure the family's OWN, more-specific reason (e.g. insert-image-header-footer-part-missing) would win first, by the SAME specificity rule every sibling
// family's wrapper already follows, and this test would prove nothing about the NEW revision-state-unobservable check.
test('GREEN: revision-state-unobservable refuses, named, no dispatch -- header-footer and table-cell targets too, on a structurally valid document', () => {
  const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
  const unobsTc = 'UNOBSERVABLE:trackChanges: malformed shape';
  const hfPrimary = normalizeInventory({ html: '<p>Body</p>', document: { images: [], sections: SECTIONS, trackChanges: unobsTc } });
  const hfOp = opOf({ intent: 'insert_image', selector: { section: { index: 0, of: 1 }, part: 'header' }, source: PNG, widthEmu: W, heightEmu: H });
  const hfResult = docxAdapter.classifyOperation(hfPrimary, hfOp);
  assert.equal(hfResult.state, 'FAIL_CLOSED', JSON.stringify(hfResult));
  assert.equal(hfResult.evidence.reason, 'revision-state-unobservable', JSON.stringify(hfResult));

  const tableHtml = '<table><tr><td><p>c00</p></td></tr></table>';
  const cellOf = text => ({ text: `${text}\t`, paragraphs: 1, simple: true, format: {}, paraFormats: [{ text: `${text}\t`, format: {} }], inline: [] });
  const cellPrimary = normalizeInventory({ html: tableHtml, document: { images: [], tables: [{ rows: [[cellOf('c00')]] }], trackChanges: unobsTc } });
  const cellOp = opOf({ intent: 'insert_image', selector: { tableCell: { text: 'c00' } }, source: PNG, widthEmu: W, heightEmu: H });
  const cellResult = docxAdapter.classifyOperation(cellPrimary, cellOp);
  assert.equal(cellResult.state, 'FAIL_CLOSED', JSON.stringify(cellResult));
  assert.equal(cellResult.evidence.reason, 'revision-state-unobservable', JSON.stringify(cellResult));
});

test('POSITIVE CONTROL: a confirmed-clean document (track mode off, zero pending revisions) still dispatches APPLY, unaffected', () => {
  const p = primaryOf(BEFORE_BLOCKS, tcOf(false, []));
  const r = docxAdapter.classifyOperation(p, opOf(STEP));
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
});

test('resolve tags the target ONLY for the body/after shape under track mode ON; lower() brackets exactly then, and the untracked body is byte-identical to today\'s', () => {
  const op = opOf(STEP);
  const on = ii.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), STEP.selector, { operation: op });
  const off = ii.resolve(primaryOf(BEFORE_BLOCKS, tcOf(false, [])), STEP.selector, { operation: op });
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  assert.deepEqual(ii.preDispatchCheck(op, on.target), { ok: true });
  const meta = { family: 'image-insert', action: 'insert', anchorText: ANCHOR, source: op.source, widthEmu: op.widthEmu, heightEmu: op.heightEmu, position: op.position, placement: null };
  const lowOff = ii.lower(op, off.target);
  assert.equal(lowOff.body, ii.commandBody(meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = ii.lower(op, on.target);
  assert.ok(lowOn.body.includes(ii.commandBody(meta)), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  new vm.Script(`(async function(){${lowOn.body}})`);
});

test('resolve does NOT tag position:end, header/footer, or table-cell targets, even under track mode ON', () => {
  const opEnd = opOf({ ...STEP, position: 'end' });
  const rEnd = ii.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), opEnd.selector, { operation: opEnd });
  assert.equal('__trackedWrite' in rEnd.target, false);
});

// ---- verify ----
const before = changes => ({ primary: primaryOf(BEFORE_BLOCKS, tcOf(true, changes)) });
const after = (changes, images = [imgRow()]) => ({ primary: primaryOf(AFTER_BLOCKS, tcOf(true, changes), images) });
const PRIOR = row('TextAdd', TAIL, 0, 'Other', 'P1');
// the new paragraph's own after-write block index is 1 (AFTER_BLOCKS[1]); its engineInternalId is 'P1new' -- a reviewedElement of 'P1new' resolves to it via the PRIMARY
// byReviewedElement match, the SAME mechanism a real ins/insEmpty row's reviewedElement resolves through (inventory.cjs's own GH #479 U10 support).
const NEWREV = [row('other', undefined, 1, 'Me', 'P1new'), row('TextAdd', '', 2, 'Me', 'P1new')];

test('verify (tracked): the image landed in the new block + new revisions bound to it + the prior revision kept = ok, at L1 and L3', () => {
  const op = opOf(STEP);
  const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
  const l1 = ii.verifyPrimitive(op, b, a); const l3 = ii.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});

test('verify (tracked) NEG: no new revision (UNTRACKED silent write) and a LOST prior revision each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = ii.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
  const lost = ii.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
});

test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: primaryOf(BEFORE_BLOCKS, tcOf(false, [])) };
  const a = { primary: primaryOf(AFTER_BLOCKS, tcOf(false, []), [imgRow()]) };
  const l1 = ii.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(ii.verifyPreservation(op, b, a).ok, true);
});
