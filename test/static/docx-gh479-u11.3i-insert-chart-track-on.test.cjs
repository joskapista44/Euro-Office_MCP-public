'use strict';

/**
 * GH #479 U11.3i (parent #467, track mode ON, the last of the REVERSIBLE families): insert_chart -- the ONE shape this family supports (an inline native chart in a NEW paragraph after a body anchor,
 * `{ afterParagraph }`; no placement, no header/footer/cell target). U11.1b measured it TRACKED and REVERSIBLE (counter level, insEmpty 3). The family's OWN unchanged command body (public Builder API
 * only) runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (new revisions bound to the NEW, otherwise-empty PARAGRAPH's own block index --
 * never a text match, a chart has no paragraph text -- and no before-state revision lost).
 *
 * This family previously called `trackChangesRefusal` NOWHERE at all (the SAME gap shape-insert.cjs had before U11.3h): `revision-state-unobservable` now refuses, named, never stepped aside.
 *
 * Offline gate: the decision, the tag, the body shape, and the verify shapes. The LIVE harness decides whether the engine does what U11.1b measured -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const ci = require('../../src/adapters/docx/families/chart-insert.cjs');

const ANCHOR = 'GH479U11.3i anchor';
const TAIL = 'GH479U11.3i tail';
const MM = 36000;
const CHART = { type: 'bar', widthMm: 100, heightMm: 60, categories: ['Q1', 'Q2'], series: [{ name: 'S1', values: [1, 2] }], title: 'GH479U11.3i chart', legend: 'bottom' };

const row = (type, value, i, author = 'A', reviewedElement) => ({ type, author, date: 1000 + i, reviewedElement: reviewedElement !== undefined ? reviewedElement : `e${i}`, value, authorSeq: i });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
const pBlk = (t, i) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `pf${i}` } });
const chartRow = (previous = ANCHOR) => ({ type: 'bar', widthEmu: 100 * MM, heightEmu: 60 * MM, paragraph: '', previous, categories: ['Q1', 'Q2'], series: [{ name: 'S1', values: [1, 2] }] });
const primaryOf = (blocks, tc, charts = []) => ({ blocks, document: { trackChanges: tc, images: [], shapes: [], charts } });
const STEP = { intent: 'insert_chart', selector: { afterParagraph: ANCHOR }, chart: { ...CHART } };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const BEFORE_BLOCKS = [pBlk(ANCHOR, 0), pBlk(TAIL, 1)];
const AFTER_BLOCKS = [pBlk(ANCHOR, 0), { kind: 'paragraph', text: '', runs: [], engineInternalId: 'P1new', locator: { fingerprint: 'pfnew' } }, pBlk(TAIL, 2)];

test('classify: insert_chart under track mode ON reaches APPLY -- the measured, deferred shape', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [row('TextAdd', TAIL, 0, 'Other', 'P1')])]) {
    const r = docxAdapter.classifyOperation(primaryOf(BEFORE_BLOCKS, tc), opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  }
});

test('NEG: a still-closed family keeps refusing under track mode ON (the step-aside is for insert_chart only)', () => {
  const r = docxAdapter.classifyOperation(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), opOf({ intent: 'add_bookmark', selector: { text: ANCHOR }, name: 'gh479u113ibm' }));
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
});

test('NEG: an untracked-only shape the planner rejects is still rejected -- a chart with a placement / a header selector never reaches the tracked path', () => {
  assert.equal(planOperations({ steps: [{ ...STEP, selector: { afterParagraph: ANCHOR, position: 'end' } }] }).ok, false);
  assert.equal(planOperations({ steps: [{ ...STEP, chart: { ...CHART, placement: { wrap: 'square' } } }] }).ok, false);
});

test('GREEN: revision-state-unobservable refuses, named, no dispatch -- a gap this family had until this card', () => {
  const r = docxAdapter.classifyOperation(primaryOf(BEFORE_BLOCKS, 'UNOBSERVABLE:trackChanges: malformed shape'), opOf(STEP));
  assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify(r));
  assert.equal(r.evidence.reason, 'revision-state-unobservable', JSON.stringify(r));
});

test('POSITIVE CONTROL: a confirmed-clean document (track mode off, zero pending revisions) still dispatches APPLY, unaffected', () => {
  const r = docxAdapter.classifyOperation(primaryOf(BEFORE_BLOCKS, tcOf(false, [])), opOf(STEP));
  assert.equal(r.state, 'APPLY', JSON.stringify(r));
});

test('resolve tags the target ONLY under track mode ON; lower() brackets exactly then, and the untracked body is byte-identical to today\'s', () => {
  const op = opOf(STEP);
  const on = ci.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), STEP.selector, { operation: op });
  const off = ci.resolve(primaryOf(BEFORE_BLOCKS, tcOf(false, [])), STEP.selector, { operation: op });
  const legacy = ci.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), STEP.selector);
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false); assert.equal('__trackedWrite' in legacy.target, false, 'no ctx.operation -> never tagged');
  assert.deepEqual(ci.preDispatchCheck(op, on.target), { ok: true });
  const meta = {
    family: 'chart-insert', action: 'insert', anchorText: ANCHOR, chartType: op.chartType, widthEmu: op.widthEmu, heightEmu: op.heightEmu, styleIndex: ci.STYLE_INDEX,
    seriesValues: op.series.map(s => [...s.values]), seriesNames: op.series.map(s => s.name), categories: [...op.categories], title: op.title === undefined ? null : op.title, titleFontSize: 13, legend: op.legend === undefined ? null : op.legend,
  };
  const lowOff = ci.lower(op, off.target);
  assert.equal(lowOff.body, ci.commandBody(meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = ci.lower(op, on.target);
  assert.ok(lowOn.body.includes(ci.commandBody(meta)), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  new vm.Script(`(async function(){${lowOn.body}})`);
});

const before = changes => ({ primary: primaryOf(BEFORE_BLOCKS, tcOf(true, changes)) });
const after = (changes, charts = [chartRow()]) => ({ primary: primaryOf(AFTER_BLOCKS, tcOf(true, changes), charts) });
const PRIOR = row('TextAdd', TAIL, 0, 'Other', 'P1');
const NEWREV = [row('other', undefined, 1, 'Me', 'P1new'), row('TextAdd', '', 2, 'Me', 'P1new')];

test('verify (tracked): the chart landed in the new block + new revisions bound to it + the prior revision kept = ok, at L1 and L3', () => {
  const op = opOf(STEP);
  const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
  const l1 = ci.verifyPrimitive(op, b, a); const l3 = ci.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});

test('verify (tracked) NEG: no new revision (UNTRACKED silent write), a LOST prior revision, and a missing chart each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = ci.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
  const lost = ci.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
  assert.equal(ci.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], [])).ok, false, 'revisions without the chart is not a landed insert');
});

test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: primaryOf(BEFORE_BLOCKS, tcOf(false, [])) };
  const a = { primary: primaryOf(AFTER_BLOCKS, tcOf(false, []), [chartRow()]) };
  const l1 = ci.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(ci.verifyPreservation(op, b, a).ok, true);
});

test('adapter.cjs\'s own TRACK_MODE_DEFERRED_TO_FAMILY_INSERT_INTENTS names insert_chart (the list the gate steps aside by)', () => {
  const src = require('node:fs').readFileSync(require('node:path').join(__dirname, '../../src/adapters/docx/adapter.cjs'), 'utf8');
  assert.match(src, /TRACK_MODE_DEFERRED_TO_FAMILY_INSERT_INTENTS = Object\.freeze\(\['insert_paragraphs', 'insert_table', 'insert_image', 'insert_shape', 'insert_chart'\]\)/);
});

// ---- the LIVE FAIL diagnostic: the two halves of the tracked L1 are carried SEPARATELY and reach the receipt on the DISPATCHED_OUTCOME_UNKNOWN branch ----
const { mapExecutionResult } = require('../../src/server/write-tools.cjs');
const UNBOUND = [row('other', undefined, 1, 'Me', 'P-elsewhere'), row('TextAdd', '', 2, 'Me', 'P1new')];
// a block that the revision rows' reviewedElement resolves to, but at a DIFFERENT block index than the chart paragraph (anchor+1 === 1): the anchor itself (P0)
const ELSEWHERE = [row('other', undefined, 1, 'Me', 'P0'), row('TextAdd', '', 2, 'Me', 'P1new')];
const receiptOf = evidence => mapExecutionResult({
  openFailure: null, ok: false, editOk: false, outcome: 'x', documentOutcome: 'FAILED', mutationCertainty: 'UNCERTAIN', authority: 'DISPATCH_ONLY', noOp: false,
  persistenceOutcome: 'SUCCESS', persistenceState: 'EDITOR_CLEAN', saveEvidence: null, cleanupOutcome: 'SUCCESS', persistence: { ok: true },
  execution: {
    appliedOperations: [{ operationId: 's0', status: 'DISPATCHED_OUTCOME_UNKNOWN', evidence: { ok: false, evidence, operationId: 's0' }, uncertainty: { reason: 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', dispatchEvidence: { ok: true } } }],
    primitiveVerification: [{ evidence: { operationId: 's0' }, verdict: 'FAIL' }], preservationVerification: [], wholeTaskVerification: null, operationAccounting: null,
  },
}, { fileId: 'f1', task: { id: 't1', steps: [{}] } }).operations[0];

test('verify (tracked) diagnostic: H2 (the chart read-back is missing) is named SEPARATELY from H1 (revisions unbound) -- chartMatched and bound are distinct fields', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const h2 = ci.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], []));            // revisions bound, chart row absent
  assert.equal(h2.ok, false); assert.equal(h2.evidence.chartMatched, false); assert.equal(h2.evidence.bound, true); assert.equal(h2.evidence.reason, 'insert-chart-tracked-chart-not-matched');
  const h1 = ci.verifyPrimitive(op, b, after([PRIOR, ...ELSEWHERE]));              // chart present, revisions bound to the WRONG block
  assert.equal(h1.ok, false); assert.equal(h1.evidence.chartMatched, true); assert.equal(h1.evidence.bound, false); assert.equal(h1.evidence.reason, 'insert-chart-tracked-revisions-unbound');
  assert.ok(h1.evidence.unboundNewRevisions >= 1);
  const lost = ci.verifyPrimitive(op, b, after([...NEWREV]));
  assert.equal(lost.evidence.reason, 'insert-chart-tracked-prior-revision-lost');
  const none = ci.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.evidence.reason, 'insert-chart-tracked-no-new-revision');
  const ok = ci.verifyPrimitive(op, b, after([PRIOR, ...NEWREV]));
  assert.equal(ok.ok, true); assert.equal(ok.evidence.chartMatched, true); assert.equal(ok.evidence.bound, true); assert.equal('reason' in ok.evidence, false, 'a passing verify carries no failure reason');
});

test('the receipt\'s DISPATCHED_OUTCOME_UNKNOWN failure carries the diagnosis (failure.verifyEvidence.reason + .detail), which it did NOT before -- the LIVE op had only stage/reason', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const v1 = ci.verifyPrimitive(op, b, after([PRIOR, ...ELSEWHERE]));
  const rec = receiptOf(v1.evidence);
  assert.equal(rec.failure.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE', 'the generic uncertainty reason is unchanged');
  assert.equal(rec.failure.verifyEvidence.reason, 'insert-chart-tracked-revisions-unbound');
  assert.match(rec.failure.verifyEvidence.detail, /chartMatched=true;bound=false;newRevisions=2;unbound=1;lost=0;/);
  assert.match(rec.failure.verifyEvidence.detail, /chartRows=1;blockIndex=1/);
  assert.match(rec.failure.verifyEvidence.detail, /unboundDetail=\[/);
  const rec2 = receiptOf(ci.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], [])).evidence);
  assert.equal(rec2.failure.verifyEvidence.reason, 'insert-chart-tracked-chart-not-matched');
  assert.match(rec2.failure.verifyEvidence.detail, /chartMatched=false;bound=true;newRevisions=2;unbound=0;lost=0;/);
  assert.match(rec2.failure.verifyEvidence.detail, /chartRows=0/);
  // RED control: the OLD evidence shape (before this card) carried none of the whitelisted fields, so the receipt failure had no verifyEvidence at all
  assert.equal(receiptOf({ anchor: ANCHOR, anchorIndexAfter: 0, chartType: 'bar', tracked: true, newRevisions: 2, unboundNewRevisions: 1, lostRevisions: 0, types: ['x'] }).failure.verifyEvidence, undefined);
});

// ---- the LIVE diagnostic's own numbers (prod /7): 5 new revisions = ParaAdd|insertion|ParaAdd|ParaAdd|insertion, 2 bound to the chart paragraph, 3 UNLOCATED (2 ParaAdd position-unprovable, 1 insertion value-match) ----
const withTopLevelIds = (blocks, changes, charts = [chartRow()]) => ({
  primary: { blocks, document: { trackChanges: tcOf(true, changes), images: [], shapes: [], charts, topLevelIds: blocks.map((b, i) => ({ id: b.engineInternalId, classType: 'paragraph', index: i })) } },
});
// bound: the host paragraph's own ParaAdd + an insertion whose reviewedElement is the host (P1new); unlocated: two ParaAdd whose element is not top-level + the title text insertion (absent from every run)
const OWN_BOUND = [row('ParaAdd', undefined, 10, 'Me', 'P1new'), row('TextAdd', '', 11, 'Me', 'P1new')];
const UNLOCATED = [row('ParaAdd', undefined, 12, 'Me', 'chart-internal-1'), row('ParaAdd', undefined, 13, 'Me', 'chart-internal-2'), row('TextAdd', CHART.title, 14, 'Me', 'chart-internal-3')];
const bAfter = changes => withTopLevelIds(AFTER_BLOCKS, changes);
const bBefore = changes => ({ primary: primaryOf(BEFORE_BLOCKS, tcOf(true, changes)) });

test('the LIVE numbers: 5 new / 3 unlocated (2 ParaAdd position-unprovable + 1 insertion value-match) -- the generic proof refuses, the EXACT titled-chart shape (2 x ParaAdd + 1 x insertion) passes at L1 and L3', () => {
  const op = opOf(STEP);
  const b = bBefore([PRIOR]); const a = bAfter([PRIOR, ...OWN_BOUND, ...UNLOCATED]);
  const l1 = ci.verifyPrimitive(op, b, a); const l3 = ci.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1.evidence)); assert.equal(l1.evidence.newRevisions, 5); assert.equal(l1.evidence.unboundNewRevisions, 3);
  assert.equal(l1.evidence.acceptedUnlocatedRevisions, 3); assert.match(l1.evidence.acceptedUnlocatedBasis, /^measured-shape:base\+title:/); assert.doesNotMatch(l1.evidence.acceptedUnlocatedBasis, /title-content/, 'the base ParaAdd is NOT named a title content: it is not measured what it is'); assert.equal(l1.evidence.lostRevisions, 0);
  assert.equal(l3.ok, true, JSON.stringify(l3.evidence)); assert.equal(l3.evidence.priorRevisionsKept, true);
  // RED control: the generic proof alone (what shipped) refuses the SAME after-state, with the SAME numbers the LIVE run reported
  const generic = require('../../src/adapters/docx/families/track-on-bracket.cjs').newRevisionsBoundToTargets(b, a, [], { allowBlocks: [1], level: 'X' });
  assert.equal(generic.ok, false); assert.equal(generic.evidence.newRevisions, 5); assert.equal(generic.evidence.unboundNewRevisions, 3);
  assert.deepEqual(generic.evidence.unboundDetail.map(d => d.unresolvedReason).sort(), ['ambiguous-or-absent-value-match', 'reviewed-element-position-unprovable', 'reviewed-element-position-unprovable']);
});

// the title-LESS measured shape (prod /7, the titleless round): 3 new = 2 bound + 1 unlocated ParaAdd
const BASE_UNLOCATED = [row('ParaAdd', undefined, 12, 'Me', 'chart-internal-1')];
const titlelessOp = () => opOf({ ...STEP, chart: { ...CHART, title: undefined } });

test('the TITLE-LESS measured numbers (3 new = 2 bound + 1 unlocated ParaAdd): the strict proof refuses, the EXACT base shape passes at L1 and L3 -- and the basis does not name the ParaAdd', () => {
  const op = titlelessOp(); const b = bBefore([PRIOR]); const a = bAfter([PRIOR, ...OWN_BOUND, ...BASE_UNLOCATED]);
  assert.deepEqual(ci.expectedUnlocatedShape(op), ['ParaAdd|reviewed-element-position-unprovable']);
  const generic = require('../../src/adapters/docx/families/track-on-bracket.cjs').newRevisionsBoundToTargets(b, a, [], { allowBlocks: [1], level: 'X' });
  assert.equal(generic.ok, false); assert.equal(generic.evidence.newRevisions, 3); assert.equal(generic.evidence.unboundNewRevisions, 1);
  const l1 = ci.verifyPrimitive(op, b, a); const l3 = ci.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1.evidence)); assert.equal(l1.evidence.newRevisions, 3); assert.equal(l1.evidence.acceptedUnlocatedRevisions, 1);
  assert.match(l1.evidence.acceptedUnlocatedBasis, /^measured-shape:base:ParaAdd\|reviewed-element-position-unprovable$/);
  assert.equal(l3.ok, true, JSON.stringify(l3.evidence));
});

test('the pair of measured shapes: the titled expectation is the base PLUS exactly one ParaAdd and one insertion', () => {
  assert.deepEqual(ci.expectedUnlocatedShape(opOf(STEP)), ['insertion|ambiguous-or-absent-value-match', 'ParaAdd|reviewed-element-position-unprovable', 'ParaAdd|reviewed-element-position-unprovable'].sort());
  assert.equal(ci.expectedUnlocatedShape(opOf(STEP)).length, ci.expectedUnlocatedShape(titlelessOp()).length + 2);
});

test('NEG, each refusal named, EXACT by type -- never a blind unbound-tolerance: wrong count either way, wrong type, wrong reason, a title-shape on a title-less op and vice versa, a deletion, a located-elsewhere revision, a lost prior, no bound revision', () => {
  const op = opOf(STEP); const tl = titlelessOp();
  const b = bBefore([PRIOR]);
  const verdict = (o, changes) => ci.verifyPrimitive(o, b, bAfter(changes));
  const extra = row('ParaAdd', undefined, 15, 'Me', 'chart-internal-4');
  assert.equal(verdict(op, [PRIOR, ...OWN_BOUND, ...UNLOCATED, extra]).ok, false, 'titled: one unlocated ParaAdd too many');
  assert.equal(verdict(op, [PRIOR, ...OWN_BOUND, ...UNLOCATED.slice(0, 2)]).ok, false, 'titled: the title insertion missing (fewer than the measured shape)');
  assert.equal(verdict(op, [PRIOR, ...OWN_BOUND, ...BASE_UNLOCATED]).ok, false, 'titled op with only the BASE shape: the title extra is missing');
  assert.equal(verdict(tl, [PRIOR, ...OWN_BOUND, ...UNLOCATED]).ok, false, 'a TITLE-LESS op with the TITLED shape: unexplained extras stay refused');
  assert.equal(verdict(tl, [PRIOR, ...OWN_BOUND, ...BASE_UNLOCATED, extra]).ok, false, 'title-less: two ParaAdd, the measured shape has one');
  assert.equal(verdict(tl, [PRIOR, ...OWN_BOUND, row('TextAdd', 'x', 12, 'Me', 'chart-internal-1')]).ok, false, 'title-less: an unlocated insertion instead of the ParaAdd (wrong type)');
  assert.equal(verdict(op, [PRIOR, ...OWN_BOUND, UNLOCATED[0], UNLOCATED[1], row('TextAdd', CHART.title, 14, 'Me', 'P0')]).ok, false, 'a title insertion LOCATED in another body block is a wrong-block write');
  assert.equal(verdict(tl, [PRIOR, ...OWN_BOUND, row('TextRem', 'x', 12, 'Me', 'chart-internal-1')]).ok, false, 'a DELETION is not a measured kind');
  assert.equal(verdict(tl, [PRIOR, ...OWN_BOUND, row('ParaPr', undefined, 12, 'Me', 'chart-internal-1')]).ok, false, 'a format change is not a measured kind');
  assert.equal(verdict(tl, [PRIOR, ...OWN_BOUND, row('ParaAdd', undefined, 12, 'Me', 'P0')]).ok, false, 'a ParaAdd LOCATED in another body block is a wrong-block write, not an unprovable one');
  assert.equal(verdict(tl, [...OWN_BOUND, ...BASE_UNLOCATED]).ok, false, 'a LOST prior revision');
  assert.equal(verdict(tl, [PRIOR, ...BASE_UNLOCATED]).ok, false, 'no revision bound to the chart paragraph at all');
  assert.equal(ci.chartRevisionsBound(tl, b, bAfter([PRIOR, ...OWN_BOUND, ...BASE_UNLOCATED]), 2).ok, false, 'a wrong allowBlocks index (the chart paragraph is NOT at the claimed index) breaks the bound half');
});

test('the acceptance changes nothing for a write that is already fully bound: the strict result passes through untouched (no acceptedUnlocated fields)', () => {
  const op = opOf(STEP); const b = bBefore([PRIOR]);
  const v = ci.verifyPrimitive(op, b, bAfter([PRIOR, ...OWN_BOUND]));
  assert.equal(v.ok, true); assert.equal('acceptedUnlocatedRevisions' in v.evidence, false);
});
