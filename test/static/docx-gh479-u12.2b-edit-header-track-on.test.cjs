'use strict';

/**
 * GH #479 U12.2b (parent #467, issue #493, track mode ON): edit_header no longer refuses `document-track-changes-on-unsupported` for the OPENED shape -- the whole-part single-text write (`text`) on an existing, shown part, no
 * lines / paragraph mode / pageNumber / format. The family's tracked body (U12.2a measured REVERSIBLE: every paragraph's own range Delete = a TRACKED deletion, ApiRange.AddText(new, 'after') on the first paragraph's deleted
 * range -- NOT the table-cell insertion, the winning technique differs per family) runs inside the family-neutral tracked bracket; verify re-proves the write (the part reads the new text in a NAMED shape, new revisions bound to
 * the target header part, no before-state revision lost, body / other parts / flags unchanged), and a failure carries `reason` + `detail`. Every shape it does not open keeps the SAME named refusal. edit_footer is untouched.
 * Offline gate: the decision, the tag, the body (fake Builder: the ORDER of the engine calls), the verify shapes. The LIVE decides whether the engine does what U12.2a measured -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');
const { mapExecutionResult } = require('../../src/server/write-tools.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const DEFAULT_RUN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Calibri', fontSize: 11 };
const para = t => ({ text: t, format: { alignment: 'left' }, runs: [{ text: t, ...DEFAULT_RUN }], inline: [] });
const part = (...texts) => ({ paragraphs: texts.length, paras: texts.map(para), simple: true, tables: [], withTables: false });
const sectionsOf = ({ header = ['old header'], footer = null, titlePage = false } = {}) => [{ header: { default: header ? part(...header) : null, even: null, title: header && titlePage ? part('title header') : null }, footer: { default: footer ? part(...footer) : null, even: null, title: null }, titlePage, evenAndOdd: false }, { header: { default: null, even: null, title: null }, footer: { default: null, even: null, title: null }, titlePage: false, evenAndOdd: false }];
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'pt', classType: 'paragraph' }];
const PARTS = [{ part: 'header', section: 0, variant: 'default', id: 'h1' }, { part: 'footer', section: 0, variant: 'default', id: 'f1' }];
const primaryFor = (tc, sections, bodyText = 'intro') => normalizeInventory({
  html: `<p>${bodyText}</p><p>tail</p>`,
  document: { tables: [], trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [], sections, defaultText: { fontFamily: 'Calibri', fontSize: 11 }, topLevelIds: TOP, tableCellIds: [], drawingContentIds: [], partContentIds: PARTS, sdtContentIds: [] },
  paragraphs: [{ text: bodyText, engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: [], TextRem: [] }, allChanges: changes });
const chg = (type, author, reviewedElement, i, value = 'v') => ({ type, author, date: 1000 + i, reviewedElement, value, authorSeq: i });
const PRIOR = chg('TextAdd', 'Other', 'pi', 0, 'intro');
const NEWREV = [chg('TextRem', 'Me', 'h1', 1, 'old header'), chg('TextAdd', 'Me', 'h1', 2, 'NEW HEADER')];
const STEP = { intent: 'edit_header', section: { index: 0, of: 2 }, text: 'NEW HEADER', inheritedBy: [1] };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const resolveOf = (step, primary) => hf.resolve(primary, undefined, { operation: opOf(step) });

test('classify: edit_header (the whole-part single-text shape) under track mode ON reaches APPLY through the adapter, with and without a prior revision in the body', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) {
    const r = docxAdapter.classifyOperation(primaryFor(tc, sectionsOf()), opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
  }
  assert.equal(docxAdapter.classifyOperation(primaryFor(tcOf(false, []), sectionsOf()), opOf(STEP)).state, 'APPLY', 'track mode OFF is unchanged');
});

test('NEG: every shape that is NOT opened keeps the SAME named refusal (lines, paragraph mode, pageNumber, format, create a missing part, activate a hidden variant), edit_footer lines included; a pending change in the target part refuses', () => {
  const refused = (step, secs = sectionsOf({ footer: ['old footer'] })) => {
    const r = docxAdapter.classifyOperation(primaryFor(tcOf(true, []), secs), opOf(step));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify([step.intent, r.evidence])); return r.evidence;
  };
  assert.equal(refused({ intent: 'edit_header', section: { index: 0, of: 2 }, lines: ['a', 'b'], inheritedBy: [1] }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused({ intent: 'edit_header', section: { index: 0, of: 2 }, text: 'NEW', paragraph: { index: 0, of: 1 }, inheritedBy: [1] }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused({ ...STEP, pageNumber: true }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused({ ...STEP, format: { bold: true } }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused(STEP, sectionsOf({ header: null })).reason, 'document-track-changes-on-unsupported', 'a missing part would be CREATED: not opened');
  assert.equal(refused({ intent: 'edit_footer', section: { index: 0, of: 2 }, lines: ['a', 'b'], inheritedBy: [1] }).reason, 'document-track-changes-on-unsupported', 'edit_footer was opened by GH #479 U12.2c for the SAME shape only: its lines mode stays refused');
  const inPart = docxAdapter.classifyOperation(primaryFor(tcOf(true, [chg('ParaAdd', 'Other', 'h1', 5)]), sectionsOf()), opOf(STEP));
  assert.equal(inPart.state, 'FAIL_CLOSED'); assert.equal(inPart.evidence.reason, 'target-in-pending-change');
  const unreadable = docxAdapter.classifyOperation(primaryFor({ trackModeOn: 'yes', pendingRevisionCount: 0 }, sectionsOf()), opOf(STEP));
  assert.equal(unreadable.state, 'FAIL_CLOSED', 'an unreadable revision state is never APPLY');
});

test('the safety guards of the untracked write apply to the tracked one unchanged: a multi-paragraph / mixed-format header is refused by the SAME named guard under track ON as under track OFF', () => {
  const multi = sectionsOf({ header: ['first', 'second'] });
  const on = hf.classify(primaryFor(tcOf(true, []), multi), opOf(STEP)); const off = hf.classify(primaryFor(tcOf(false, []), multi), opOf(STEP));
  assert.equal(off.state, 'FAIL_CLOSED'); assert.equal(on.state, 'FAIL_CLOSED');
  assert.equal(on.evidence.reason, off.evidence.reason); assert.match(off.evidence.reason, /header-footer-replacement-would-drop-paragraphs/);
  const bold = sectionsOf(); bold[0].header.default.paras[0].runs[0].bold = true;
  assert.equal(hf.classify(primaryFor(tcOf(true, []), bold), opOf(STEP)).evidence.reason, hf.classify(primaryFor(tcOf(false, []), bold), opOf(STEP)).evidence.reason);
});

test('resolve tags the target ONLY under track mode ON and ONLY for the opened shape; lower() brackets exactly then, the untracked body is byte-identical to today\'s', () => {
  const op = opOf(STEP);
  const on = resolveOf(STEP, primaryFor(tcOf(true, []), sectionsOf())); const off = resolveOf(STEP, primaryFor(tcOf(false, []), sectionsOf()));
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  const lines = { intent: 'edit_header', section: { index: 0, of: 2 }, lines: ['a'], inheritedBy: [1] };
  assert.equal('__trackedWrite' in resolveOf(lines, primaryFor(tcOf(true, []), sectionsOf())).target, false);
  assert.deepEqual(hf.preDispatchCheck(op, on.target), { ok: true });
  const lowOff = hf.lower(op, off.target);
  assert.equal(lowOff.body, hf.commandBody(lowOff.meta)); assert.equal(lowOff.meta.tracked, undefined);
  assert.match(lowOff.body, /RemoveAllElements\(\)/);
  const lowOn = hf.lower(op, on.target);
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  assert.ok(lowOn.body.includes(hf.commandBody(lowOn.meta)), 'the family\'s tracked body runs inside the bracket');
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('range.Delete()') && lowOn.body.indexOf('range.Delete()') < lowOn.body.indexOf("range.AddText(m.text, 'after')") && lowOn.body.indexOf("range.AddText(m.text, 'after')") < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
});

// ---- a fake Builder: the ORDER of the engine calls ----
function run(body, { paragraphs = ['old header'], startTrack = false, restoreFails = false, deleteFails = false, addFails = false } = {}) {
  const log = []; let track = startTrack;
  const runObj = { GetClassType: () => 'run' };
  const paraOf = (t, idx) => ({
    GetClassType: () => 'paragraph', GetText: () => t, GetElementsCount: () => 1, GetElement: () => runObj,
    GetRange: (a, b) => ({ Delete: () => { log.push(`Delete(${idx},${a}-${b})`); return !deleteFails; }, AddText: (x, pos) => { log.push(`AddText(${idx},${x},${pos})`); return addFails ? false : true; } }),
    AddText: x => log.push(`para.AddText(${idx},${x})`),
  });
  const paras = paragraphs.map(paraOf);
  const header = { GetElementsCount: () => paras.length, GetElement: i => paras[i], RemoveAllElements: () => log.push('RemoveAllElements') };
  const sec = { GetHeader: (v, create) => { log.push(`GetHeader(${v},${create})`); return header; }, GetFooter: () => null };
  const doc = { GetSections: () => [sec, { GetHeader: () => null, GetFooter: () => null }], IsTrackRevisions: () => track, SetTrackRevisions: v => { if (restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const out = vm.runInNewContext('(function(Api, window){' + body + '})', {})({ GetDocument: () => doc }, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
const lowered = () => { const op = opOf(STEP); return hf.lower(op, resolveOf(STEP, primaryFor(tcOf(true, []), sectionsOf())).target); };

test('tracked body: track ON, the paragraph text deleted through its own range (the paragraph-end line break cut), the new text added AFTER that deleted range, no RemoveAllElements, flag restored, receipt ok', () => {
  for (const eol of ['', '\r\n', '\r', '\n']) {
    const r = run(lowered().body, { paragraphs: [`old header${eol}`] });
    assert.equal(r.out.ok, true, JSON.stringify(r.out));
    assert.deepEqual(r.log.filter(x => !x.startsWith('GetHeader')), ['track=true', 'Delete(0,0-10)', 'AddText(0,NEW HEADER,after)', 'track=false'], JSON.stringify(eol));
    assert.ok(!r.log.includes('RemoveAllElements')); assert.equal(r.track, false);
    assert.ok(!r.log.includes('GetHeader(default,true)'), 'a tracked write never creates the part');
  }
});

test('tracked body, a (hypothetical) multi-paragraph part: EVERY non-empty paragraph deleted (last first), the new text only after the FIRST; an empty paragraph skipped', () => {
  const r = run(lowered().body, { paragraphs: ['first', '', 'third'] });
  assert.equal(r.out.ok, true, JSON.stringify(r.out));
  assert.deepEqual(r.log.filter(x => /^(Delete|AddText|para)/.test(x)), ['Delete(2,0-5)', 'Delete(0,0-5)', 'AddText(0,NEW HEADER,after)']);
});

test('tracked body: a failed deletion / insertion is a NAMED stage with the flag still restored (never a silent insert on top of the old text); a restore that did not take is a NAMED failure; a prior ON flag is restored to ON', () => {
  const bad = run(lowered().body, { deleteFails: true });
  assert.equal(bad.out.ok, false); assert.equal(bad.out.reason, 'header-tracked-delete-failed'); assert.equal(bad.out.stage, 'DELETE');
  assert.ok(!bad.log.some(x => x.startsWith('AddText')), 'no insertion after a failed deletion'); assert.equal(bad.log[bad.log.length - 1], 'track=false');
  const add = run(lowered().body, { addFails: true });
  assert.equal(add.out.ok, false); assert.equal(add.out.reason, 'header-tracked-insert-failed'); assert.equal(add.out.stage, 'ADD-TEXT');
  const rf = run(lowered().body, { restoreFails: true });
  assert.equal(rf.out.ok, false); assert.equal(rf.out.reason, 'track-restore-failed'); assert.equal(rf.out.stage, 'TRACK_RESTORE');
  const on = run(lowered().body, { startTrack: true });
  assert.equal(on.out.ok, true); assert.equal(on.track, true);
});

// ---- verify ----
const before = changes => ({ primary: primaryFor(tcOf(true, changes), sectionsOf()) });
const after = (changes, header, over = {}) => ({ primary: primaryFor(tcOf(true, changes), sectionsOf({ header, ...over }), over.bodyText) });

test('verify (tracked): the new text in the target part + the prior revision kept + the new revisions bound to the target PART = ok at L1 and L3, in every NAMED text shape', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  for (const [header, shape] of [[['NEW HEADER'], 'final-only'], [['old headerNEW HEADER'], 'deleted-plus-final'], [['old NEW HEADER header'], 'deleted-with-final-spliced']]) {
    const a = after([PRIOR, ...NEWREV], header);
    const l1 = hf.verifyPrimitive(op, b, a); const l3 = hf.verifyPreservation(op, b, a);
    assert.equal(l1.ok, true, `${shape}: ${JSON.stringify(l1.evidence)}`); assert.equal(l1.evidence.textShape, shape); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2);
    assert.equal(l1.evidence.tracked, true); assert.equal('reason' in l1.evidence, false, 'a passing verify carries no failure reason');
    assert.equal(l3.ok, true, JSON.stringify(l3.evidence)); assert.equal(l3.evidence.priorRevisionsKept, true);
  }
});

test('verify (tracked) NEG: an UNTRACKED silent write, a LOST prior revision, a revision in ANOTHER part, a wrong text, a wrong paragraph count each fail by their OWN named reason', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = hf.verifyPrimitive(op, b, after([PRIOR], ['NEW HEADER']));
  assert.equal(none.ok, false); assert.equal(none.evidence.reason, 'header-tracked-no-new-revision'); assert.equal(none.evidence.textMatched, true); assert.equal(none.evidence.bound, false);
  const lost = hf.verifyPrimitive(op, b, after([...NEWREV], ['NEW HEADER']));
  assert.equal(lost.evidence.reason, 'header-tracked-prior-revision-lost'); assert.match(lost.evidence.detail, /lost=1/);
  const stray = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('TextAdd', 'Me', 'f1', 9, 'footer')], ['NEW HEADER']));
  assert.equal(stray.ok, false); assert.equal(stray.evidence.reason, 'header-tracked-revisions-unbound'); assert.match(stray.evidence.detail, /unbound=1;/);
  const body = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('TextAdd', 'Me', 'pt', 9, 'tail')], ['NEW HEADER']));
  assert.equal(body.ok, false, 'a new revision in the BODY is not bound to the header part'); assert.equal(body.evidence.reason, 'header-tracked-revisions-unbound');
  const wrong = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], ['OTHER']));
  assert.equal(wrong.evidence.reason, 'header-tracked-text-not-matched'); assert.equal(wrong.evidence.textShape, null); assert.match(wrong.evidence.detail, /^textShape=null;partText=OTHER;oldText=old header;newText=NEW HEADER;paragraphs=1\/1;/);
  const count = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], ['NEW HEADER', '', 'x']));
  assert.equal(count.evidence.reason, 'header-tracked-text-not-matched', 'extra text is not a named shape');
  const paras = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], ['NEW HEADER', '']));
  assert.equal(paras.evidence.reason, 'header-tracked-paragraph-count'); assert.match(paras.evidence.detail, /paragraphs=2\/1/);
  const gone = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], null));
  assert.equal(gone.ok, false); assert.equal(gone.evidence.reason, 'header-tracked-part-missing');
});

test('verify (tracked) L3: a changed OTHER part, a changed body, and the revision half are named apart; a passing L3 carries neither reason nor detail', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const otherPart = hf.verifyPreservation(op, b, after([PRIOR, ...NEWREV], ['NEW HEADER'], { footer: ['SOMETHING NEW'] }));
  assert.equal(otherPart.ok, false); assert.equal(otherPart.evidence.reason, 'header-tracked-core-preservation-failed'); assert.match(otherPart.evidence.detail, /^core=false;changedParts=\["0:footer:default"\];bodyUnchanged=true;/);
  const body = hf.verifyPreservation(op, b, after([PRIOR, ...NEWREV], ['NEW HEADER'], { bodyText: 'CHANGED BODY' }));
  assert.equal(body.ok, false); assert.match(body.evidence.detail, /bodyUnchanged=false/);
  const lost = hf.verifyPreservation(op, b, after([...NEWREV], ['NEW HEADER']));
  assert.equal(lost.evidence.reason, 'header-tracked-prior-revision-lost'); assert.match(lost.evidence.detail, /core=true;.*bound=false;.*lost=1/);
  const ok = hf.verifyPreservation(op, b, after([PRIOR, ...NEWREV], ['NEW HEADER']));
  assert.equal(ok.ok, true); assert.equal('reason' in ok.evidence, false); assert.equal('detail' in ok.evidence, false);
});

test('whole-task check (tracked): the target part reads the new text exactly once; none or twice does not', () => {
  const op = opOf(STEP); const fin = header => ({ primary: primaryFor(tcOf(true, [PRIOR, ...NEWREV]), sectionsOf({ header })) });
  assert.equal(hf.wholeTaskChecks(op, fin(['NEW HEADER']))[0].ok, true);
  assert.equal(hf.wholeTaskChecks(op, fin(['old header NEW HEADER']))[0].ok, true);
  assert.equal(hf.wholeTaskChecks(op, fin(['old header']))[0].ok, false);
  assert.equal(hf.wholeTaskChecks(op, fin(['NEW HEADER NEW HEADER']))[0].ok, false);
});

test('verify (untracked) is unchanged: a track-OFF write is ok with no tracked fields, and the strict "exactly one paragraph with the text" whole-task check still applies', () => {
  const op = opOf(STEP);
  const b = { primary: primaryFor(tcOf(false, []), sectionsOf()) }; const a = { primary: primaryFor(tcOf(false, []), sectionsOf({ header: ['NEW HEADER'] })) };
  const l1 = hf.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(hf.wholeTaskChecks(op, a)[0].ok, true);
  const dpf = { primary: primaryFor(tcOf(false, []), sectionsOf({ header: ['old header NEW HEADER'] })) };
  assert.equal(hf.wholeTaskChecks(op, dpf)[0].ok, false, 'a deleted-plus-final read is a TRACKED shape only');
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

test('the receipt\'s DISPATCHED_OUTCOME_UNKNOWN failure carries the tracked diagnosis from the FIRST round (failure.verifyEvidence.reason + .detail); the generic uncertainty reason is unchanged', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const rec = receiptOf(hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], ['OTHER'])).evidence);
  assert.equal(rec.failure.reason, 'VERIFY_CANNOT_PROVE_TERMINAL_STATE');
  assert.equal(rec.failure.verifyEvidence.reason, 'header-tracked-text-not-matched');
  assert.match(rec.failure.verifyEvidence.detail, /textShape=null;partText=OTHER;/);
});
