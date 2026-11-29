'use strict';

/**
 * GH #479 U12.2c (parent #467, issue #493, track mode ON): edit_footer joins edit_header -- the SAME family, the SAME opened shape (the whole-part single-text write on an existing, shown part), the SAME tracked body
 * (every paragraph's own range Delete + ApiRange.AddText(new, 'after')); the part is named by the op. For the user the footer is the same function as the header, and the closed footer was the last visible gap of the family.
 * Offline gate: the decision, the tag, the body (fake Builder: it reads the FOOTER, never the header), the verify shapes with the PART-named failure reasons ('footer-tracked-...'), and that edit_header is untouched.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const hf = require('../../src/adapters/docx/families/header-footer.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const DEFAULT_RUN = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Calibri', fontSize: 11 };
const para = t => ({ text: t, format: { alignment: 'left' }, runs: [{ text: t, ...DEFAULT_RUN }], inline: [] });
const part = (...texts) => ({ paragraphs: texts.length, paras: texts.map(para), simple: true, tables: [], withTables: false });
const sectionsOf = ({ header = ['old header'], footer = ['old footer'] } = {}) => [{ header: { default: header ? part(...header) : null, even: null, title: null }, footer: { default: footer ? part(...footer) : null, even: null, title: null }, titlePage: false, evenAndOdd: false },
  { header: { default: null, even: null, title: null }, footer: { default: null, even: null, title: null }, titlePage: false, evenAndOdd: false }];
const TOP = [{ index: 0, id: 'pi', classType: 'paragraph' }, { index: 1, id: 'pt', classType: 'paragraph' }];
const PARTS = [{ part: 'header', section: 0, variant: 'default', id: 'h1' }, { part: 'footer', section: 0, variant: 'default', id: 'f1' }];
const primaryFor = (tc, sections) => normalizeInventory({
  html: '<p>intro</p><p>tail</p>',
  document: { tables: [], trackChanges: tc, protection: PROT, shapes: [], charts: [], images: [], sections, defaultText: { fontFamily: 'Calibri', fontSize: 11 }, topLevelIds: TOP, tableCellIds: [], drawingContentIds: [], partContentIds: PARTS, sdtContentIds: [] },
  paragraphs: [{ text: 'intro', engineInternalId: 'pi' }, { text: 'tail', engineInternalId: 'pt' }],
});
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: [], TextRem: [] }, allChanges: changes });
const chg = (type, author, reviewedElement, i, value = 'v') => ({ type, author, date: 1000 + i, reviewedElement, value, authorSeq: i });
const PRIOR = chg('TextAdd', 'Other', 'pi', 0, 'intro');
const NEWREV = [chg('TextRem', 'Me', 'f1', 1, 'old footer'), chg('TextAdd', 'Me', 'f1', 2, 'NEW FOOTER')];
const STEP = { intent: 'edit_footer', section: { index: 0, of: 2 }, text: 'NEW FOOTER', inheritedBy: [1] };
const HEADER_STEP = { intent: 'edit_header', section: { index: 0, of: 2 }, text: 'NEW HEADER', inheritedBy: [1] };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const resolveOf = (step, primary) => hf.resolve(primary, undefined, { operation: opOf(step) });

test('classify: edit_footer (the whole-part single-text shape) under track mode ON reaches APPLY through the adapter, with and without a prior body revision; edit_header still does too', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) {
    const r = docxAdapter.classifyOperation(primaryFor(tc, sectionsOf()), opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
    assert.equal(docxAdapter.classifyOperation(primaryFor(tc, sectionsOf()), opOf(HEADER_STEP)).state, 'APPLY');
  }
  assert.equal(docxAdapter.classifyOperation(primaryFor(tcOf(false, []), sectionsOf()), opOf(STEP)).state, 'APPLY', 'track mode OFF is unchanged');
});

test('NEG: every footer shape that is NOT opened keeps the SAME named refusal (lines, paragraph mode, pageNumber, format, create a missing part); a pending change in the footer part refuses; an unreadable revision state refuses', () => {
  const refused = (step, secs = sectionsOf()) => {
    const r = docxAdapter.classifyOperation(primaryFor(tcOf(true, []), secs), opOf(step));
    assert.equal(r.state, 'FAIL_CLOSED', JSON.stringify([step.intent, r.evidence])); return r.evidence;
  };
  assert.equal(refused({ intent: 'edit_footer', section: { index: 0, of: 2 }, lines: ['a', 'b'], inheritedBy: [1] }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused({ intent: 'edit_footer', section: { index: 0, of: 2 }, text: 'NEW', paragraph: { index: 0, of: 1 }, inheritedBy: [1] }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused({ ...STEP, pageNumber: true }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused({ ...STEP, format: { bold: true } }).reason, 'document-track-changes-on-unsupported');
  assert.equal(refused(STEP, sectionsOf({ footer: null })).reason, 'document-track-changes-on-unsupported', 'a missing footer part would be CREATED: not opened');
  const inPart = docxAdapter.classifyOperation(primaryFor(tcOf(true, [chg('ParaAdd', 'Other', 'f1', 5)]), sectionsOf()), opOf(STEP));
  assert.equal(inPart.state, 'FAIL_CLOSED'); assert.equal(inPart.evidence.reason, 'target-in-pending-change');
  const inHeader = docxAdapter.classifyOperation(primaryFor(tcOf(true, [chg('ParaAdd', 'Other', 'h1', 5)]), sectionsOf()), opOf(STEP));
  assert.equal(inHeader.state, 'APPLY', 'a pending change in the HEADER part does not block the footer write');
  assert.equal(docxAdapter.classifyOperation(primaryFor({ trackModeOn: 'yes', pendingRevisionCount: 0 }, sectionsOf()), opOf(STEP)).state, 'FAIL_CLOSED');
});

test('the safety guards apply to the tracked footer write unchanged: a two-paragraph footer is refused by the SAME named guard under track ON as under OFF', () => {
  const multi = sectionsOf({ footer: ['first', 'second'] });
  const on = hf.classify(primaryFor(tcOf(true, []), multi), opOf(STEP)); const off = hf.classify(primaryFor(tcOf(false, []), multi), opOf(STEP));
  assert.equal(on.state, 'FAIL_CLOSED'); assert.equal(on.evidence.reason, off.evidence.reason); assert.match(off.evidence.reason, /header-footer-replacement-would-drop-paragraphs/);
});

test('resolve tags the target ONLY under track mode ON; the tracked footer body reads the FOOTER part (never the header) and is bracketed; the untracked body keeps RemoveAllElements', () => {
  const op = opOf(STEP);
  const on = resolveOf(STEP, primaryFor(tcOf(true, []), sectionsOf())); const off = resolveOf(STEP, primaryFor(tcOf(false, []), sectionsOf()));
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  assert.deepEqual(hf.preDispatchCheck(op, on.target), { ok: true });
  const lowOff = hf.lower(op, off.target); const lowOn = hf.lower(op, on.target);
  assert.equal(lowOff.body, hf.commandBody(lowOff.meta)); assert.match(lowOff.body, /RemoveAllElements\(\)/);
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.part, 'footer');
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('range.Delete()') && lowOn.body.indexOf("range.AddText(m.text, 'after')") < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
});

function run(body, { paragraphs = ['old footer'], deleteFails = false, addFails = false } = {}) {
  const log = []; let track = false;
  const runObj = { GetClassType: () => 'run' };
  const paraOf = (t, idx) => ({
    GetClassType: () => 'paragraph', GetText: () => t, GetElementsCount: () => 1, GetElement: () => runObj,
    GetRange: (a, b) => ({ Delete: () => { log.push(`Delete(${idx},${a}-${b})`); return !deleteFails; }, AddText: (x, pos) => { log.push(`AddText(${idx},${x},${pos})`); return !addFails; } }),
  });
  const paras = paragraphs.map(paraOf);
  const partObj = { GetElementsCount: () => paras.length, GetElement: i => paras[i], RemoveAllElements: () => log.push('RemoveAllElements') };
  const sec = { GetHeader: (v, create) => { log.push(`GetHeader(${v},${create})`); return null; }, GetFooter: (v, create) => { log.push(`GetFooter(${v},${create})`); return partObj; } };
  const doc = { GetSections: () => [sec, { GetHeader: () => null, GetFooter: () => null }], IsTrackRevisions: () => track, SetTrackRevisions: v => { log.push(`track=${v}`); track = v; } };
  const out = vm.runInNewContext('(function(Api, window){' + body + '})', {})({ GetDocument: () => doc }, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
const lowered = () => hf.lower(opOf(STEP), resolveOf(STEP, primaryFor(tcOf(true, []), sectionsOf())).target);

test('tracked footer body: track ON, the footer paragraph text deleted through its own range (line break cut), the new text added AFTER it, the footer (never the header, never created) read, flag restored', () => {
  for (const eol of ['', '\r\n']) {
    const r = run(lowered().body, { paragraphs: [`old footer${eol}`] });
    assert.equal(r.out.ok, true, JSON.stringify(r.out));
    assert.deepEqual(r.log.filter(x => !x.startsWith('GetFooter')), ['track=true', 'Delete(0,0-10)', 'AddText(0,NEW FOOTER,after)', 'track=false'], JSON.stringify(r.log));
    assert.ok(r.log.some(x => x === 'GetFooter(default,false)'), 'the footer is read');
    assert.ok(!r.log.some(x => x.startsWith('GetHeader')), 'the header is never touched'); assert.ok(!r.log.includes('GetFooter(default,true)')); assert.ok(!r.log.includes('RemoveAllElements'));
  }
});

test('tracked footer body: a failed deletion / insertion is a stage NAMED after the PART (footer-tracked-...), the flag restored; a failed deletion never inserts', () => {
  const bad = run(lowered().body, { deleteFails: true });
  assert.equal(bad.out.ok, false); assert.equal(bad.out.reason, 'footer-tracked-delete-failed'); assert.equal(bad.out.stage, 'DELETE'); assert.ok(!bad.log.some(x => x.startsWith('AddText'))); assert.equal(bad.log[bad.log.length - 1], 'track=false');
  const add = run(lowered().body, { addFails: true });
  assert.equal(add.out.reason, 'footer-tracked-insert-failed');
});

// ---- verify ----
const before = changes => ({ primary: primaryFor(tcOf(true, changes), sectionsOf()) });
const after = (changes, footer, over = {}) => ({ primary: primaryFor(tcOf(true, changes), sectionsOf({ footer, ...over })) });

test('verify (tracked): the new text in the FOOTER part + the prior revision kept + the new revisions bound to the footer PART = ok at L1 and L3, in every named text shape', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  for (const [footer, shape] of [[['NEW FOOTER'], 'final-only'], [['old footerNEW FOOTER'], 'deleted-plus-final'], [['old NEW FOOTER footer'], 'deleted-with-final-spliced']]) {
    const a = after([PRIOR, ...NEWREV], footer);
    const l1 = hf.verifyPrimitive(op, b, a); const l3 = hf.verifyPreservation(op, b, a);
    assert.equal(l1.ok, true, `${shape}: ${JSON.stringify(l1.evidence)}`); assert.equal(l1.evidence.textShape, shape); assert.equal(l1.evidence.part, 'footer'); assert.equal('reason' in l1.evidence, false);
    assert.equal(l3.ok, true, JSON.stringify(l3.evidence));
  }
});

test('verify (tracked) NEG: the failure reasons are named after the FOOTER; a revision in the HEADER part or the body is unbound; a changed header part or body fails L3', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  assert.equal(hf.verifyPrimitive(op, b, after([PRIOR], ['NEW FOOTER'])).evidence.reason, 'footer-tracked-no-new-revision');
  assert.equal(hf.verifyPrimitive(op, b, after([...NEWREV], ['NEW FOOTER'])).evidence.reason, 'footer-tracked-prior-revision-lost');
  assert.equal(hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], ['OTHER'])).evidence.reason, 'footer-tracked-text-not-matched');
  const wrongPart = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('TextAdd', 'Me', 'h1', 9, 'header')], ['NEW FOOTER']));
  assert.equal(wrongPart.ok, false); assert.equal(wrongPart.evidence.reason, 'footer-tracked-revisions-unbound', 'a revision in the HEADER part is not bound to the footer write');
  const inBody = hf.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('TextAdd', 'Me', 'pt', 9, 'tail')], ['NEW FOOTER']));
  assert.equal(inBody.evidence.reason, 'footer-tracked-revisions-unbound');
  const otherPart = hf.verifyPreservation(op, b, after([PRIOR, ...NEWREV], ['NEW FOOTER'], { header: ['TOUCHED HEADER'] }));
  assert.equal(otherPart.ok, false); assert.equal(otherPart.evidence.reason, 'footer-tracked-core-preservation-failed'); assert.match(otherPart.evidence.detail, /changedParts=\["0:header:default"\]/);
  assert.equal(hf.verifyPreservation(op, b, after([...NEWREV], ['NEW FOOTER'])).evidence.reason, 'footer-tracked-prior-revision-lost');
});

test('edit_header is untouched by the part-named reasons: its failures still say header-tracked-...', () => {
  const op = opOf(HEADER_STEP); const b = before([PRIOR]);
  const a = { primary: primaryFor(tcOf(true, [PRIOR]), sectionsOf({ header: ['NEW HEADER'] })) };
  assert.equal(hf.verifyPrimitive(op, b, a).evidence.reason, 'header-tracked-no-new-revision');
  assert.equal(hf.verifyPrimitive(op, b, { primary: primaryFor(tcOf(true, [PRIOR, chg('TextAdd', 'Me', 'h1', 3, 'x')]), sectionsOf({ header: ['OTHER'] })) }).evidence.reason, 'header-tracked-text-not-matched');
});

test('whole-task check (tracked): the footer part reads the new text exactly once; none or twice does not', () => {
  const op = opOf(STEP); const fin = footer => ({ primary: primaryFor(tcOf(true, [PRIOR, ...NEWREV]), sectionsOf({ footer })) });
  assert.equal(hf.wholeTaskChecks(op, fin(['NEW FOOTER']))[0].ok, true);
  assert.equal(hf.wholeTaskChecks(op, fin(['old footer NEW FOOTER']))[0].ok, true);
  assert.equal(hf.wholeTaskChecks(op, fin(['old footer']))[0].ok, false);
  assert.equal(hf.wholeTaskChecks(op, fin(['NEW FOOTER NEW FOOTER']))[0].ok, false);
});
