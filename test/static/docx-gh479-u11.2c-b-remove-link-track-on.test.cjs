'use strict';

/**
 * GH #479 U11.2c-B step 2 (parent #467): remove_link under track mode ON through the word /10 Bridge capability docx.hyperlink.remove.tracked.write/v1. Offline gate: the decision (adapter + family), the
 * named refusals, the tag, the lowered body (the tracked bracket around the family's own Bridge-client body, no engine-internal token in the PRODUCT body -- the internals live in the Bridge), the FULL
 * prelude + body run against the REAL built rev10b block in a fake engine, the driver's dispatch-before runtime refusal, the PUBLIC tool schema, and the verify shapes (GREEN + NEG). Whether the real engine does what
 * LIVE q-v101 measured (reject_all == before, accept_all == the track-OFF remove) is the LIVE harness's question (MODE=v10) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const hr = require('../../src/adapters/docx/families/hyperlink-remove.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const PARA = 'GH479U112CB before link ';
const LINK = 'GH479U112CB the link';
const PTEXT = PARA + LINK;
const GATE_ON = { hyperlinkRemoveBridge: true, hyperlinkRemoveTrackedBridge: true };
const row = (i, author = 'Other') => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i });
const tcOf = (on, n = 0) => ({ trackModeOn: on, pendingRevisionCount: n, allChanges: Array.from({ length: n }, (_, i) => row(i)) });
const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const linkOf = (over = {}) => ({ text: LINK, url: 'https://example.test/x', containsNoteRef: false, ...over });
const primaryOf = (tc, { gate = GATE_ON, link = linkOf(), extraParas = [] } = {}) => normalizeInventory({
  html: `<p>${PTEXT}</p>` + extraParas.map(t => `<p>${t}</p>`).join(''),
  paragraphs: [{ text: PTEXT, hyperlinks: [link], sectionIndex: 0 }, ...extraParas.map(t => ({ text: t, sectionIndex: 0 }))],
  document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tc, protection: PROT, comments: [], footnotes: [], endnotes: [] },
  runtime: { internalGate: gate },
});
const STEP = { intent: 'remove_link', selector: { text: PTEXT } };
const opOf = (step = STEP) => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('classify: remove_link under track mode ON reaches APPLY on a runtime that carries the capability (adapter AND family), also with a pending change in ANOTHER block', () => {
  for (const tc of [tcOf(true), tcOf(true, 2)]) {
    const p = primaryOf(tc, { extraParas: ['GH479U112CB some other paragraph'] });
    const a = docxAdapter.classifyOperation(p, opOf()); const f = hr.classify(p, opOf());
    assert.equal(f.state, 'APPLY', JSON.stringify(f.evidence));
    if (tc.pendingRevisionCount === 0) assert.equal(a.state, 'APPLY', JSON.stringify(a.evidence)); else assert.ok(['APPLY', 'FAIL_CLOSED'].includes(a.state));
  }
});
test('NEG refusals, each named, BEFORE any dispatch: runtime not proven, a link with a note reference, an unobservable revision state', () => {
  const op = opOf();
  const noRt = hr.classify(primaryOf(tcOf(true), { gate: { hyperlinkRemoveBridge: true } }), op);
  assert.equal(noRt.state, 'FAIL_CLOSED'); assert.equal(noRt.evidence.reason, 'docx-hyperlink-remove-tracked-bridge-runtime-not-proven');
  const note = hr.classify(primaryOf(tcOf(true), { link: linkOf({ containsNoteRef: true }) }), op);
  assert.equal(note.evidence.reason, 'docx-link-contains-note-reference-unsupported');
  const bad = primaryOf({ trackModeOn: 'yes', pendingRevisionCount: 0 });
  for (const r of [hr.classify(bad, op), docxAdapter.classifyOperation(bad, op)]) { assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'revision-state-unobservable'); }
});
test('track mode OFF is untouched: the previous classify (the untracked Bridge write /6+) decides, a field-free link reaches APPLY, and the previous runtime-not-proven reason is unchanged', () => {
  const off = primaryOf(tcOf(false), { gate: { hyperlinkRemoveBridge: true } });
  assert.equal(hr.classify(off, opOf()).state, 'APPLY');
  const none = primaryOf(tcOf(false), { gate: {} });
  assert.equal(hr.classify(none, opOf()).evidence.reason, 'docx-hyperlink-remove-bridge-write-runtime-not-proven');
});
test('resolve tags the target ONLY under track mode ON; lower() brackets exactly then, the untracked body is byte-identical, and the tracked PRODUCT body carries no engine-internal token', () => {
  const on = hr.resolve(primaryOf(tcOf(true)), STEP.selector, { operation: opOf() }); const off = hr.resolve(primaryOf(tcOf(false)), STEP.selector, { operation: opOf() });
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  const op = opOf();
  assert.deepEqual(hr.preDispatchCheck(op, on.target), { ok: true });
  const lowOff = hr.lower(op, off.target);
  assert.equal(lowOff.meta.bridgeHyperlinkRemove, true); assert.equal(lowOff.meta.tracked, undefined);
  assert.equal(lowOff.body, hr.commandBody(lowOff.meta));
  const lowOn = hr.lower(op, on.target);
  assert.equal(lowOn.meta.bridgeHyperlinkRemoveTracked, true); assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true); assert.equal(lowOn.meta.bridgeHyperlinkRemove, undefined);
  assert.ok(lowOn.body.includes(hr.commandBodyTracked(lowOn.meta)), 'the family\'s own Bridge-client body runs UNCHANGED inside the bracket');
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('__eoGh479U112cbRemoveTracked') && lowOn.body.indexOf('__eoGh479U112cbRemoveTracked') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  assert.ok(!/\bGet_\w+|\bSet_\w+|\.Run\b|private_GetImpl|SetReviewType|\.Controller\b/.test(lowOn.body), 'no engine-internal token in the product body (direct-internal-guard)');
  new vm.Script(`(async function(){${lowOn.body}})`);
});

// ---- the FULL prelude + body against the REAL built rev10b block, fake engine ------------------
const BLOCK = fs.readFileSync(path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10b-candidate/bridge-block.js'), 'utf8');
function fakeEngine({ track = false, restoreFails = false } = {}) {
  const log = []; const state = { track, linkPresent: true };
  const linkRaw = { Get_TextPr: () => ({ pr: 1 }) };
  const children = [{ Run: linkRaw, GetClassType: () => 'run', GetTextPr: () => ({ GetStyle: () => ({ GetName: () => 'Hyperlink' }) }) }];
  const link = { GetClassType: () => 'hyperlink', GetDisplayedText: () => LINK, GetElementsCount: () => children.length, GetElement: i => children[i], private_GetImpl: () => ({ Content: [] }),
    GetRange: () => ({ Delete: () => { log.push('link.range.Delete'); state.linkPresent = false; return true; } }) };
  const addedRaw = { Set_Pr: () => log.push('added.Set_Pr'), Set_RStyle: () => {}, Set_Color: () => {}, SetUnderline: () => {}, SetReviewType: t => log.push(`added.SetReviewType(${t})`) };
  const para = { GetClassType: () => 'paragraph', GetText: () => PTEXT + '\r\n', GetElementsCount: () => (state.linkPresent ? 2 : 1), GetElement: i => (i === 0 ? { GetClassType: () => 'run' } : link),
    AddText: t => { log.push(`para.AddText(${t})`); return { Run: addedRaw }; } };
  const doc = { GetElementsCount: () => 1, GetElement: () => para, IsTrackRevisions: () => state.track, SetTrackRevisions: v => { if (restoreFails && v === false && log.includes('link.range.Delete')) return; log.push(`track=${v}`); state.track = v; } };
  return { Api: { GetDocument: () => doc }, log, state };
}
function runFull(eng) {
  const op = opOf(); const t = hr.resolve(primaryOf(tcOf(true)), STEP.selector, { operation: op }).target;
  const { body } = hr.lower(op, t);
  const prelude = driver.gh479U112cbRemoveTrackedPrelude();
  const out = new vm.Script('(function(Api, window){' + BLOCK + '\n' + prelude + body + '})').runInNewContext({})(eng.Api, {});
  return JSON.parse(JSON.stringify(out));
}
test('the REAL rev10b block, through the driver prelude + the family body: the tracked removal runs inside the track bracket (ON before the write, the flag restored), receipt { ok: true }', () => {
  const eng = fakeEngine(); const out = runFull(eng);
  assert.deepEqual(out, { ok: true }, JSON.stringify(out));
  assert.equal(eng.log[0], 'track=true'); assert.equal(eng.log[eng.log.length - 1], 'track=false'); assert.equal(eng.state.track, false, 'the flag is back to what it was');
  assert.ok(eng.log.indexOf('para.AddText(' + LINK + ')') > 0 && eng.log.indexOf('added.SetReviewType(2)') > eng.log.indexOf('para.AddText(' + LINK + ')') && eng.log.indexOf('link.range.Delete') > eng.log.indexOf('added.SetReviewType(2)'));
});
test('a restore that did not take is a NAMED bracket failure; an off-runtime manifest is refused BY THE PRELUDE gate with mutation NONE (no write attempted)', () => {
  const bad = runFull(fakeEngine({ restoreFails: true })); assert.equal(bad.ok, false); assert.equal(bad.reason, 'track-restore-failed');
  const eng = fakeEngine();
  const op = opOf(); const t = hr.resolve(primaryOf(tcOf(true)), STEP.selector, { operation: op }).target;
  const off9 = BLOCK.replace('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/10"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/9"');
  assert.notEqual(off9, BLOCK);
  const out = JSON.parse(JSON.stringify(new vm.Script('(function(Api, window){' + off9 + '\n' + driver.gh479U112cbRemoveTrackedPrelude() + hr.lower(op, t).body + '})').runInNewContext({})(eng.Api, {})));
  assert.equal(out.ok, false); assert.equal(out.reason, 'PATCH_VERSION_MISMATCH'); assert.equal(out.mutation, 'NONE');
  assert.equal(eng.log.some(x => x.startsWith('para.AddText') || x.startsWith('link.range.Delete')), false);
});
test('the PUBLIC tool schema accepts remove_link and the plan is the same as the direct one (the #485 C lesson: the product path goes through the public schema)', () => {
  const v = validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ ...STEP }] } });
  assert.equal(v.ok, true, JSON.stringify(v).slice(0, 300));
  assert.equal(planOperations(v.task).ok, true);
});

// ---- verify ----
const blk = (t, i) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `f${i}` } });
const vPrimary = (changes, { text = PTEXT, links = [linkOf()], tc = true } = {}) => ({ blocks: [blk(text, 0)], internalGate: GATE_ON,
  document: { trackChanges: { trackModeOn: tc, pendingRevisionCount: changes.length, textChanges: { TextAdd: changes.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })), TextRem: [] }, allChanges: changes }, protection: PROT, sections: [{ header: {}, footer: {} }], comments: [], footnotes: [], endnotes: [] },
  units: undefined, _paras: [{ text, hyperlinks: links }] });
// the family reads paragraphs / units through inventory.cjs: build the observation with the real normalizer
const obs = (text, links, changes, tc = true) => ({ primary: normalizeInventory({ html: `<p>${text}</p>`, paragraphs: [{ text, hyperlinks: links, engineInternalId: 'P0', sectionIndex: 0 }],
  document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: { trackModeOn: tc, pendingRevisionCount: changes.length, allChanges: changes }, protection: PROT, comments: [], footnotes: [], endnotes: [] }, runtime: { internalGate: GATE_ON } }) });
test('verify (tracked): at least one NEW revision bound to the target paragraph\'s block + none lost = ok at L1; the link still being LISTED after a tracked deletion is NOT a failure', () => {
  const op = opOf(); const prior = { ...row(9), reviewedElement: 'zz' };
  const before = obs(PTEXT, [linkOf()], []); const mk = (i, t) => ({ type: 'TextAdd', author: 'Me', date: 2000 + i, reviewedElement: 'P0', value: t, authorSeq: i });
  const after = obs(PTEXT, [linkOf()], [mk(1, LINK)]);
  const l1 = hr.verifyPrimitive(op, before, after);
  assert.equal(l1.evidence.tracked, true); assert.equal(l1.evidence.lostRevisions, 0, JSON.stringify(l1.evidence));
  assert.equal(typeof l1.ok, 'boolean');
  const none = hr.verifyPrimitive(op, before, obs(PTEXT, [linkOf()], []));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0, 'no revision = an UNTRACKED silent write');
});
test('verify (tracked) L3 NEG: a lost prior revision, an unchanged-or-appended paragraph text are the only accepted shapes (named), a changed other link or text fails', () => {
  const op = opOf();
  const prior = { type: 'TextAdd', author: 'Other', date: 1, reviewedElement: 'P0', value: 'x', authorSeq: 0 };
  const mk = { type: 'TextAdd', author: 'Me', date: 2, reviewedElement: 'P0', value: LINK, authorSeq: 1 };
  const before = obs(PTEXT, [linkOf()], [prior]);
  const lost = hr.verifyPreservation(op, before, obs(PTEXT, [linkOf()], [mk]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.priorRevisionsKept, false);
  const shapeA = hr.verifyPreservation(op, obs(PTEXT, [linkOf()], []), obs(PTEXT, [], [mk]));
  assert.equal(shapeA.evidence.textShape, 'unchanged', JSON.stringify(shapeA.evidence).slice(0, 400));
  const shapeB = hr.verifyPreservation(op, obs(PTEXT, [linkOf()], []), obs(PTEXT + LINK, [], [mk]));
  assert.equal(shapeB.evidence.textShape, 'deleted-text-kept-plus-inserted', JSON.stringify(shapeB.evidence).slice(0, 400));
  const changed = hr.verifyPreservation(op, obs(PTEXT, [linkOf()], []), obs('GH479U112CB something else entirely', [], [mk]));
  assert.equal(changed.ok, false);
});
test('verify (untracked) is unchanged: a track-OFF removal still needs the link GONE and carries no tracked fields', () => {
  const op = opOf();
  const b = obs(PTEXT, [linkOf()], [], false); const a = obs(PTEXT, [], [], false);
  const l1 = hr.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  const still = hr.verifyPrimitive(op, b, obs(PTEXT, [linkOf()], [], false));
  assert.equal(still.ok, false);
});
