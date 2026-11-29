'use strict';

/**
 * GH #479 U11.2c-A step 2 (parent #467): add_link under track mode ON through the word /10 Bridge capability docx.hyperlink.add.tracked.write/v1. Offline gate: the decision (adapter + family), the named
 * refusals, the tag, the lowered body (the tracked bracket around the family's own Bridge-client body, no engine-internal token in the PRODUCT body), the FULL prelude + body run against the REAL built rev10b
 * block in a fake engine, the off-runtime refusal by the prelude gate, the PUBLIC tool schema, and the verify shapes (GREEN + NEG). Whether the real engine does what LIVE q-v121 measured (reject_all == before,
 * accept_all == the track-OFF link) is the LIVE harness's question (MODE=v10) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const rich = require('../../src/adapters/docx/families/rich.cjs');
const driver = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { validateDocxWriteRequest } = require('../../src/server/docx-write-tools.cjs');

const PARA = 'GH479U112CA the whole paragraph';
const OTHER = 'GH479U112CA another paragraph';
const URL = 'https://example.test/add';
const GATE_ON = { hyperlinkAddTrackedBridge: true };
const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const PROPS = { bold: false, italic: false, underline: false, strike: false, fontFamily: 'Arial', fontSize: 22, language: 'en-US' };
const row = (i, author = 'Other', reviewed = `e${i}`, value = `v${i}`) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: reviewed, value, authorSeq: i });
const tcOf = (on, changes = []) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
const primaryOf = (tc, { gate = GATE_ON, texts = [PARA, OTHER], links = [], paragraphExtra = {} } = {}) => normalizeInventory({
  html: texts.map(t => `<p>${t}</p>`).join(''),
  paragraphs: texts.map((t, i) => ({ text: t, hyperlinks: i === 0 ? links : [], props: PROPS, noteRefs: { footnote: 0, endnote: 0 }, sectionIndex: 0, engineInternalId: `P${i}`, ...(i === 0 ? paragraphExtra : {}) })),
  document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tc, protection: PROT, comments: [], footnotes: [], endnotes: [], bookmarks: [], inMainBody: true },
  runtime: { internalGate: gate },
});
const STEP = { intent: 'add_link', selector: { text: PARA }, url: URL };
const opOf = (step = STEP) => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };

test('classify: add_link under track mode ON reaches APPLY on a runtime that carries the capability (adapter AND family), also with a pending change in ANOTHER block', () => {
  const op = opOf();
  for (const tc of [tcOf(true), tcOf(true, [row(1, 'Other', 'P1', 'another')])]) {
    const p = primaryOf(tc);
    assert.equal(rich.classify(p, op).state, 'APPLY', JSON.stringify(rich.classify(p, op).evidence));
    const a = docxAdapter.classifyOperation(p, op);
    assert.ok(['APPLY', 'FAIL_CLOSED'].includes(a.state));
    if (tc.pendingRevisionCount === 0) assert.equal(a.state, 'APPLY', JSON.stringify(a.evidence));
  }
});
test('NEG refusals, each named, BEFORE any dispatch: runtime not proven, a matchText range, a non-paragraph unit, an unobservable revision state, a pending change IN the target paragraph', () => {
  const op = opOf();
  const noRt = rich.classify(primaryOf(tcOf(true), { gate: {} }), op);
  assert.equal(noRt.state, 'FAIL_CLOSED'); assert.equal(noRt.evidence.reason, 'docx-hyperlink-add-tracked-bridge-runtime-not-proven');
  const rng = rich.classify(primaryOf(tcOf(true)), opOf({ ...STEP, matchText: 'whole' }));
  assert.equal(rng.state, 'FAIL_CLOSED'); assert.match(String(rng.evidence.reason), /match-text|match-not-found|match-ambiguous|matchText/i);
  const bad = primaryOf({ trackModeOn: 'yes', pendingRevisionCount: 0 });
  for (const r of [rich.classify(bad, op), docxAdapter.classifyOperation(bad, op)]) { assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'revision-state-unobservable'); }
  const inHost = rich.classify(primaryOf(tcOf(true, [row(1, 'Other', 'P0', 'whole paragraph')])), op);
  assert.equal(inHost.state, 'FAIL_CLOSED', JSON.stringify(inHost.evidence)); assert.match(String(inHost.evidence.reason), /target-in-pending-change|pending-revision/);
});
test('track mode OFF is untouched: the previous classify decides, and the untracked body is byte-identical (no tracked tag, no bracket)', () => {
  const op = opOf(); const off = primaryOf(tcOf(false), { gate: {} });
  assert.equal(rich.classify(off, op).state, 'APPLY');
  const t = rich.resolve(off, STEP.selector, { operation: op }).target;
  assert.equal('__trackedWrite' in t, false);
  const low = rich.lower(op, t);
  assert.equal(low.meta.action, 'link'); assert.equal(low.meta.tracked, undefined); assert.equal(low.body, rich.commandBody(low.meta));
});
test('resolve tags the target ONLY under track mode ON; lower() brackets exactly then, and the tracked PRODUCT body carries no engine-internal token', () => {
  const op = opOf(); const on = rich.resolve(primaryOf(tcOf(true)), STEP.selector, { operation: op });
  assert.equal(on.target.__trackedWrite, true); assert.deepEqual(rich.preDispatchCheck(op, on.target), { ok: true });
  const low = rich.lower(op, on.target);
  assert.equal(low.meta.bridgeHyperlinkAddTracked, true); assert.equal(low.meta.tracked, true); assert.equal(low.meta.sessionAuthor, true); assert.equal(low.meta.action, 'linkTracked');
  assert.ok(low.body.includes(rich.commandBodyTracked(low.meta)), 'the family\'s own Bridge-client body runs UNCHANGED inside the bracket');
  assert.ok(low.body.indexOf('SetTrackRevisions(true)') < low.body.indexOf('__eoGh479U112caAddTracked') && low.body.indexOf('__eoGh479U112caAddTracked') < low.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  assert.ok(!/\bGet_\w+|\bSet_\w+|\.Run\b|private_GetImpl|SetReviewType|\.Controller\b|AddHyperlink\(/.test(low.body), 'no engine-internal token in the product body (direct-internal-guard)');
  new vm.Script(`(async function(){${low.body}})`);
  const tip = rich.lower(opOf({ ...STEP, tooltip: 'tip' }), on.target); assert.equal(tip.meta.tooltip, 'tip');
  assert.equal(low.meta.tooltip, URL, 'the tooltip defaults to the url, like the untracked write');
});

// ---- the FULL prelude + body against the REAL built rev10b block, fake engine ------------------
const BLOCK = fs.readFileSync(path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1/rev10b-candidate/bridge-block.js'), 'utf8');
function fakeEngine({ track = false, restoreFails = false } = {}) {
  const log = []; const state = { track, removed: false };
  const lang = { Val: 'en-US', EastAsia: 'en-US', Bidi: 'ar-SA', Copy() { return Object.assign({}, this); } };
  const compiled = { Copy() { return Object.assign({}, this); }, Bold: false, Lang: lang, FontFamily: 'Arial' }; const direct = { Copy() { return this; } };
  const firstEl = { GetClassType: () => 'run', GetText: () => PARA, Run: { Get_TextPr: () => direct, Get_CompiledPr: () => compiled } };
  const link = { Content: [{ Set_Pr: () => log.push(`link.Set_Pr(track=${state.track})`), Set_RStyle: () => {} }], SetReviewType: t => log.push(`link.SetReviewType(${t})`) };
  const D = { Remove: () => { log.push('D.Remove'); state.removed = true; }, GetSelectedText: () => PARA, Get_Styles: () => ({ GetDefaultHyperlink: () => 'HL' }), Controller: { AddHyperlink: () => { log.push('AddHyperlink'); return link; } } };
  const para = { GetClassType: () => 'paragraph', GetText: () => PARA + '\r\n', GetRange: () => ({ Select: () => log.push('range.Select') }), GetElementsCount: () => 1, GetElement: () => firstEl, Paragraph: { Get_TextPr: () => direct, Get_ParaContentPos: () => ({}) } };
  const doc = { Document: D, GetElementsCount: () => 1, GetElement: () => para, IsTrackRevisions: () => state.track, SetTrackRevisions: v => { if (restoreFails && v === false && state.removed && log.includes('link.SetReviewType(2)') && log.filter(x => x === 'track=false').length >= 3) return; log.push(`track=${v}`); state.track = v; } };
  return { Api: { GetDocument: () => doc }, log, state };
}
function lowered() { const op = opOf(); return rich.lower(op, rich.resolve(primaryOf(tcOf(true)), STEP.selector, { operation: op }).target).body; }
function runFull(eng, block = BLOCK) { return JSON.parse(JSON.stringify(new vm.Script('(function(Api, window){' + block + '\n' + driver.gh479U112caAddTrackedPrelude() + lowered() + '})').runInNewContext({})(eng.Api, {}))); }
test('the REAL rev10b block, through the driver prelude + the family body: the tracked add runs inside the track bracket (ON before the write, the flag restored), receipt { ok: true }', () => {
  const eng = fakeEngine(); const out = runFull(eng);
  assert.deepEqual(out, { ok: true }, JSON.stringify(out));
  assert.equal(eng.log[0], 'track=true'); assert.equal(eng.log[eng.log.length - 1], 'track=false'); assert.equal(eng.state.track, false);
  assert.ok(eng.log.indexOf('D.Remove') > 0 && eng.log.indexOf('AddHyperlink') > eng.log.indexOf('D.Remove') && eng.log.indexOf('link.SetReviewType(2)') > eng.log.indexOf('AddHyperlink'));
});
test('an off-runtime manifest is refused BY THE PRELUDE gate with mutation NONE (no write attempted)', () => {
  const eng = fakeEngine();
  const off9 = BLOCK.replace('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/10"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/9"'); assert.notEqual(off9, BLOCK);
  const out = runFull(eng, off9);
  assert.equal(out.ok, false); assert.equal(out.reason, 'PATCH_VERSION_MISMATCH'); assert.equal(out.mutation, 'NONE');
  assert.equal(eng.log.some(x => x === 'D.Remove' || x === 'AddHyperlink'), false);
});
test('the PUBLIC tool schema: the link target is `href` (a `url` field is refused as a route override by the shared security walk -- by design); the validator maps href -> url, and the plan is the same as the direct one', () => {
  const PUB = { intent: 'add_link', selector: { text: PARA }, href: URL };
  for (const step of [{ ...PUB }, { ...PUB, tooltip: 'tip' }]) {
    const v = validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [step] } });
    assert.equal(v.ok, true, JSON.stringify(v).slice(0, 300));
    const p = planOperations(v.task); assert.equal(p.ok, true, JSON.stringify(p)); assert.equal(p.operations[0].url, URL);
  }
  const bad = validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [{ ...STEP }] } });
  assert.equal(bad.ok, false); assert.equal(bad.code, 'ROUTE_OVERRIDE', 'the adapter-level `url` field never reaches the product through the public schema');
});

// ---- verify ----
const obs = (text, changes, links = [], tc = true) => ({ primary: normalizeInventory({ html: `<p>${text}</p><p>${OTHER}</p>`,
  paragraphs: [{ text, hyperlinks: links, props: PROPS, noteRefs: { footnote: 0, endnote: 0 }, engineInternalId: 'P0', sectionIndex: 0 }, { text: OTHER, hyperlinks: [], props: PROPS, noteRefs: { footnote: 0, endnote: 0 }, engineInternalId: 'P1', sectionIndex: 0 }],
  document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tcOf(tc, changes), protection: PROT, comments: [], footnotes: [], endnotes: [], bookmarks: [], inMainBody: true }, runtime: { internalGate: GATE_ON } }) });
const mk = (i, t) => ({ type: 'TextAdd', author: 'Me', date: 2000 + i, reviewedElement: 'P0', value: t, authorSeq: i });
test('verify (tracked) L1: at least one NEW revision bound to the target paragraph\'s block + none lost; the link being listed or not is reported, not required; no revision = an UNTRACKED silent write', () => {
  const op = opOf(); const before = obs(PARA, []);
  const doubled = rich.verifyPrimitive(op, before, obs(PARA + PARA, [mk(1, PARA)], [{ text: PARA, url: URL, tip: URL }]));
  assert.equal(doubled.evidence.tracked, true); assert.equal(doubled.evidence.lostRevisions, 0, JSON.stringify(doubled.evidence)); assert.equal(doubled.evidence.linkListed, null, 'the doubled paragraph is not addressable by the target text: reported as unread, not as a failure');
  const l1 = rich.verifyPrimitive(op, before, obs(PARA, [mk(1, PARA)], [{ text: PARA, url: URL, tip: URL }]));
  assert.equal(l1.evidence.linkListed, true); assert.equal(l1.evidence.newRevisions, 1);
  const none = rich.verifyPrimitive(op, before, obs(PARA, []));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
});
test('verify (tracked) L3 NEG: a lost prior revision, a changed OTHER paragraph, are named failures; the paragraph reading as its own text OR as deleted + inserted both pass the round trip', () => {
  const op = opOf(); const prior = { type: 'TextAdd', author: 'Other', date: 1, reviewedElement: 'P0', value: 'x', authorSeq: 0 };
  const lost = rich.verifyPreservation(op, obs(PARA, [prior]), obs(PARA + PARA, [mk(1, PARA)]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.priorRevisionsKept, false);
  const a = rich.verifyPreservation(op, obs(PARA, []), obs(PARA, [mk(1, PARA)])); assert.equal(a.evidence.roundTrip.ok, true, JSON.stringify(a.evidence).slice(0, 300));
  const b = rich.verifyPreservation(op, obs(PARA, []), obs(PARA + PARA, [mk(1, PARA)])); assert.equal(b.evidence.roundTrip.ok, true, JSON.stringify(b.evidence).slice(0, 300));
  const changed = rich.verifyPreservation(op, obs(PARA, []), { primary: normalizeInventory({ html: `<p>${PARA + PARA}</p><p>changed other</p>`, paragraphs: [{ text: PARA + PARA, hyperlinks: [], props: PROPS, noteRefs: { footnote: 0, endnote: 0 }, engineInternalId: 'P0', sectionIndex: 0 }, { text: 'changed other', hyperlinks: [], props: PROPS, noteRefs: { footnote: 0, endnote: 0 }, engineInternalId: 'P1', sectionIndex: 0 }],
    document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tcOf(true, [mk(1, PARA)]), protection: PROT, comments: [], footnotes: [], endnotes: [], bookmarks: [], inMainBody: true }, runtime: { internalGate: GATE_ON } }) });
  assert.equal(changed.ok, false); assert.equal(changed.evidence.roundTrip.ok, false);
});
test('verify (untracked) is unchanged: a track-OFF add still needs the link LISTED on the target and carries no tracked fields', () => {
  const op = opOf();
  const b = obs(PARA, [], [], false); const a = obs(PARA, [], [{ text: PARA, url: URL, tip: URL }], false);
  const l1 = rich.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(rich.verifyPrimitive(op, b, obs(PARA, [], [], false)).ok, false);
});
