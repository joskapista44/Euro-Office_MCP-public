'use strict';

/**
 * GH #479 U11.3a (parent #467, track mode ON, opening #1 of the 9 REVERSIBLE families): insert_paragraphs no longer refuses `document-track-changes-on-unsupported`; the family's OWN
 * unchanged command body runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (new revisions bound to the write's own paragraphs,
 * no before-state revision lost). Offline gate: the decision, the tag, the body shape (fake Builder: the order of the engine calls), and the verify shapes. The LIVE decides whether the
 * engine does what U11.1b measured (reject_all == before, accept_all == the track-OFF write) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const pi = require('../../src/adapters/docx/families/paragraphs-insert.cjs');
const bracket = require('../../src/adapters/docx/families/track-on-bracket.cjs');

const ANCHOR = 'GH479U11.3a anchor';
const NEW1 = 'GH479U11.3a new one'; const NEW2 = 'GH479U11.3a new two';
const row = (type, value, i, author = 'A') => ({ type, author, date: 1000 + i, reviewedElement: `e${i}`, value, authorSeq: i });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
const primaryOf = (texts, tc) => normalizeInventory({ paragraphs: texts.map(t => ({ text: t, sectionIndex: 0 })), html: texts.map(t => `<p>${t}</p>`).join(''), document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tc } });
const STEP = { intent: 'insert_paragraphs', selector: { afterParagraph: ANCHOR }, paragraphs: [{ text: NEW1 }, { text: NEW2 }] };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const BEFORE_TEXTS = [ANCHOR, 'GH479U11.3a tail'];
const AFTER_TEXTS = [ANCHOR, NEW1, NEW2, 'GH479U11.3a tail'];
const PRIOR = row('TextAdd', 'GH479U11.3a tail', 0, 'Other');

test('classify: insert_paragraphs under track mode ON reaches APPLY (adapter gate AND the family copy), with and without prior revisions', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) {
    const p = primaryOf(BEFORE_TEXTS, tc);
    assert.equal(docxAdapter.classifyOperation(p, opOf(STEP)).state, 'APPLY', JSON.stringify(docxAdapter.classifyOperation(p, opOf(STEP)).evidence));
    assert.equal(pi.classify(p, opOf(STEP)).state, 'APPLY');
  }
});
test('NEG: the other body-insert intents and an unreadable revision state keep refusing under track mode ON', () => {
  const p = primaryOf(BEFORE_TEXTS, tcOf(true, []));
  // GH #479 U11.3c opened insert_table under track mode ON too (the SECOND of the 9 REVERSIBLE families) -- add_bookmark stays closed, so it is the still-valid NEG example here.
  const bookmark = opOf({ intent: 'add_bookmark', selector: { text: ANCHOR }, name: 'gh479u113abm' });
  const r = docxAdapter.classifyOperation(p, bookmark);
  assert.equal(r.state, 'FAIL_CLOSED'); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported');
  const bad = primaryOf(BEFORE_TEXTS, { trackModeOn: 'yes', pendingRevisionCount: 0 });
  const r2 = docxAdapter.classifyOperation(bad, opOf(STEP));
  assert.equal(r2.state, 'FAIL_CLOSED'); assert.equal(r2.evidence.reason, 'revision-state-unobservable');
});
test('resolve tags the target ONLY under track mode ON; lower() brackets exactly then, and the untracked body is byte-identical to today\'s', () => {
  const on = pi.resolve(primaryOf(BEFORE_TEXTS, tcOf(true, [])), STEP.selector); const off = pi.resolve(primaryOf(BEFORE_TEXTS, tcOf(false, [])), STEP.selector);
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  const op = opOf(STEP);
  assert.deepEqual(pi.preDispatchCheck(op, on.target), { ok: true });
  const meta = { family: 'paragraphs-insert', action: 'insert', anchorText: ANCHOR, paragraphs: op.paragraphs };
  const lowOff = pi.lower(op, off.target);
  assert.equal(lowOff.body, pi.commandBody(meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = pi.lower(op, on.target);
  assert.ok(lowOn.body.includes(pi.commandBody(meta)), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('doc.AddElement') && lowOn.body.indexOf('doc.AddElement') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
});

// ---- a fake Builder: the ORDER of the engine calls ----
function run(body, over = {}) {
  const log = []; let track = over.startTrack === true;
  const mkP = () => ({ AddText: t => log.push(`p.AddText(${t})`), GetRange: () => null, GetParaPr: () => null, SetStyle: () => {} });
  const els = [{ GetClassType: () => 'paragraph', GetText: () => ANCHOR + '\n' }, { GetClassType: () => 'paragraph', GetText: () => 'tail' }];
  const doc = { GetElementsCount: () => els.length, GetElement: i => els[i], AddElement: (i, p) => { log.push(`AddElement(${i},track=${track})`); els.splice(i, 0, { GetClassType: () => 'paragraph', GetText: () => '' }); },
    RemoveElement: () => log.push('RemoveElement'), GetStyle: () => null, IsTrackRevisions: () => track, SetTrackRevisions: v => { if (over.restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const api = { GetDocument: () => doc, CreateParagraph: mkP };
  const fn = vm.runInNewContext('(function(Api, window){' + body + '})', {});
  const out = fn(api, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
test('tracked body: track ON before the first AddElement, every paragraph inserted INSIDE the bracket, flag restored, receipt {ok:true}', () => {
  const op = opOf(STEP); const t = pi.resolve(primaryOf(BEFORE_TEXTS, tcOf(true, [])), STEP.selector).target;
  const r = run(pi.lower(op, t).body);
  assert.deepEqual(r.out, { ok: true });
  assert.deepEqual(r.log.filter(x => x.startsWith('AddElement')), ['AddElement(1,track=true)', 'AddElement(2,track=true)']);
  assert.equal(r.log[0], 'track=true'); assert.equal(r.log[r.log.length - 1], 'track=false'); assert.equal(r.track, false);
});
test('tracked body: a restore that did not take is a NAMED failure, never a silent leave-behind; a prior track-ON flag is restored to ON', () => {
  const op = opOf(STEP); const t = pi.resolve(primaryOf(BEFORE_TEXTS, tcOf(true, [])), STEP.selector).target;
  const bad = run(pi.lower(op, t).body, { startTrack: true, restoreFails: false });
  assert.deepEqual(bad.out, { ok: true }); assert.equal(bad.track, true, 'the document was ON before: restored ON');
  const r = run(pi.lower(op, t).body, { restoreFails: true });
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'track-restore-failed'); assert.equal(r.out.stage, 'TRACK_RESTORE');
});
test('bracket: an inner throw is a NAMED WRITE failure and the restore still runs', () => {
  const b = bracket.trackedBracketBody('throw new Error("boom");', { receiptOnUndefined: true, writeFailureReason: 'x-threw' });
  const r = run(b);
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'x-threw'); assert.equal(r.out.stage, 'WRITE'); assert.equal(r.log[r.log.length - 1], 'track=false');
});

// ---- verify ----
// hand-built blocks (the u5a/u2 convention: a resolvable change row is a block with runs + engineInternalId and a row whose value sits inside one of them)
const blk = (t, i) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `f${i}` } });
const UNPROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const verifyPrimary = (texts, changes, on = true) => ({ blocks: texts.map(blk), document: { trackChanges: { trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: changes.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })), TextRem: [] }, allChanges: changes }, protection: UNPROT, sections: [{ header: {}, footer: {} }] } });
const before = changes => ({ primary: verifyPrimary(BEFORE_TEXTS, changes) });
const after = changes => ({ primary: verifyPrimary(AFTER_TEXTS, changes) });
const NEWREV = [row('TextAdd', NEW1, 1, 'Me'), row('TextAdd', NEW2, 2, 'Me')];
test('verify (tracked): sequence + new revisions bound to the new paragraphs + the prior revision kept = ok, at L1 and L3', () => {
  const op = opOf(STEP);
  const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
  const l1 = pi.verifyPrimitive(op, b, a); const l3 = pi.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 2);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});
test('verify (tracked) NEG: no new revision (UNTRACKED silent write), a LOST prior revision, and an unbound new revision each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = pi.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
  const lost = pi.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
  const stray = pi.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, row('TextAdd', 'GH479U11.3a tail', 9, 'Me')]));
  assert.equal(stray.ok, false); assert.ok(stray.evidence.unboundNewRevisions >= 1 || stray.evidence.newRevisions >= 3, JSON.stringify(stray.evidence));
});
test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: verifyPrimary(BEFORE_TEXTS, [], false) }; const a = { primary: verifyPrimary(AFTER_TEXTS, [], false) };
  const l1 = pi.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true); assert.equal('tracked' in l1.evidence, false);
  assert.equal(pi.verifyPreservation(op, b, a).ok, true);
});
