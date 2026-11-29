'use strict';

/**
 * GH #479 U11.3d (parent #467, track mode ON, opening #4 of the 9 REVERSIBLE families): remove_list no longer refuses `document-track-changes-on-unsupported`; the family's OWN unchanged command body
 * (the Bridge numbering removal the driver prepends __eoB18Remove for) runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (the list state as before,
 * new revisions bound to the target paragraph, no before-state revision lost). Offline gate: the decision, the tag, the body shape (fake Builder + fake Bridge client: the ORDER of the calls), and the verify shapes.
 * The LIVE decides whether the engine does what U11.1b measured (reject_all == before, accept_all == the track-OFF write). The other five list intents keep refusing (they write UNTRACKED under track mode).
 * FIRST STEP (the card's own instruction): the body adds NO internal-model token -- the guard (direct-internal-guard.test.cjs) is green with this patch.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const list = require('../../src/adapters/docx/families/list.cjs');

const UNPROTECTED = { present: false, edit: null, enforcement: null, rawEdit: null };
const BULLET = Object.freeze(Array(9).fill(5));
const TARGET = 'GH479U11.3d remove target';
const OTHER = 'GH479U11.3d other paragraph';
const listedBlock = (text, level = 0, id = 'P1') => ({ kind: 'list', ordered: false, items: [{ text, engineInternalId: id, format: {}, numbering: { present: true, level, numId: 'n1', levelFormats: BULLET } }] });
const plainBlock = (text, id) => ({ kind: 'paragraph', text, engineInternalId: id, locator: { fingerprint: `f-${id}` }, format: {}, numbering: { present: false } });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: changes.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })), TextRem: [] }, allChanges: changes });
const primaryOf = (blocks, tc) => ({ blocks, document: { trackChanges: tc, protection: UNPROTECTED, topLevelIds: blocks.map((b, i) => ({ index: i, id: (b.items ? b.items[0].engineInternalId : b.engineInternalId), classType: 'paragraph' })) }, internalGate: { numberingRemoveBridge: true } });
const chg = (type, author, reviewedElement, i, value = 'v') => ({ type, author, date: 1000 + i, reviewedElement, value, authorSeq: i });
const PRIOR = chg('TextAdd', 'Other', 'PO', 0, OTHER);
const NEWREV = [chg('ParaPr', 'Me', 'P1', 1)];
const STEP = { intent: 'remove_list', selector: { text: TARGET } };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const BEFORE_BLOCKS = [plainBlock(OTHER, 'PO'), listedBlock(TARGET)];
const AFTER_BLOCKS = [plainBlock(OTHER, 'PO'), plainBlock(TARGET, 'P1')];

test('classify: remove_list under track mode ON reaches APPLY (adapter gate AND the family copy), with and without a prior revision elsewhere', () => {
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) {
    const p = primaryOf(BEFORE_BLOCKS, tc);
    const r = docxAdapter.classifyOperation(p, opOf(STEP));
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
    assert.equal(list.classify(p, opOf(STEP)).state, 'APPLY');
  }
});
test('NEG: the other five list intents and an unreadable revision state keep refusing under track mode ON', () => {
  const p = primaryOf([listedBlock(TARGET, 0)], tcOf(true, []));
  const others = [
    { intent: 'apply_list', selector: { text: OTHER }, type: 'bullet' }, { intent: 'set_list_level', selector: { text: TARGET }, level: 1 }, { intent: 'set_list_type', selector: { text: TARGET }, type: 'numbered' },
    { intent: 'indent_list_item', selector: { text: TARGET } }, { intent: 'outdent_list_item', selector: { text: TARGET } },
  ];
  for (const step of others) {
    const pl = planOperations({ steps: [step] }); if (!pl.ok) continue;
    const r = docxAdapter.classifyOperation(step.intent === 'apply_list' ? primaryOf([plainBlock(OTHER, 'PO')], tcOf(true, [])) : p, pl.operations[0]);
    assert.equal(r.state, 'FAIL_CLOSED', step.intent); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported', step.intent);
  }
  const bad = primaryOf(BEFORE_BLOCKS, { trackModeOn: 'yes', pendingRevisionCount: 0 });
  assert.equal(docxAdapter.classifyOperation(bad, opOf(STEP)).state, 'FAIL_CLOSED');
  assert.equal(list.classify(bad, opOf(STEP)).state, 'FAIL_CLOSED');
});
test('resolve tags the target ONLY under track mode ON and ONLY for remove_list; lower() brackets exactly then and keeps the Bridge flag; the untracked body is byte-identical to today\'s', () => {
  const op = opOf(STEP);
  const on = list.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), STEP.selector, { operation: op }); const off = list.resolve(primaryOf(BEFORE_BLOCKS, tcOf(false, [])), STEP.selector, { operation: op });
  assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  assert.deepEqual(list.preDispatchCheck(op, on.target), { ok: true });
  const lowOff = list.lower(op, off.target);
  assert.equal(lowOff.body, list.commandBody(lowOff.meta)); assert.equal(lowOff.meta.tracked, undefined); assert.equal(lowOff.meta.bridgeNumberingRemove, true);
  const lowOn = list.lower(op, on.target);
  assert.ok(lowOn.body.includes(list.commandBody({ ...lowOn.meta, tracked: undefined, sessionAuthor: undefined })), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true); assert.equal(lowOn.meta.bridgeNumberingRemove, true, 'the driver still prepends the Bridge client');
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('__eoB18Remove(') && lowOn.body.indexOf('__eoB18Remove(') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
  // another list intent never gets the tag, even under track mode ON
  const apply = opOf({ intent: 'apply_list', selector: { text: OTHER }, type: 'bullet' });
  assert.equal('__trackedWrite' in list.resolve(primaryOf([plainBlock(OTHER, 'PO')], tcOf(true, [])), { text: OTHER }, { operation: apply }).target, false);
});

// ---- fake Builder + fake Bridge client: the ORDER of the calls ----
function run(body, over = {}) {
  const log = []; let track = over.startTrack === true;
  const para = t => ({ GetClassType: () => 'paragraph', GetText: () => t, GetNumbering: () => ({ GetLevelIndex: () => 0 }) });
  const els = [para(OTHER), para(TARGET)];
  const doc = { GetElementsCount: () => els.length, GetElement: i => els[i], IsTrackRevisions: () => track, SetTrackRevisions: v => { if (over.restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const sandbox = { __eoB18Remove: (text, level) => { log.push(`Bridge.remove(${text},${level},track=${track})`); return over.bridgeRefuses ? { ok: false, stage: 'bridge-refused', mutation: 'NONE' } : { ok: true, mutation: 'DONE' }; } };
  const fn = vm.runInNewContext('(function(Api, window){' + body + '})', sandbox);
  const out = fn({ GetDocument: () => doc }, {});
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
const lowered = () => { const op = opOf(STEP); const t = list.resolve(primaryOf(BEFORE_BLOCKS, tcOf(true, [])), STEP.selector, { operation: op }).target; return list.lower(op, t); };
test('tracked body: track ON before the Bridge removal, the removal runs INSIDE the bracket, the flag is restored, the Bridge receipt is kept', () => {
  const r = run(lowered().body);
  assert.deepEqual(r.out, { ok: true, mutation: 'DONE' });
  assert.deepEqual(r.log.filter(x => x.startsWith('Bridge')), [`Bridge.remove(${TARGET},0,track=true)`]);
  assert.equal(r.log[0], 'track=true'); assert.equal(r.log[r.log.length - 1], 'track=false'); assert.equal(r.track, false);
});
test('tracked body: a Bridge refusal is the family\'s own receipt with the flag still restored; a restore that did not take is a NAMED failure; a prior track-ON flag is restored to ON', () => {
  const refused = run(lowered().body, { bridgeRefuses: true });
  assert.equal(refused.out.ok, false); assert.equal(refused.out.stage, 'bridge-refused'); assert.equal(refused.log[refused.log.length - 1], 'track=false');
  const r = run(lowered().body, { restoreFails: true });
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'track-restore-failed'); assert.equal(r.out.stage, 'TRACK_RESTORE');
  const on = run(lowered().body, { startTrack: true });
  assert.equal(on.out.ok, true); assert.equal(on.track, true);
});

// ---- verify ----
const before = changes => ({ primary: primaryOf(BEFORE_BLOCKS, tcOf(true, changes)) });
const after = (changes, blocks = AFTER_BLOCKS) => ({ primary: primaryOf(blocks, tcOf(true, changes)) });
test('verify (tracked): the target is a normal paragraph + a new revision bound to it + the prior revision kept = ok, at L1 and L3', () => {
  const op = opOf(STEP); const b = before([PRIOR]); const a = after([PRIOR, ...NEWREV]);
  const l1 = list.verifyPrimitive(op, b, a); const l3 = list.verifyPreservation(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.lostRevisions, 0); assert.equal(l1.evidence.newRevisions, 1); assert.equal(l1.evidence.stateOk, true);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal(l3.evidence.priorRevisionsKept, true);
});
test('verify (tracked) NEG: no new revision (an UNTRACKED silent write), a LOST prior revision, a revision outside the target, an unlocated revision, and a list that was not removed each fail, named', () => {
  const op = opOf(STEP); const b = before([PRIOR]);
  const none = list.verifyPrimitive(op, b, after([PRIOR]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0); assert.equal(none.evidence.stateOk, true, 'the state alone is fine -- the missing revision is what fails');
  const lost = list.verifyPreservation(op, b, after([...NEWREV]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
  const stray = list.verifyPrimitive(op, b, after([PRIOR, ...NEWREV, chg('ParaPr', 'Me', 'PO', 9)]));
  assert.equal(stray.ok, false); assert.ok(stray.evidence.unboundNewRevisions >= 1, JSON.stringify(stray.evidence));
  const unloc = list.verifyPrimitive(op, b, after([PRIOR, chg('ParaPr', 'Me', 'nowhere', 1)]));
  assert.equal(unloc.ok, false); assert.ok(Array.isArray(unloc.evidence.unboundDetail) && unloc.evidence.unboundDetail[0].located === false);
  const notRemoved = list.verifyPrimitive(op, b, after([PRIOR, ...NEWREV], BEFORE_BLOCKS));
  assert.equal(notRemoved.ok, false); assert.equal(notRemoved.evidence.stateOk, false, 'the target is still a list item');
});
test('verify (untracked) is unchanged: a track-OFF removal with an identical revision set is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const b = { primary: primaryOf(BEFORE_BLOCKS, tcOf(false, [])) }; const a = { primary: primaryOf(AFTER_BLOCKS, tcOf(false, [])) };
  const l1 = list.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  const l3 = list.verifyPreservation(op, b, a);
  assert.equal(l3.ok, true, JSON.stringify(l3)); assert.equal('tracked' in l3.evidence, false);
});
