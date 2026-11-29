'use strict';

/**
 * GH #479 U11.3f (parent #467, track mode ON, next REVERSIBLE family after U11.3a-e): add_footnote no longer refuses `document-track-changes-on-unsupported`; the family's OWN unchanged
 * command body (public API) runs inside the family-neutral tracked bracket (families/track-on-bracket.cjs), and verify re-proves the write (new revisions bound to the anchor's block OR to the
 * NEW note itself, no before-state revision lost). Offline gate: the decision, the tag, the body shape (fake Builder: the order of the engine calls), and the verify shapes. The LIVE decides
 * whether the engine does what U11.1b measured (reject_all == before, accept_all == the track-OFF write) -- nothing here claims it.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const notes = require('../../src/adapters/docx/families/notes.cjs');
const bracket = require('../../src/adapters/docx/families/track-on-bracket.cjs');

const ANCHOR = 'GH479U11.3f anchor';
const NOTE = 'GH479U11.3f note text';
const row = (type, value, i, author = 'A') => ({ type, author, date: 1000 + i, reviewedElement: `e${i}`, value, authorSeq: i });
const tcOf = (on, changes) => ({ trackModeOn: on, pendingRevisionCount: changes.length, allChanges: changes });
const primaryOf = (tc, { footnotes = [], refs = 0 } = {}) => normalizeInventory({
  paragraphs: [{ text: ANCHOR, sectionIndex: 0, noteRefs: { footnote: refs, endnote: 0 } }, { text: 'GH479U11.3f tail', sectionIndex: 0, noteRefs: { footnote: 0, endnote: 0 } }],
  html: `<p>${ANCHOR}</p><p>GH479U11.3f tail</p>`,
  document: { shapes: [], charts: [], images: [], sections: [{ index: 0 }], trackChanges: tc, footnotes, endnotes: [], inMainBody: true },
});
const STEP = { intent: 'add_footnote', selector: { text: ANCHOR }, text: NOTE };
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const PRIOR = row('TextAdd', 'GH479U11.3f tail', 0, 'Other');

test('classify: add_footnote under track mode ON reaches APPLY (adapter gate AND the family copy), with and without prior revisions in another block', () => {
  const op = opOf(STEP);
  for (const tc of [tcOf(true, []), tcOf(true, [PRIOR])]) {
    const p = primaryOf(tc);
    assert.equal(docxAdapter.classifyOperation(p, op).state, 'APPLY', JSON.stringify(docxAdapter.classifyOperation(p, op).evidence));
    assert.equal(notes.classify(p, op).state, 'APPLY', JSON.stringify(notes.classify(p, op).evidence));
  }
});
test('NEG: an unreadable revision state and add_endnote keep refusing under track mode ON', () => {
  const op = opOf(STEP);
  const bad = primaryOf({ trackModeOn: 'yes', pendingRevisionCount: 0 });
  const r2 = docxAdapter.classifyOperation(bad, op);
  assert.equal(r2.state, 'FAIL_CLOSED'); assert.equal(r2.evidence.reason, 'revision-state-unobservable');
  const on = primaryOf(tcOf(true, []));
  const f0 = notes.classify(bad, op);
  assert.equal(f0.state, 'FAIL_CLOSED'); assert.equal(f0.evidence.reason, 'revision-state-unobservable');
  for (const step of [{ intent: 'add_endnote', selector: { text: ANCHOR }, text: NOTE }]) {
    const r = docxAdapter.classifyOperation(on, opOf(step));
    assert.equal(r.state, 'FAIL_CLOSED', step.intent); assert.equal(r.evidence.reason, 'document-track-changes-on-unsupported', step.intent);
    const f = notes.classify(on, opOf(step));
    assert.equal(f.state, 'FAIL_CLOSED', `${step.intent} family copy`); assert.equal(f.evidence.reason, 'document-track-changes-on-unsupported');
  }
});
test('resolve tags the target ONLY under track mode ON (and only for add_footnote); lower() brackets exactly then, and the untracked body is byte-identical to today\'s', () => {
  const on = notes.resolve(primaryOf(tcOf(true, [])), STEP.selector, { operation: opOf(STEP) });
  const off = notes.resolve(primaryOf(tcOf(false, [])), STEP.selector, { operation: opOf(STEP) });
  assert.equal(on.ok, true, JSON.stringify(on)); assert.equal(on.target.__trackedWrite, true); assert.equal('__trackedWrite' in off.target, false);
  const endnoteOn = notes.resolve(primaryOf(tcOf(true, [])), STEP.selector, { operation: opOf({ intent: 'add_endnote', selector: { text: ANCHOR }, text: NOTE }) });
  assert.equal('__trackedWrite' in endnoteOn.target, false);
  const op = opOf(STEP);
  assert.deepEqual(notes.preDispatchCheck(op, on.target), { ok: true });
  const meta = { family: 'notes', action: 'note', kind: 'footnote', targetText: ANCHOR, text: NOTE };
  const lowOff = notes.lower(op, off.target);
  assert.equal(lowOff.body, notes.commandBody(meta)); assert.equal(lowOff.meta.tracked, undefined);
  const lowOn = notes.lower(op, on.target);
  assert.ok(lowOn.body.includes(notes.commandBody(meta)), 'the family\'s own body runs UNCHANGED inside the bracket');
  assert.equal(lowOn.meta.tracked, true); assert.equal(lowOn.meta.sessionAuthor, true);
  assert.ok(lowOn.body.indexOf('SetTrackRevisions(true)') < lowOn.body.indexOf('doc.AddFootnote') && lowOn.body.indexOf('doc.AddFootnote') < lowOn.body.indexOf('SetTrackRevisions(wasTrackOn)'));
  new vm.Script(`(async function(){${lowOn.body}})`);
});

// ---- a fake Builder: the ORDER of the engine calls ----
function run(body, over = {}) {
  const log = []; let track = over.startTrack === true;
  const noteP = { AddText: t => log.push(`note.AddText(${t},track=${track})`) };
  const range = { GetText: () => ANCHOR, Select: () => log.push('Select') };
  const doc = { GetCurrentFootEndnote: () => null, AddFootnote: () => { log.push(`AddFootnote(track=${track})`); return { GetElement: () => noteP }; }, AddEndnote: () => null, MoveCursorToStart: () => log.push('MoveCursorToStart'),
    IsTrackRevisions: () => track, SetTrackRevisions: v => { if (over.restoreFails && v === false) return; log.push(`track=${v}`); track = v; } };
  const api = { GetDocument: () => doc };
  const fn = vm.runInNewContext('(function(Api, window, unitRangeOf){' + body + '})', {});
  const out = fn(api, {}, () => range);
  return { out: out === undefined ? undefined : JSON.parse(JSON.stringify(out)), log, track };
}
test('tracked body: track ON before the note exists, the note text written INSIDE the bracket, cursor returned to the body, flag restored, receipt {ok:true}', () => {
  const op = opOf(STEP); const t = notes.resolve(primaryOf(tcOf(true, [])), STEP.selector, { operation: op }).target;
  // the family body reads the lookup helper from the shared EXACT_PARAGRAPH_LOOKUP prelude; a stub of its entry point keeps this a pure order check
  const body = notes.lower(op, t).body.replace(/const target = unitRangeOf\([^;]*;/, 'const target = __unit();');
  const log = []; let track = false;
  const noteP = { AddText: x => log.push(`note.AddText(${x},track=${track})`) };
  const doc = { GetCurrentFootEndnote: () => null, AddFootnote: () => { log.push(`AddFootnote(track=${track})`); return { GetElement: () => noteP }; }, MoveCursorToStart: () => log.push('MoveCursorToStart'),
    IsTrackRevisions: () => track, SetTrackRevisions: v => { log.push(`track=${v}`); track = v; } };
  const fn = vm.runInNewContext('(function(Api, window, __unit){' + body.replace(/function unitRangeOf[\s\S]*?\n  \}\n/, '') + '})', {});
  const out = fn({ GetDocument: () => doc }, {}, () => ({ GetText: () => ANCHOR, Select: () => log.push('Select') }));
  assert.deepEqual(JSON.parse(JSON.stringify(out)), { ok: true });
  assert.equal(log[0], 'track=true');
  assert.ok(log.indexOf('AddFootnote(track=true)') > 0 && log.indexOf(`note.AddText(${NOTE},track=true)`) > log.indexOf('AddFootnote(track=true)'));
  assert.ok(log.indexOf('MoveCursorToStart') > log.indexOf(`note.AddText(${NOTE},track=true)`));
  assert.equal(log[log.length - 1], 'track=false'); assert.equal(track, false);
});
test('bracket: a restore that did not take is a NAMED failure; an inner throw is a NAMED WRITE failure and the restore still runs', () => {
  const r = run(bracket.trackedBracketBody('return;', { receiptOnUndefined: true }), { restoreFails: true });
  assert.equal(r.out.ok, false); assert.equal(r.out.reason, 'track-restore-failed'); assert.equal(r.out.stage, 'TRACK_RESTORE');
  const b = run(bracket.trackedBracketBody('throw new Error("boom");', { receiptOnUndefined: true, writeFailureReason: 'x-threw' }));
  assert.equal(b.out.ok, false); assert.equal(b.out.reason, 'x-threw'); assert.equal(b.out.stage, 'WRITE'); assert.equal(b.log[b.log.length - 1], 'track=false');
});

// ---- verify ----
const blk = (t, i, refs) => ({ kind: 'paragraph', text: t, runs: [{ text: t, start: 0, end: t.length, format: {} }], engineInternalId: `P${i}`, locator: { fingerprint: `f${i}` }, noteRefs: { footnote: refs, endnote: 0 } });
const UNPROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const verifyPrimary = (changes, { footnotes, refs, on = true, noteIds }) => ({ blocks: [blk(ANCHOR, 0, refs), blk('GH479U11.3f tail', 1, 0)], document: { ...(noteIds ? { noteContentIds: noteIds } : {}), trackChanges: { trackModeOn: on, pendingRevisionCount: changes.length, textChanges: { TextAdd: changes.filter(e => e.type === 'TextAdd').map(e => ({ author: e.author, text: e.value })), TextRem: [] }, allChanges: changes }, protection: UNPROT, sections: [{ header: {}, footer: {} }], footnotes, endnotes: [], inMainBody: true } });
const before = (changes, on = true) => ({ primary: verifyPrimary(changes, { footnotes: [], refs: 0, on }) });
const after = (changes, on = true) => ({ primary: verifyPrimary(changes, { footnotes: [NOTE], refs: 1, on }) });
const refRev = row('TextAdd', ANCHOR, 1, 'Me');            // the reference mark's insertion, located in the anchor's block
const noteRev = row('TextAdd', NOTE, 2, 'Me');   // located by inventory.cjs through document.noteContentIds (reviewedElement id e2), never by a field of the row itself
test('verify (tracked): count + reference + new revisions bound (body block AND the new note) + prior kept = ok at L1/L3 -- note revisions bind to the write\'s OWN note by text', () => {
  const op = opOf(STEP);
  const a = after([refRev]); const b = before([]);
  const l1 = notes.verifyPrimitive(op, b, a);
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal(l1.evidence.tracked, true); assert.equal(l1.evidence.lostRevisions, 0);
  assert.equal(notes.verifyPreservation(op, b, a).ok, true);
  // a revision the engine wrote inside the NEW note is bound only when the fresh note-list entry at its index carries the write's note text
  const withNote = { primary: verifyPrimary([refRev, noteRev], { footnotes: [NOTE], refs: 1, noteIds: [{ kind: 'footnote', index: 0, id: 'e2' }] }) };
  const t = notes.verifyPrimitive(op, b, withNote);
  assert.equal(t.ok, true, JSON.stringify(t)); assert.equal(t.evidence.newRevisions, 2); assert.equal(t.evidence.unboundNewRevisions, 0);
});
test('bracket: a note-located revision binds ONLY to the write\'s own note (text match at its index); another note\'s revision and no allowNotes stay unbound', () => {
  const b = before([]);
  const mk = (idx, footnotes) => ({ primary: verifyPrimary([noteRev], { footnotes, refs: 1, noteIds: [{ kind: 'footnote', index: idx, id: 'e2' }] }) });
  const own = bracket.newRevisionsBoundToTargets(b, mk(0, [NOTE]), ['no-host-text'], { allowNotes: [{ kind: 'footnote', text: NOTE }] });
  assert.equal(own.ok, true, JSON.stringify(own)); assert.equal(own.evidence.unboundNewRevisions, 0);
  const other = bracket.newRevisionsBoundToTargets(b, mk(1, ['someone elses note', 'a different note']), ['no-host-text'], { allowNotes: [{ kind: 'footnote', text: NOTE }] });
  assert.equal(other.ok, false); assert.equal(other.evidence.unboundNewRevisions, 1);
  const none = bracket.newRevisionsBoundToTargets(b, mk(0, [NOTE]), ['no-host-text']);
  assert.equal(none.ok, false); assert.equal(none.evidence.unboundNewRevisions, 1);
  const wrongKind = bracket.newRevisionsBoundToTargets(b, mk(0, [NOTE]), ['no-host-text'], { allowNotes: [{ kind: 'endnote', text: NOTE }] });
  assert.equal(wrongKind.ok, false);
});
test('verify (tracked) NEG: no new revision (UNTRACKED silent write), a LOST prior revision each fail, named', () => {
  const op = opOf(STEP);
  const none = notes.verifyPrimitive(op, before([]), after([]));
  assert.equal(none.ok, false); assert.equal(none.evidence.newRevisions, 0);
  const lost = notes.verifyPreservation(op, before([PRIOR]), after([refRev]));
  assert.equal(lost.ok, false); assert.equal(lost.evidence.lostRevisions, 1); assert.equal(lost.evidence.priorRevisionsKept, false);
});
test('verify (untracked) is unchanged: a track-OFF write with no revisions is ok and no tracked fields appear', () => {
  const op = opOf(STEP);
  const l1 = notes.verifyPrimitive(op, before([], false), after([], false));
  assert.equal(l1.ok, true, JSON.stringify(l1)); assert.equal('tracked' in l1.evidence, false);
  assert.equal(notes.verifyPreservation(op, before([], false), after([], false)).ok, true);
});
