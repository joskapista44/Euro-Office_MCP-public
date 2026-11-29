'use strict';
// GH #479 U10.10 step 2 (track mode OFF only): add / edit / delete footnote / endnote open on a document with pending revisions -- ONLY for the `document-has-pending-revisions`
// reason, past a dispatch-BEFORE target gate (the host of an add is the anchor's block; of an edit the NOTE; of a delete the NOTE and the body block holding its reference mark) --
// and carry the same in-session L3 re-proof as the other opened families.
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { PROPERTY_QUERY } = require('../../src/drivers/eurooffice/docx-driver.cjs');
const { normalizeInventory, trackedChangesListOf } = require('../../src/adapters/docx/inventory.cjs');
const M = require('../../src/adapters/docx/families/doc-level-revision-exemption.cjs');
const notes = require('../../src/adapters/docx/families/notes.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { taskHasPendingRevisionExemptStep } = require('../../src/server/docx-write-tools.cjs');

const PROT = { present: false, edit: null, enforcement: null, rawEdit: null };
const rev = (el, i = 0, type = 'TextAdd') => ({ type, author: 'A', date: 1000 + i, reviewedElement: el, value: `v${i}`, authorSeq: i });
const tcOf = (...els) => ({ trackModeOn: false, pendingRevisionCount: els.length, allChanges: els.map((e, i) => rev(e, i)) });
const NONE = { trackModeOn: false, pendingRevisionCount: 0, allChanges: [] };
const TRACK_ON = { trackModeOn: true, pendingRevisionCount: 0, allChanges: [] };

const INTENTS = ['add_footnote', 'add_endnote', 'edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote'];
test('the six note intents join the exempt (40 -> 46) and the target-gated (22 -> 28) lists; the predicate follows', () => {
  assert.deepEqual([...M.PENDING_REVISIONS_EXEMPT_NOTE_INTENTS].sort(), [...INTENTS].sort());
  for (const i of INTENTS) { assert.ok(M.PENDING_REVISIONS_EXEMPT_ALL_INTENTS.includes(i), i); assert.ok(M.PENDING_REVISIONS_TARGET_GATED_INTENTS.includes(i), i); assert.equal(M.isExemptNote({ intent: i }), true, i); }
  assert.equal(M.isExemptNote({ intent: 'rewrite_paragraph' }), false);
  assert.equal(M.isExemptNote({ intent: 'set_note_numbering' }), false, 'set_note_numbering (#481) stays out');
  assert.equal(M.isExemptNote(null), false);
  assert.equal(taskHasPendingRevisionExemptStep({ steps: [{ intent: 'delete_endnote' }] }), true);
  assert.equal(M.noteKeyOf({ kind: 'footnote', index: 2 }), 'footnote|2');
  assert.equal(M.noteKeyOf(null), null);
});

// ---- the driver capture (vm, fake Api) ---------------------------------------------------------------------------------------------------
const runQuery = Api => new vm.Script(`(function(Api){${PROPERTY_QUERY}})`).runInThisContext()(Api);
const notePara = (id, next = null, throwNext = false) => ({ GetClassType: () => 'paragraph', GetInternalId: () => id, GetText: () => '', GetNext: () => { if (throwNext) throw new Error('boom'); return next; } });
const fakeApi = (foot, end) => ({ GetDocument: () => ({
  GetElementsCount: () => 0, GetElement: () => null, GetAllBookmarksNames: () => [], GetFootnotesFirstParagraphs: () => foot, GetEndNotesFirstParagraphs: () => end, GetCurrentFootEndnote: () => null,
  GetAllTables: () => [], GetDefaultTextPr: () => null, GetSections: () => [], GetAllStyles: () => [],
}) });

test('driver capture (vm): the id of every paragraph of every note, the first and its GetNext() chain, by kind and index in the note list', () => {
  const r = runQuery(fakeApi([notePara('f1', notePara('f1b')), notePara('f2')], [notePara('e1')]));
  assert.equal(r.error, undefined, JSON.stringify(r));
  assert.deepEqual(r.document.noteContentIds, [
    { kind: 'footnote', index: 0, id: 'f1' }, { kind: 'footnote', index: 0, id: 'f1b' }, { kind: 'footnote', index: 1, id: 'f2' }, { kind: 'endnote', index: 0, id: 'e1' },
  ]);
});

test('driver capture (vm), NEG. CONTROLS: no notes -> an empty list; a chain that throws, a paragraph without an id, a runaway chain -> the field is ABSENT (complete or absent), the rest of the read survives', () => {
  assert.deepEqual(runQuery(fakeApi([], [])).document.noteContentIds, []);
  const thrower = runQuery(fakeApi([notePara('f1', null, true)], []));
  assert.equal(thrower.error, undefined, JSON.stringify(thrower));
  assert.equal('noteContentIds' in thrower.document, false, 'a GetNext that throws: the chain was not walked to its end');
  const noId = runQuery(fakeApi([{ GetNext: () => null, GetInternalId: () => { throw new Error('x'); } }], []));
  assert.equal('noteContentIds' in noId.document, false);
  const loop = notePara('L'); loop.GetNext = () => loop;
  assert.equal('noteContentIds' in runQuery(fakeApi([loop], [])).document, false, 'a chain that never ends is bounded and absent, not a partial list');
  const brokenList = runQuery({ GetDocument: () => ({ ...fakeApi([], []).GetDocument(), GetFootnotesFirstParagraphs: () => { throw new Error('boom'); } }) });
  assert.equal('noteContentIds' in brokenList.document, false);
  assert.ok(Array.isArray(runQuery(fakeApi([notePara('f1')], [])).document.topLevelIds), 'the other captures are untouched');
});

// ---- the locator --------------------------------------------------------------------------------------------------------------------------
const NOTE_IDS = [{ kind: 'footnote', index: 0, id: 'n10' }, { kind: 'footnote', index: 1, id: 'n20' }, { kind: 'endnote', index: 0, id: 'm10' }];
const TOP = [{ index: 0, id: 't1', classType: 'paragraph' }, { index: 1, id: 't2', classType: 'paragraph' }];
// Body one carries the first footnote's and the endnote's reference, Body two the second footnote's
const primaryFor = (tc, over = {}, paragraphs) => normalizeInventory({
  html: '<p>Body one</p><p>Body two</p>',
  document: {
    footnotes: ['fn one', 'fn two'], endnotes: ['en one'], inMainBody: true,
    footnoteChains: [{ paragraphs: ['fn one'], complete: true, stop: 'null' }, { paragraphs: ['fn two'], complete: true, stop: 'null' }], endnoteChains: [{ paragraphs: ['en one'], complete: true, stop: 'null' }],
    trackChanges: tc, protection: PROT, topLevelIds: TOP, tableCellIds: [], noteContentIds: NOTE_IDS, ...over,
  },
  paragraphs: paragraphs || [{ text: 'Body one', engineInternalId: 't1', noteRefs: { footnote: 1, endnote: 1 } }, { text: 'Body two', engineInternalId: 't2', noteRefs: { footnote: 1, endnote: 0 } }],
});
const changesOf = p => trackedChangesListOf(p.document, p.blocks).changes;

test('the inventory carries the note id list (null when unread)', () => {
  assert.equal(primaryFor(NONE).document.noteContentIds.length, 3);
  assert.equal(primaryFor(NONE, { noteContentIds: undefined }).document.noteContentIds, null);
  assert.equal(primaryFor(NONE, { noteContentIds: [{ kind: 'header', index: 0, id: 'x' }] }).document.noteContentIds, null, 'a malformed entry makes the whole list unread');
});

test('locator: a change in a note paragraph gets a `noteLocation` (kind + list index); the row\'s `object` stays null', () => {
  const ch = changesOf(primaryFor(tcOf('n10', 'n20', 'm10')));
  assert.deepEqual(ch.map(c => c.noteLocation), [{ kind: 'footnote', index: 0 }, { kind: 'footnote', index: 1 }, { kind: 'endnote', index: 0 }]);
  assert.ok(ch.every(c => c.object === null));
});

test('locator, NEG. CONTROLS: an unknown id, an id two notes carry, an id a header part ALSO carries, an unread list -> all stay UNPLACED, no noteLocation', () => {
  assert.equal(changesOf(primaryFor(tcOf('nowhere')))[0].noteLocation, undefined);
  assert.equal(changesOf(primaryFor(tcOf('d'), { noteContentIds: [{ kind: 'footnote', index: 0, id: 'd' }, { kind: 'footnote', index: 1, id: 'd' }] }))[0].noteLocation, undefined);
  const both = changesOf(primaryFor(tcOf('d'), { noteContentIds: [{ kind: 'footnote', index: 0, id: 'd' }], partContentIds: [{ part: 'header', section: 0, variant: 'default', id: 'd' }] }))[0];
  assert.equal(both.noteLocation, undefined); assert.equal(both.partLocation, undefined);
  assert.equal(changesOf(primaryFor(tcOf('n10'), { noteContentIds: undefined }))[0].noteLocation, undefined);
});

// ---- the gate -------------------------------------------------------------------------------------------------------------------------------
const opOf = step => { const p = planOperations({ steps: [step] }); assert.equal(p.ok, true, JSON.stringify(p)); return p.operations[0]; };
const STEP = {
  add_footnote: { intent: 'add_footnote', selector: { text: 'Body two' }, text: 'new note' },
  add_endnote: { intent: 'add_endnote', selector: { text: 'Body two' }, text: 'new note' },
  edit_footnote: { intent: 'edit_footnote', text: 'fn one', newText: 'fn one, revised' },
  edit_endnote: { intent: 'edit_endnote', text: 'en one', newText: 'en one, revised' },
  delete_footnote: { intent: 'delete_footnote', text: 'fn two' },
  delete_endnote: { intent: 'delete_endnote', text: 'en one' },
};
const classify = (intent, p) => docxAdapter.classifyOperation(p, opOf(STEP[intent]));

for (const intent of INTENTS) {
  test(`${intent}: a clean document reaches APPLY (control -- the fixture and the step shape are real); track ON still refuses document-track-changes-on-unsupported`, () => {
    assert.equal(classify(intent, primaryFor(NONE)).state, 'APPLY');
    const on = classify(intent, primaryFor(TRACK_ON));
    // GH #479 U11.3f opened add_footnote under track mode ON (its family decides, verify re-proves the write); the other five keep the refusal.
    if (intent === 'add_footnote') { assert.equal(on.state, 'APPLY', JSON.stringify(on.evidence)); return; }
    assert.equal(on.state, 'FAIL_CLOSED');
    assert.equal(on.evidence.reason, 'document-track-changes-on-unsupported');
  });
  test(`${intent}: pending changes shown to be elsewhere (ids that are in no host) reach APPLY at BOTH gate copies`, () => {
    const p = primaryFor(tcOf('x1', 'x2'));
    const r = classify(intent, p);
    assert.equal(r.state, 'APPLY', JSON.stringify(r.evidence));
    assert.equal(notes.classify(p, opOf(STEP[intent])).state, 'APPLY', 'the family copy');
  });
}

test('add_*: a pending change located IN the anchor block refuses target-in-pending-change; one in the OTHER block does not block', () => {
  for (const intent of ['add_footnote', 'add_endnote']) {
    const inHost = classify(intent, primaryFor({ ...tcOf('t2'), allChanges: [rev('t2', 0)] }));
    assert.equal(inHost.state, 'FAIL_CLOSED', intent);
    assert.equal(inHost.evidence.reason, 'target-in-pending-change');
    assert.equal(classify(intent, primaryFor(tcOf('t1'))).state, 'APPLY', `${intent}: the change sits in Body one, the anchor is Body two`);
  }
});

test('add_*: a change in a NOTE does not block an add (the new note is not the pending one); an unplaced change that names the HOST block\'s own id still refuses (unproven)', () => {
  assert.equal(classify('add_footnote', primaryFor(tcOf('n10'))).state, 'APPLY');
  const r = classify('add_footnote', primaryFor(tcOf('t2')));
  assert.ok(['target-in-pending-change', 'pending-revision-location-unproven'].includes(r.evidence.reason), JSON.stringify(r.evidence));
  assert.equal(classify('add_footnote', primaryFor(tcOf('x1'), { topLevelIds: undefined })).evidence.reason, 'pending-revision-location-unproven', 'unread top-level ids: fail-closed');
});

test('edit_*: a pending change inside THE note refuses target-in-pending-change, naming the note; one in ANOTHER note or in the body does not block', () => {
  const inNote = classify('edit_footnote', primaryFor(tcOf('n10')));
  assert.equal(inNote.state, 'FAIL_CLOSED');
  assert.equal(inNote.evidence.reason, 'target-in-pending-change');
  assert.deepEqual(inNote.evidence.noteLocation, { kind: 'footnote', index: 0 });
  assert.equal(classify('edit_footnote', primaryFor(tcOf('n20'))).state, 'APPLY', 'the other footnote');
  assert.equal(classify('edit_footnote', primaryFor(tcOf('m10'))).state, 'APPLY', 'the endnote');
  assert.equal(classify('edit_endnote', primaryFor(tcOf('m10'))).state, 'FAIL_CLOSED');
  assert.equal(classify('edit_footnote', primaryFor(tcOf('t1'))).state, 'APPLY', 'a change in the body (the reference block) does not matter to an edit: the body is not touched');
});

test('edit_*, fail-closed: unplaced changes cannot be shown outside the note when the note ids were not read, or carry no id at all', () => {
  assert.equal(classify('edit_footnote', primaryFor(tcOf('x1'), { noteContentIds: undefined })).evidence.reason, 'pending-revision-location-unproven');
  const noId = { trackModeOn: false, pendingRevisionCount: 1, allChanges: [{ ...rev(null, 0), reviewedElement: null }] };
  assert.equal(classify('edit_footnote', primaryFor(noId)).evidence.reason, 'pending-revision-location-unproven');
});

test('delete_*: a change inside THE note OR in the body block holding its reference mark refuses; the OTHER block / the other note does not', () => {
  // the 2nd footnote's reference lives in Body two (block 1); the endnote's in Body one (block 0)
  const noteHit = classify('delete_footnote', primaryFor(tcOf('n20')));
  assert.equal(noteHit.evidence.reason, 'target-in-pending-change');
  const refHit = classify('delete_footnote', primaryFor(tcOf('t2')));
  assert.ok(['target-in-pending-change', 'pending-revision-location-unproven'].includes(refHit.evidence.reason), JSON.stringify(refHit.evidence));
  assert.equal(classify('delete_footnote', primaryFor(tcOf('t1'))).state, 'APPLY', 'Body one is not the reference block of the 2nd footnote');
  assert.equal(classify('delete_footnote', primaryFor(tcOf('n10'))).state, 'APPLY', 'the OTHER footnote');
  const endRef = classify('delete_endnote', primaryFor(tcOf('t1')));
  assert.ok(['target-in-pending-change', 'pending-revision-location-unproven'].includes(endRef.evidence.reason), 'the endnote reference is in Body one');
  assert.equal(classify('delete_endnote', primaryFor(tcOf('t2'))).state, 'APPLY');
});

test('delete_*, fail-closed: a body whose reference counts cannot be read, or do not add up to the note list, has an UNKNOWN host block -> unproven, named', () => {
  const unreadable = primaryFor(tcOf('x1'), {}, [{ text: 'Body one', engineInternalId: 't1', noteRefs: 'UNOBSERVABLE:boom' }, { text: 'Body two', engineInternalId: 't2', noteRefs: { footnote: 1, endnote: 0 } }]);
  const r = notes.classify(unreadable, opOf(STEP.delete_footnote));
  assert.equal(r.state, 'FAIL_CLOSED');
  const gated = M.pendingRevisionTargetGate(primaryFor(tcOf('x1')), opOf(STEP.delete_footnote), null, [], ['footnote|1']);
  assert.equal(gated.evidence.reason, 'pending-revision-location-unproven');
  assert.match(gated.evidence.detail, /host block/);
  // NEG: no pending change -> a null host does not matter
  assert.equal(M.pendingRevisionTargetGate(primaryFor(NONE), opOf(STEP.delete_footnote), null, [], ['footnote|1']), null);
});

test('the family copy: the SAME refusals as the adapter-level gate, a SATISFIED retry writes nothing and needs no gate', () => {
  const p = primaryFor(tcOf('n10'));
  assert.equal(notes.classify(p, opOf(STEP.edit_footnote)).evidence.reason, 'target-in-pending-change');
  const already = primaryFor(tcOf('n10'), { footnotes: ['fn one, revised', 'fn two'], footnoteChains: [{ paragraphs: ['fn one, revised'], complete: true, stop: 'null' }, { paragraphs: ['fn two'], complete: true, stop: 'null' }] });
  assert.equal(notes.classify(already, opOf({ intent: 'edit_footnote', text: 'fn one, revised', newText: 'fn one, revised' })).state, 'SATISFIED');
});

// ---- the L3 re-proof ----------------------------------------------------------------------------------------------------------------
test('L3: the add intents now carry a preservation check (PRIMITIVE_INTEGRAL): a clean document passes it; a changed pending-revision set fails it', () => {
  for (const intent of ['add_footnote', 'add_endnote']) {
    const op = opOf(STEP[intent]);
    assert.equal(op.preservationMode, 'PRIMITIVE_INTEGRAL');
    const same = notes.verifyPreservation(op, { primary: primaryFor(NONE) }, { primary: primaryFor(NONE) });
    assert.equal(same.ok, true, `${intent}: a clean document sees no new failure`);
    const kept = notes.verifyPreservation(op, { primary: primaryFor(tcOf('x1', 'x2')) }, { primary: primaryFor(tcOf('x1', 'x2')) });
    assert.equal(kept.ok, true);
    assert.ok(kept.evidence.pendingRevisionPreservation, 'the receipt shows what the re-proof compared');
    const changed = notes.verifyPreservation(op, { primary: primaryFor(tcOf('x1', 'x2')) }, { primary: primaryFor(tcOf('x1', 'x2', 'x3')) });
    assert.equal(changed.ok, false, `${intent}: one more pending change after the write fails L3`);
    const unread = notes.verifyPreservation(op, { primary: primaryFor(tcOf('x1')) }, { primary: primaryFor(undefined) });
    assert.equal(unread.ok, true, 'an unreadable count is surfaced as unmeasured, never a silent pass or a false fail');
    assert.equal(unread.evidence.pendingRevisionPreservation.unmeasured, true);
  }
});

test('L3: an edit keeps its own preservation check and adds the pending-revision re-proof; a changed set fails even when the notes are otherwise fine', () => {
  const op = opOf(STEP.edit_footnote);
  const edited = over => primaryFor(over, { footnotes: ['fn one, revised', 'fn two'], footnoteChains: [{ paragraphs: ['fn one, revised'], complete: true, stop: 'null' }, { paragraphs: ['fn two'], complete: true, stop: 'null' }] });
  const ok = notes.verifyPreservation(op, { primary: primaryFor(tcOf('x1')) }, { primary: edited(tcOf('x1')) });
  assert.equal(ok.ok, true, JSON.stringify(ok.evidence));
  assert.ok(ok.evidence.pendingRevisionPreservation);
  assert.equal(notes.verifyPreservation(op, { primary: primaryFor(tcOf('x1')) }, { primary: edited(tcOf('x1', 'x2')) }).ok, false);
  // NEG: the family's own check still fails on a wrong body (not masked by the re-proof)
  const wrongOthers = primaryFor(tcOf('x1'), { footnotes: ['fn one, revised', 'fn two CHANGED'] });
  assert.equal(notes.verifyPreservation(op, { primary: primaryFor(tcOf('x1')) }, { primary: wrongOthers }).ok, false);
});
