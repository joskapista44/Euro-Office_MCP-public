'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const { withSession } = require('../../src/core/session/lifecycle.cjs');
const { createExecutor } = require('../../src/core/execution/executor.cjs');
const { OPERATION_STATUS } = require('../../src/core/execution/result.cjs');
const { docxAdapter, planOperations } = require('../../src/adapters/docx/adapter.cjs');
const notes = require('../../src/adapters/docx/families/notes.cjs');
const { createStore, createFakeDocxDriver } = require('../fakes/fake-docx-driver.cjs');

/**
 * GH #377 U2b offline acceptance: edit_footnote / edit_endnote / delete_footnote / delete_endnote
 * (modelled on gh376-docx-edit-delete-comment.test.cjs -- the same content-identified, non-selector
 * shape). RELEASED since U3 (on both WRITE allowlists, RELEASE-ACCEPTANCE harness
 * docx-edit-delete-note-product.live.cjs LIVE PASS 12/12) -- these tests still call the adapter
 * directly, as comments.cjs's edit/delete did after their own release (gh376-docx-edit-delete-comment.test.cjs).
 *
 * Identification is the note's FIRST-paragraph text against GetFootnotesFirstParagraphs()/
 * GetEndNotesFirstParagraphs() (read_notes' own identity space), shared by edit and delete. The
 * note(list index) <-> reference(body-order index) mapping is re-verified live before every DELETE
 * write ONLY (notes.cjs module doc) -- CORRECTED (GH #377 U2c LIVE r2, internal tracker): it used to
 * gate edit too, which made edit fail on almost any real document (a single unreadable paragraph or
 * a table-anchored note of this kind, anywhere, elsewhere in the document, poisoned the WHOLE check).
 * EDIT never consults the map at all -- it identifies by list text + chain only, by VALUE, never by
 * body-order position. DELETE's measured in-session staleness (the list entry itself does not
 * shrink until a save+reopen; only the body's styled-reference COUNT moves) is modelled in the fake
 * driver's own applyDeleteNote -- L1/L2 here therefore never assert on the note LIST shrinking for
 * delete, only on the reference-count signal the probe measured to move.
 */

const base = () => [{ text: 'Body heading', level: 1, props: {} }, { text: 'Body first.', props: {} }, { text: 'Body second.', props: {} }];
const withNote = (kind, text, onText = 'Body first.') =>
  createStore(base().map(p => (p.text === onText ? { ...p, refs: { footnote: 0, endnote: 0, [kind]: 1 } } : p)), { doc: { [`${kind}s`]: [text] } });
const withTwoNotes = (kind, textA, textB) =>
  createStore(base().map(p => (['Body first.', 'Body second.'].includes(p.text) ? { ...p, refs: { footnote: 0, endnote: 0, [kind]: 1 } } : p)), { doc: { [`${kind}s`]: [textA, textB] } });
const withDoc = extra => createStore(base(), { doc: extra });

async function run(s, t, script = {}) {
  let n = 0;
  const driver = createFakeDocxDriver(s, script);
  const options = { driver, fileId: 'd', now: () => (n += 1), ready: { wait: async () => {} }, persistence: { wait: async () => {} } };
  const result = await withSession(options, docxAdapter, createExecutor(t));
  if (result.execution.operationAccounting) assert.equal(result.execution.operationAccounting.balanced, true);
  return { result, driver, m: result.metrics, x: result.execution };
}
const task = (...steps) => ({ id: 'g377', steps });
const ef = (text, newText, extra = {}) => ({ intent: 'edit_footnote', text, newText, ...extra });
const ee = (text, newText, extra = {}) => ({ intent: 'edit_endnote', text, newText, ...extra });
const df = (text, extra = {}) => ({ intent: 'delete_footnote', text, ...extra });
const de = (text, extra = {}) => ({ intent: 'delete_endnote', text, ...extra });
const status = (x, i = 0) => x.appliedOperations[i].status;
const ev = (x, i = 0) => JSON.stringify(x.appliedOperations[i].evidence);
const refOf = (s, text, kind) => s.durable.find(p => p.text === text).refs[kind];

// ---- edit_footnote / edit_endnote ------------------------------------------------------------------

for (const [edit, kind] of [[ef, 'footnote'], [ee, 'endnote']]) {
  test(`EDIT ${kind}: FIRST applies (APPLIED, 1 write, L1/L2/L3 PASS), the OTHER note and the body are untouched; the SAME newText again is SATISFIED with ZERO writes`, async () => {
    const s = withTwoNotes(kind, 'first note', 'second note');
    const first = await run(s, task(edit('first note', 'first note, revised')));
    assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.appliedOperations.map(e => [e.status, e.evidence])));
    assert.equal(status(first.x), OPERATION_STATUS.APPLIED, ev(first.x));
    assert.deepEqual([first.m.writes, first.m.commands], [1, 1]);
    assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
    assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
    assert.equal(first.x.wholeTaskVerification.verdict, 'PASS');
    assert.deepEqual(s.durableDoc[`${kind}s`], ['first note, revised', 'second note']);
    assert.equal(refOf(s, 'Body first.', kind), 1, 'the reference count is unchanged by an edit');
    const second = await run(s, task(edit('first note, revised', 'first note, revised')));
    assert.equal(second.result.ok, true);
    assert.equal(status(second.x), OPERATION_STATUS.SATISFIED);
    assert.deepEqual([second.m.writes, second.m.commands, second.driver.calls.forceSave], [0, 0, 0]);
  });

  test(`EDIT ${kind} FAIL-CLOSED: not-found is NEVER SATISFIED (a content-identifier cannot tell "already done" from "wrong target") -- 0 writes, named`, async () => {
    const s = withNote(kind, 'existing');
    const r = await run(s, task(edit('Nope', 'changed')));
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.notEqual(status(r.x), OPERATION_STATUS.SATISFIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), /docx-note-target-not-found/);
  });

  test(`EDIT ${kind} FAIL-CLOSED: two notes with the same first-paragraph text -- ambiguous, 0 writes`, async () => {
    const s = withTwoNotes(kind, 'same', 'same');
    const r = await run(s, task(edit('same', 'changed')));
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), /docx-note-ambiguous/);
  });

  test(`EDIT ${kind}: CORRECTED (GH #377 U2c LIVE r2) -- a BROKEN reference-map precondition elsewhere (a listed note with no styled reference anywhere, which would refuse DELETE) does NOT block EDIT: edit never consults the map at all, only list-identification + chain`, async () => {
    const s = withDoc({ [`${kind}s`]: ['stray'] });
    const r = await run(s, task(edit('stray', 'changed')));
    assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
    assert.equal(r.m.writes, 1);
    assert.deepEqual(s.durableDoc[`${kind}s`], ['changed']);
  });

  test(`EDIT ${kind} FAIL-CLOSED: the note list is unreadable -- refused, named, 0 writes`, async () => {
    const s = withNote(kind, 'n');
    const r = await run(s, task(edit('n', 'changed')), { docUnreadable: true });
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), new RegExp(`${kind}s-unreadable`));
  });

  test(`EDIT ${kind} FAULT at L1: the command silently does nothing -- never APPLIED, the list is unchanged`, async () => {
    const s = withNote(kind, 'n');
    const r = await run(s, task(edit('n', 'changed')), { fault: 'ignore' });
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.x.primitiveVerification[0].verdict, 'FAIL');
    assert.deepEqual(s.durableDoc[`${kind}s`], ['n']);
  });

  test(`EDIT ${kind} FAULT at L3: the command also edits the OTHER note -- NOT APPLIED (preservation FAIL)`, async () => {
    const s = withTwoNotes(kind, 'first', 'second');
    const r = await run(s, task(edit('first', 'changed')), { fault: 'note-edit-other-changed' });
    assert.equal(r.x.primitiveVerification[0].verdict, 'PASS', 'the edit itself happened');
    assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', ev(r.x));
  });

  test(`EDIT ${kind} FAULT at L3: the command also touches the main body text -- NOT APPLIED (preservation FAIL)`, async () => {
    const s = withNote(kind, 'n');
    const r = await run(s, task(edit('n', 'changed')), { fault: 'note-edit-change-body' });
    assert.equal(r.x.primitiveVerification[0].verdict, 'PASS');
    assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', ev(r.x));
  });
}

test('EDIT PLAN refusals: unknown field, missing text, blank text/newText -- before any dispatch', () => {
  const bad = [
    { ...ef('a', 'b'), selector: { text: 'x' } }, { ...ef('a', 'b'), id: 's0', resolved: true, extra: 1 },
    { intent: 'edit_footnote', newText: 'b' }, // missing `text` (identification) -- unaffected by the newText/newLines restructure
    ef('', 'b'), ef('a', ''), ef('  ', 'b'), ef('a', '   '), ee('', 'b'),
  ];
  for (const step of bad) assert.equal(planOperations(task(step)).ok, false, JSON.stringify(step));
  assert.equal(planOperations(task(ef('a', 'b'))).ok, true);
  // GH #482 U3 v2 (point 3): `text` present, NEITHER newText nor newLines -- plan()
  // now ACCEPTS this (the exclusivity decision moved to classify(), see docx-gh482-notes-newlines-
  // draft.test.cjs for the classify()-level refusal, named docx-note-edit-text-and-lines-exclusive).
  assert.equal(planOperations(task({ intent: 'edit_footnote', text: 'a' })).ok, true);
});

test('EDIT negative controls (direct state function): an unobservable chain refuses BEFORE dispatch, named; a COMPLETE multi-paragraph chain is no longer refused on this axis (GH #482 U3 -- the write primitive now handles it)', () => {
  const primaryOf = (chains, texts = ['n']) => ({ blocks: [{ kind: 'paragraph', text: 'Body first.', noteRefs: { footnote: 1, endnote: 0 } }], document: { footnotes: texts, footnoteChains: chains } });
  // GH #482 U3: a COMPLETE multi-paragraph chain is now a valid edit target -- it carries its own
  // chainParagraphs for classifyInner's SATISFIED comparison, exactly like a single-paragraph one.
  const multi = notes.noteEditDeleteState(primaryOf([{ paragraphs: ['n', 'n2'], complete: true, stop: 'null' }]), ef('n', 'changed'));
  assert.equal(multi.ok, true, JSON.stringify(multi));
  assert.deepEqual(multi.chainParagraphs, ['n', 'n2']);
  const unobservable = notes.noteEditDeleteState(primaryOf([{ paragraphs: ['n'], complete: false, stop: 'unknown' }]), ef('n', 'changed'));
  assert.equal(unobservable.ok, false);
  assert.equal(unobservable.reason, 'docx-note-chain-unobservable');
  const missing = notes.noteEditDeleteState(primaryOf(null), ef('n', 'changed'));
  assert.equal(missing.ok, false);
  assert.equal(missing.reason, 'docx-note-chain-unobservable');
  // POSITIVE CONTROL: the same target with a complete, single-paragraph chain is not refused on this axis
  const ok = notes.noteEditDeleteState(primaryOf([{ paragraphs: ['n'], complete: true, stop: 'null' }]), ef('n', 'changed'));
  assert.equal(ok.ok, true, JSON.stringify(ok));
});

// ---- test helpers for the v2 (GH #482 U3) in-place rewrite primitive -----------------------------
// A minimal fake note paragraph: element 0 is the implicit reference-mark run (never touched for
// the anchor), element 1 (if present) is the note's own content run. `GetNext` models the chain.
function fakeNoteParagraph({ hasContentRun = true, oldPr = 'old-pr', next = undefined } = {}) {
  const calls = [];
  const refRun = { GetClassType: () => 'run' };
  const contentRun = hasContentRun ? {
    GetClassType: () => 'run',
    GetText: () => 'existing content',
    GetRange: () => ({ GetTextPr: () => oldPr }),
    ClearContent: () => { calls.push('clear-content'); },
    AddText: t => { calls.push(`add-text:${t}`); contentRun.text = t; },
  } : null;
  const elements = hasContentRun ? [refRun, contentRun] : [refRun];
  const p = {
    GetText: () => 'a',
    GetNext: () => next,
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    AddElement: (el, idx) => { calls.push(`add-el@${idx}`); elements.splice(idx, 0, el); },
    RemoveElement: idx => { calls.push(`remove-el@${idx}`); elements.splice(idx, 1); },
  };
  return { p, calls, elements, refRun, contentRun };
}
function fakeApi(calls) {
  return {
    CreateRun: () => {
      const run = { GetClassType: () => 'run', pr: null };
      run.SetTextPr = pr => { run.pr = pr; calls.push(`set-pr:${pr}`); };
      run.AddText = t => { calls.push(`add-text:${t}`); run.text = t; };
      return run;
    },
    CreateParagraph: () => ({ AddElement: () => {}, elements: [] }),
  };
}

test('NO SELECTION SURFACE for the in-place rewrite: editNoteCommandBody never calls RemoveAllElements (the LIVE-measured broken path that destroys the reference mark and the old formatting); Select/GetCurrentFootEndnote are used ONLY for a grow/shrink of the chain\'s own length', () => {
  for (const kind of ['footnote', 'endnote']) {
    const body = notes.editNoteCommandBody({ kind, text: 'a', newText: 'b' });
    assert.equal(body.includes('RemoveAllElements'), false, kind);
    assert.equal(body.includes('SelectNoteReference'), false, kind);
    assert.match(body, /GetNext/);
    assert.match(body, /RemoveElement/);
    assert.match(body, /AddElement/);
  }
});

test('editNoteCommandBody (v3): rewrites the ONE content run IN PLACE (ClearContent+AddText on the SAME run), keeping the reference-mark run at index 0 untouched and the content run\'s own formatting untouched by construction', () => {
  const { p, calls, elements, refRun, contentRun } = fakeNoteParagraph({ oldPr: 'bold-pr' });
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
  assert.deepEqual(calls, ['clear-content', 'add-text:b']);
  assert.equal(elements.length, 2, 'the ref mark + the SAME content run remain');
  assert.equal(elements[0], refRun, 'the reference-mark run at index 0 is the SAME object -- never replaced');
  assert.equal(elements[1], contentRun, 'the content run is REUSED, never recreated');
  assert.equal(elements[1].text, 'b');
});

// (GH #482 U3 v3): the mixed-formatting case -- TWO pre-existing runs collapsing onto
// ONE target line. The FIRST is reused in place; the SECOND (and any further one) is removed,
// never cloned-and-recreated.
test('editNoteCommandBody (v3): an anchor paragraph with TWO pre-existing content runs reuses the FIRST in place and removes the SECOND, highest index first', () => {
  const calls = [];
  const refRun = { GetClassType: () => 'run' };
  const firstRun = { GetClassType: () => 'run', GetText: () => 'first run text', GetRange: () => ({ GetTextPr: () => 'bold-pr' }), ClearContent: () => calls.push('clear-content'), AddText: t => { calls.push(`add-text:${t}`); firstRun.text = t; } };
  const secondRun = { GetClassType: () => 'run', GetText: () => 'second run text' };
  const elements = [refRun, firstRun, secondRun];
  const p = {
    GetText: () => 'a',
    GetNext: () => undefined,
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    AddElement: (el, idx) => { calls.push(`add-el@${idx}`); elements.splice(idx, 0, el); },
    RemoveElement: idx => { calls.push(`remove-el@${idx}`); elements.splice(idx, 1); },
  };
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
  // v8 (GH #482, a LIVE finding): removal happens BEFORE the reused run is mutated, so every
  // removal index is still valid against an untouched paragraph.
  assert.deepEqual(calls, ['remove-el@2', 'clear-content', 'add-text:b']);
  assert.equal(elements.length, 2, 'the ref mark + the SAME (reused) first content run remain -- the second is gone');
  assert.equal(elements[0], refRun);
  assert.equal(elements[1], firstRun, 'the FIRST run is reused, never recreated');
  assert.equal(elements[1].text, 'b');
});

// a LIVE finding (GH #482 U3 v4): a WHITESPACE-ONLY separator run between the reference mark and
// the real (bold) content run -- v3 picked "the first run-type element" regardless of its text,
// so it reused the whitespace run as the format/text source instead of the bold one. This NEG
// CONTROL proves v4 skips the whitespace run entirely: the bold run is the reuse target, and the
// whitespace run is removed, leaving exactly ONE non-reference run behind.
test('editNoteCommandBody (v4): a WHITESPACE-ONLY separator run between the reference mark and the real content run is skipped as a reuse/format source and removed -- the bold run is reused, the result has exactly ONE non-reference run', () => {
  const calls = [];
  const refRun = { GetClassType: () => 'run' };
  const whitespaceRun = { GetClassType: () => 'run', GetText: () => ' ' };
  const boldRun = { GetClassType: () => 'run', GetText: () => 'bold anchor text', GetRange: () => ({ GetTextPr: () => 'bold-pr' }), ClearContent: () => calls.push('clear-content'), AddText: t => { calls.push(`add-text:${t}`); boldRun.text = t; } };
  const elements = [refRun, whitespaceRun, boldRun];
  // GetText is called TWICE by editNoteCommandBody itself: once to FIND the note (must equal
  // the 'a' matcher below, BEFORE any mutation), and once more by v10's own post-write
  // verification (must reflect the paragraph's OWN current, dynamic text) -- a single, STATIC
  // return value cannot serve both.
  let getTextCalls = 0;
  const p = {
    GetText: () => { getTextCalls += 1; return getTextCalls === 1 ? 'a' : elements.map(e => (typeof e.GetText === 'function' ? e.GetText() : '')).join(''); },
    GetNext: () => undefined,
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    AddElement: (el, idx) => { calls.push(`add-el@${idx}`); elements.splice(idx, 0, el); },
    RemoveElement: idx => { calls.push(`remove-el@${idx}`); elements.splice(idx, 1); },
  };
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
  // v10 (GH #482, the v9 stepwise LIVE diagnostic): a whitespace-only run is NEVER explicitly
  // removed -- the engine already collapses it on its own, and the primitive's own goal never
  // needed its removal. Only ClearContent+AddText on the reused (bold) run happens here.
  assert.deepEqual(calls, ['clear-content', 'add-text:b'], 'the whitespace run is left alone, never reused as the format source and never explicitly removed');
  assert.equal(elements.length, 3, 'the ref mark + the untouched whitespace run + the reused content run all remain in THIS mock (it does not model the real engine\'s own auto-collapse)');
  assert.equal(elements[0], refRun);
  assert.equal(elements[2], boldRun, 'the BOLD run is reused, never the whitespace one');
  assert.equal(elements[2].text, 'b');
});

// v10 (GH #482, the v9 stepwise LIVE diagnostic): the EXACT anchor shape measured
// live -- a leading whitespace run AND an empty run between the reference mark and the bold
// content run, a SECOND (plain) content run after it, and a trailing empty run. v8's own fix
// (remove-every-other-run-first, re-using one pre-computed index list) still lost the note's own
// text LIVE: the real engine silently removes an ADJACENT empty run as a side effect of a single
// RemoveElement call, shifting every later, pre-computed index. This NEG CONTROL proves v10 does
// not depend on any such index: it never explicitly removes a whitespace-only run at all, and
// re-scans the paragraph fresh before removing the one genuine extra (plain) content run.
test('editNoteCommandBody (v10): a bold+plain anchor with leading/trailing whitespace-only separator runs reuses the bold run, removes ONLY the plain run (never the whitespace ones), and does not lose the written text', () => {
  const calls = [];
  const refRun = { GetClassType: () => 'run' };
  const leadingWs = { GetClassType: () => 'run', GetText: () => ' ' };
  const leadingEmpty = { GetClassType: () => 'run', GetText: () => '' };
  const boldRun = { GetClassType: () => 'run', GetText: () => 'A', GetRange: () => ({ GetTextPr: () => 'bold-pr' }), ClearContent: () => calls.push('clear-content'), AddText: t => { calls.push(`add-text:${t}`); boldRun.text = t; } };
  const plainRun = { GetClassType: () => 'run', GetText: () => 'B' };
  const trailingEmpty = { GetClassType: () => 'run', GetText: () => '' };
  const elements = [refRun, leadingWs, leadingEmpty, boldRun, plainRun, trailingEmpty];
  let getTextCalls = 0;
  const p = {
    GetText: () => { getTextCalls += 1; return getTextCalls === 1 ? 'a' : elements.map(e => (typeof e.GetText === 'function' ? e.GetText() : '')).join(''); },
    GetNext: () => undefined,
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    AddElement: (el, idx) => { calls.push(`add-el@${idx}`); elements.splice(idx, 0, el); },
    RemoveElement: idx => { calls.push(`remove-el@${idx}`); elements.splice(idx, 1); },
  };
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'one new line' }))(Api);
  assert.deepEqual(calls, ['remove-el@4', 'clear-content', 'add-text:one new line'], 'ONLY the plain run (the one genuine extra content run) is removed -- never a whitespace-only one');
  assert.equal(elements.length, 5, 'the ref mark + both untouched whitespace runs + the reused bold run + the trailing empty run remain in THIS mock');
  assert.equal(elements[0], refRun, 'the reference mark survives');
  assert.ok(elements.includes(boldRun), 'the BOLD run is reused, never the plain one (which is gone)');
  assert.equal(elements.includes(plainRun), false);
  assert.equal(boldRun.text, 'one new line', 'the written text is NOT lost');
});

// the EXACT shape + engine behaviour a maintainer's own v9 stepwise LIVE diagnostic measured (#ref ->
// #ref): [ref, ' ', '', bold, plain] -- a single RemoveElement call ALSO silently collapses the
// FIRST remaining run whose own text is STRICTLY EMPTY ('') ANYWHERE in the paragraph (never a
// merely whitespace-only one like ' ', which survives every step in her trace untouched). v8's
// own pre-computed-index removal loop (RemoveElement@4, @2, @1, in that fixed order) loses the
// reused run on exactly this mock, matching her own observed trace step by step; v10 (re-scan
// fresh before every removal, relocate the reuse run by object identity, never explicitly remove
// a whitespace-only run at all) does not.
test('editNoteCommandBody (v10): offline NEG CONTROL modeling the MEASURED engine side effect (a single RemoveElement also silently collapses the first strictly-empty run elsewhere in the paragraph) -- the text survives', () => {
  const calls = [];
  const refRun = { GetClassType: () => 'run', GetText: () => '' };
  const ws = { GetClassType: () => 'run', GetText: () => ' ' };
  const empty = { GetClassType: () => 'run', GetText: () => '' };
  const boldRun = { GetClassType: () => 'run', GetText: () => 'GH482 mixed bold run ', GetRange: () => ({ GetTextPr: () => 'bold-pr' }), ClearContent: () => calls.push('clear-content'), AddText: t => { calls.push(`add-text:${t}`); boldRun.text = t; } };
  const plainRun = { GetClassType: () => 'run', GetText: () => 'plain tail run' };
  let elements = [refRun, ws, empty, boldRun, plainRun];
  let getTextCalls = 0;
  const p = {
    GetText: () => { getTextCalls += 1; return getTextCalls === 1 ? 'a' : elements.map(e => (typeof e.GetText === 'function' ? e.GetText() : '')).join(''); },
    GetNext: () => undefined,
    GetElementsCount: () => elements.length,
    GetElement: i => elements[i],
    AddElement: (el, idx) => { calls.push(`add-el@${idx}`); elements.splice(idx, 0, el); },
    // the MEASURED side effect (a maintainer's own trace): removing idx ALSO removes the first OTHER
    // run AFTER the reference mark (index 0 -- the implicit, never-collapsed reference run)
    // whose own text is exactly '' -- never a run like ' '.
    RemoveElement: idx => {
      calls.push(`remove-el@${idx}`);
      elements.splice(idx, 1);
      const emptyIdx = elements.slice(1).findIndex(e => typeof e.GetText === 'function' && e.GetText() === '');
      if (emptyIdx !== -1) elements.splice(emptyIdx + 1, 1);
    },
  };
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'one new line' }))(Api);
  assert.ok(elements.includes(boldRun), 'the reused run survives the engine\'s own auto-collapse side effect');
  assert.equal(boldRun.text, 'one new line', 'the written text is NOT lost, even under the measured engine side effect');
  assert.equal(elements.includes(plainRun), false, 'the one genuine extra content run is gone');
  assert.equal(elements.includes(refRun), true, 'the reference mark survives');
});

// the SAME mock, run against a SABOTAGED copy of the v8 (pre-v10) algorithm -- RED, proving this
// NEG CONTROL actually discriminates (it is not just a tautology that happens to pass).
test('editNoteCommandBody (v10) NEG CONTROL RED: the SAME measured-engine mock loses the reused run under v8\'s own pre-computed-index removal order', () => {
  const calls = [];
  const refRun = { GetClassType: () => 'run', GetText: () => '' };
  const ws = { GetClassType: () => 'run', GetText: () => ' ' };
  const empty = { GetClassType: () => 'run', GetText: () => '' };
  const boldRun = { GetClassType: () => 'run', GetText: () => 'GH482 mixed bold run ', ClearContent: () => calls.push('clear-content'), AddText: t => { calls.push(`add-text:${t}`); boldRun.text = t; } };
  const plainRun = { GetClassType: () => 'run', GetText: () => 'plain tail run' };
  let elements = [refRun, ws, empty, boldRun, plainRun];
  const removeWithEngineSideEffect = idx => {
    calls.push(`remove-el@${idx}`);
    elements.splice(idx, 1);
    const emptyIdx = elements.slice(1).findIndex(e => typeof e.GetText === 'function' && e.GetText() === '');
    if (emptyIdx !== -1) elements.splice(emptyIdx + 1, 1);
  };
  // v8's OWN removal order, replayed directly against the measured-engine mock (never through
  // editNoteCommandBody -- this test exists ONLY to prove the mock discriminates, not to re-test
  // the shipped primitive, which no longer contains this order at all).
  removeWithEngineSideEffect(4); // v8 step 1: remove the plain run
  removeWithEngineSideEffect(2); // v8 step 2: a STALE index -- by now this is the bold run
  removeWithEngineSideEffect(1); // v8 step 3: a STALE index -- by now this is the whitespace run
  boldRun.ClearContent(); boldRun.AddText('one new line'); // v8's own mutate-last step, on a DETACHED object
  assert.equal(elements.includes(boldRun), false, 'v8\'s own order loses the reused run on this mock -- RED, as measured live');
  assert.notEqual(boldRun.text, undefined, 'the mutation itself still "succeeds" on the detached object -- it just never reaches the paragraph');
});

// GH #482 LIVE finding on v10 (#ref, a MIXED round): v10's own relocation (`fresh.findIndex(r
// => r.el === first.el)`) assumed GetElement() returns the SAME wrapper object across calls for
// the SAME underlying run. It does not: the real engine hands back a BRAND NEW wrapper every
// call. This mock models exactly that -- each underlying run is a plain record; GetElement(i)
// builds a FRESH object literal wrapping the record every time it is called, so two calls for the
// SAME index are never === to each other, while mutations (ClearContent/AddText) still write
// through to the SAME shared record (observable via the record's own .text, not the wrapper's).
function freshWrapperNoteParagraph() {
  const calls = [];
  const records = [
    { kind: 'ref', text: '' },
    { kind: 'run', text: 'GH482 mixed bold run ' },
    { kind: 'run', text: 'plain tail run' },
  ];
  const wrap = rec => {
    const w = { GetClassType: () => 'run', GetText: () => rec.text };
    if (rec.kind === 'run') {
      w.ClearContent = () => { calls.push('clear-content'); rec.text = ''; };
      w.AddText = t => { calls.push(`add-text:${t}`); rec.text = t; };
      w.GetRange = () => ({ GetTextPr: () => 'bold-pr' });
    }
    return w;
  };
  const p = {
    GetText: () => records.map(r => r.text).join(''),
    GetNext: () => undefined,
    GetElementsCount: () => records.length,
    GetElement: i => wrap(records[i]), // a NEW object every call -- the measured engine behaviour
    AddElement: (el, idx) => { calls.push(`add-el@${idx}`); },
    RemoveElement: idx => { calls.push(`remove-el@${idx}`); records.splice(idx, 1); },
  };
  return { p, calls, records };
}

test('editNoteCommandBody (v11) RED CONTROL: v10\'s own object-identity relocation NEVER finds the reuse run on a fresh-wrapper engine -- the extra content run survives, text lost', () => {
  const { p, calls, records } = freshWrapperNoteParagraph();
  // v10's OWN loop, replayed directly against the fresh-wrapper mock (never through
  // editNoteCommandBody, which already carries the v11 fix) -- proves the mock discriminates and
  // reproduces the EXACT symptom LIVE-measured in #ref (receipt ok:false, document half-edited).
  const scanRuns = () => {
    const out = [];
    for (let j = 1; j < p.GetElementsCount(); j += 1) { const el = p.GetElement(j); out.push({ idx: j, el, whitespaceOnly: String(el.GetText() || '').trim() === '' }); }
    return out;
  };
  const first = scanRuns()[0]; // captured ONCE, like v10's own `first`
  for (;;) {
    const fresh = scanRuns();
    const reuseIdx = fresh.findIndex(r => r.el === first.el); // v10's OWN check
    if (reuseIdx === -1) break;
    const extra = fresh.slice(reuseIdx + 1).find(r => !r.whitespaceOnly);
    if (!extra) break;
    p.RemoveElement(extra.idx);
  }
  assert.equal(records.length, 3, 'RED: the extra run was NEVER removed -- reuseIdx was -1 on the very first scan');
  assert.deepEqual(calls, [], 'RED: not even one RemoveElement call was attempted');
});

test('editNoteCommandBody (v11): on the SAME fresh-wrapper engine, the extra content run IS removed and the reuse run gets the new text -- position, never object identity', () => {
  const { p, calls, records } = freshWrapperNoteParagraph();
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'GH482 mixed bold run plain tail run', newText: 'one new line' }))(Api);
  assert.equal(records.length, 2, 'GREEN: the ref mark + the single reused content run remain -- the extra run is gone');
  assert.equal(records[0].kind, 'ref');
  assert.equal(records[1].text, 'one new line', 'GREEN: the write landed on the (position-identified) reuse run');
  assert.ok(calls.includes('remove-el@2'), 'the extra content run (index 2) was removed');
});

test('editNoteCommandBody (v2): an anchor paragraph with NO content run (only the reference mark) gets a fresh, unformatted run inserted -- nothing to remove', () => {
  const { p, calls, elements, refRun } = fakeNoteParagraph({ hasContentRun: false });
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
  assert.deepEqual(calls, ['add-text:b', 'add-el@1']); // no set-pr (no clone source), no remove-el (nothing old there)
  assert.equal(elements.length, 2);
  assert.equal(elements[0], refRun);
  assert.equal(elements[1].text, 'b');
});

test('editNoteCommandBody (v2) treats ANY falsy GetNext() as the chain end (undefined and null), and a GENUINE second paragraph is now walked as a chain to shrink, not an automatic refusal (GH #482 U3 lifts the old single-paragraph-only limit)', () => {
  const runEnd = next => {
    const { p, calls } = fakeNoteParagraph({ oldPr: 'pr1', next });
    const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
    new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
    return calls;
  };
  assert.deepEqual(runEnd(undefined), ['clear-content', 'add-text:b']);
  assert.deepEqual(runEnd(null), ['clear-content', 'add-text:b']);

  // a genuine second paragraph: newText (one line) is shorter than the live 2-paragraph chain --
  // SHRINK. The second paragraph has no GetNext of its own (chain ends there); Select/
  // GetCurrentFootEndnote/wrapper.RemoveElement(1) remove it.
  const { p: para0, calls } = fakeNoteParagraph({ oldPr: 'pr1' });
  const para1 = { GetText: () => 'second paragraph' };
  para0.GetNext = () => para1;
  let selected = false;
  const wrapper = { RemoveElement: i => calls.push(`wrapper-remove@${i}`) };
  const doc = {
    GetFootnotesFirstParagraphs: () => [para0],
    GetCurrentFootEndnote: () => wrapper,
    MoveCursorToStart: () => calls.push('move-to-start'),
  };
  para0.Select = () => { selected = true; calls.push('select'); };
  const Api = Object.assign({ GetDocument: () => doc }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
  assert.equal(selected, true);
  assert.deepEqual(calls, ['clear-content', 'add-text:b', 'select', 'wrapper-remove@1', 'move-to-start']);
});

test('both command bodies match the note text with the read noteText normalisation (a leading space from the note reference mark, a trailing CR/LF)', () => {
  const { p, calls } = fakeNoteParagraph({ oldPr: 'pr1' });
  p.GetText = () => ' a\r\n';
  const Api = Object.assign({ GetDocument: () => ({ GetFootnotesFirstParagraphs: () => [p] }) }, fakeApi(calls));
  new Function('Api', notes.editNoteCommandBody({ kind: 'footnote', text: 'a', newText: 'b' }))(Api);
  assert.deepEqual(calls, ['clear-content', 'add-text:b']);
  let deleted = 0;
  const ref = { GetClassType: () => 'run', GetTextPr: () => ({ GetStyle: () => ({ GetName: () => 'footnote reference' }) }), Delete: () => { deleted += 1; return true; } };
  const anchor = { GetElementsCount: () => 1, GetElement: () => ref };
  const doc = { GetFootnotesFirstParagraphs: () => [{ GetText: () => ' a\r\n' }], GetElementsCount: () => 1, GetElement: () => anchor };
  new Function('Api', notes.deleteNoteCommandBody({ kind: 'footnote', text: 'a' }))({ GetDocument: () => doc });
  assert.equal(deleted, 1);
});

// ---- delete_footnote / delete_endnote --------------------------------------------------------------

for (const [del, kind] of [[df, 'footnote'], [de, 'endnote']]) {
  test(`DELETE ${kind}: FIRST removes the reference (APPLIED, 1 write), the body's reference count drops by one, the OTHER note and the body text are untouched; a SECOND write of this kind in the SAME session is FAIL-CLOSED on the now-broken reference-map precondition (CONFIRMED NAMED LIMITATION, notes.cjs module doc), NEVER SATISFIED, even naming the OTHER, untouched note`, async () => {
    const s = withTwoNotes(kind, 'first', 'second');
    const first = await run(s, task(del('first')));
    assert.equal(first.result.editOk, true, JSON.stringify(first.x.stopDetail || first.x.appliedOperations.map(e => [e.status, e.evidence])));
    assert.equal(status(first.x), OPERATION_STATUS.APPLIED, ev(first.x));
    assert.deepEqual([first.m.writes, first.m.commands], [1, 1]);
    assert.ok(first.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.primitiveVerification));
    assert.match(ev(first.x), /"outcome":"A"/, 'this is the STALE outcome (U2b-fix3, internal tracker): the list is unchanged');
    assert.ok(first.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(first.x.preservationVerification));
    assert.equal(first.x.wholeTaskVerification.verdict, 'PASS', JSON.stringify(first.x.wholeTaskVerification));
    assert.equal(refOf(s, 'Body first.', kind), 0, "the owning paragraph's reference count dropped by one");
    assert.equal(s.durableDoc[`${kind}s`].includes('second'), true, 'the other note is untouched');
    // the measured in-session staleness: the list entry itself is NOT removed (the probe's own finding)
    assert.equal(s.durableDoc[`${kind}s`].includes('first'), true, 'the deleted note stays LISTED until a save+reopen -- not this family\'s own claim');
    const retry = await run(s, task(del('first')));
    assert.notEqual(status(retry.x), OPERATION_STATUS.APPLIED);
    assert.notEqual(status(retry.x), OPERATION_STATUS.SATISFIED, 'a real retry fails closed, it is not told apart from a wrong target');
    assert.equal(retry.m.writes, 0);
    assert.match(ev(retry.x), /docx-note-reference-map-unverified/, 'the stale list still "contains" the deleted text, so the precondition -- not not-found -- is what fires');
    const other = await run(s, task(del('second')));
    assert.notEqual(status(other.x), OPERATION_STATUS.APPLIED, 'the SAME broken precondition also blocks a DIFFERENT, still-intact note of this kind');
    assert.equal(other.m.writes, 0);
    assert.match(ev(other.x), /docx-note-reference-map-unverified/);
  });

  test(`DELETE ${kind} U2b-fix3 (internal tracker) GREEN, outcome B: the in-session read already shows the list one shorter (as if a save+reopen already happened) -- APPLIED, L1/L2/L3 all PASS, the target itself is gone from the list, the OTHER note is untouched`, async () => {
    const s = withTwoNotes(kind, 'first', 'second');
    const r = await run(s, task(del('first')), { fault: 'note-delete-list-shrinks' });
    assert.equal(status(r.x), OPERATION_STATUS.APPLIED, ev(r.x));
    assert.ok(r.x.primitiveVerification.every(v => v.verdict === 'PASS'), JSON.stringify(r.x.primitiveVerification));
    assert.match(ev(r.x), /"outcome":"B"/, 'this is the UPDATED outcome: the list already shrank');
    assert.ok(r.x.preservationVerification.every(v => v.verdict === 'PASS'), JSON.stringify(r.x.preservationVerification));
    assert.equal(r.x.wholeTaskVerification.verdict, 'PASS', JSON.stringify(r.x.wholeTaskVerification));
    assert.equal(s.durableDoc[`${kind}s`].includes('first'), false, 'outcome B: the list already caught up -- the target is genuinely gone, not just stale');
    assert.deepEqual(s.durableDoc[`${kind}s`], ['second'], 'the other note is untouched, and is now the whole list');
  });

  test(`DELETE ${kind} U2b-fix3 (internal tracker) RED (negative control, direct state): the malformed shape NEITHER outcome is -- the list is one shorter, but the TARGET text is still listed (a DIFFERENT note vanished instead) -- classifyDeleteOutcome names neither A nor B, so L1/L3/wholeTaskChecks all FAIL rather than accept a position-based guess`, () => {
    const kindKey = kind;
    const before = { blocks: [{ kind: 'paragraph', text: 'Body first.', noteRefs: { footnote: 0, endnote: 0, [kindKey]: 1 } }, { kind: 'paragraph', text: 'Body second.', noteRefs: { footnote: 0, endnote: 0, [kindKey]: 1 } }], document: { [`${kindKey}s`]: ['first', 'second'], [`${kindKey}Chains`]: [{ paragraphs: ['first'], complete: true, stop: 'null' }, { paragraphs: ['second'], complete: true, stop: 'null' }] } };
    // the malformed after-state: 'second' vanished (list shorter, that block's own ref count dropped
    // to 0 too), but 'first' -- the ACTUAL delete target -- is untouched on both counts
    const after = { blocks: [{ kind: 'paragraph', text: 'Body first.', noteRefs: { footnote: 0, endnote: 0, [kindKey]: 1 } }, { kind: 'paragraph', text: 'Body second.', noteRefs: { footnote: 0, endnote: 0, [kindKey]: 0 } }], document: { [`${kindKey}s`]: ['first'] } };
    const op = del('first');
    const op1 = notes.verifyPrimitive(op, { primary: before }, { primary: after });
    assert.equal(op1.ok, false, JSON.stringify(op1));
    assert.equal(op1.evidence.outcome, null, JSON.stringify(op1));
    const op3 = notes.verifyPreservation(op, { primary: before }, { primary: after });
    assert.equal(op3.ok, false, JSON.stringify(op3));
    const op2 = notes.wholeTaskChecks(op, { primary: after });
    assert.equal(op2[0].ok, false, JSON.stringify(op2));
    // POSITIVE CONTROL: the SAME shape, but with the TARGET ('first') genuinely gone (outcome B --
    // its own anchor block's ref count drops instead, 'second' untouched) passes all three
    const afterB = { blocks: [{ kind: 'paragraph', text: 'Body first.', noteRefs: { footnote: 0, endnote: 0, [kindKey]: 0 } }, { kind: 'paragraph', text: 'Body second.', noteRefs: { footnote: 0, endnote: 0, [kindKey]: 1 } }], document: { [`${kindKey}s`]: ['second'] } };
    assert.equal(notes.verifyPrimitive(op, { primary: before }, { primary: afterB }).ok, true);
    assert.equal(notes.verifyPreservation(op, { primary: before }, { primary: afterB }).ok, true);
    assert.equal(notes.wholeTaskChecks(op, { primary: afterB })[0].ok, true);
  });

  test(`DELETE ${kind} FAIL-CLOSED: a never-existed text is still named not-found (checked before the reference-map precondition, in a clean session) -- 0 writes`, async () => {
    const s = withNote(kind, 'existing');
    const r = await run(s, task(del('Nope')));
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), /docx-note-target-not-found/);
  });

  test(`DELETE ${kind} FAIL-CLOSED: two notes with the same first-paragraph text -- ambiguous, 0 writes, both still there`, async () => {
    const s = withTwoNotes(kind, 'same', 'same');
    const r = await run(s, task(del('same')));
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), /docx-note-ambiguous/);
    assert.equal(s.durableDoc[`${kind}s`].length, 2);
  });

  test(`DELETE ${kind} FAIL-CLOSED: the reference-map precondition fails -- refused, named, 0 writes, NEVER guessed into working`, async () => {
    const s = withDoc({ [`${kind}s`]: ['stray'] });
    const r = await run(s, task(del('stray')));
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), /docx-note-reference-map-unverified/);
  });

  test(`DELETE ${kind} FAIL-CLOSED: the note list is unreadable -- refused, named, 0 writes`, async () => {
    const s = withNote(kind, 'n');
    const r = await run(s, task(del('n')), { docUnreadable: true });
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.m.writes, 0);
    assert.match(ev(r.x), new RegExp(`${kind}s-unreadable`));
  });

  test(`DELETE ${kind} FAULT at L1: the command silently does nothing -- never APPLIED, the reference count is unchanged`, async () => {
    const s = withNote(kind, 'n');
    const r = await run(s, task(del('n')), { fault: 'ignore' });
    assert.notEqual(status(r.x), OPERATION_STATUS.APPLIED);
    assert.equal(r.x.primitiveVerification[0].verdict, 'FAIL');
    assert.equal(refOf(s, 'Body first.', kind), 1);
  });

  test(`DELETE ${kind} FAULT at L3: the command also edits the OTHER note's text -- NOT APPLIED (preservation FAIL)`, async () => {
    const s = withTwoNotes(kind, 'first', 'second');
    const r = await run(s, task(del('first')), { fault: 'note-delete-other-changed' });
    assert.equal(r.x.primitiveVerification[0].verdict, 'PASS', 'the deletion signal itself happened');
    assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', ev(r.x));
  });

  test(`DELETE ${kind} FAULT at L3: the command also touches the main body text -- NOT APPLIED (preservation FAIL)`, async () => {
    const s = withNote(kind, 'n');
    const r = await run(s, task(del('n')), { fault: 'note-delete-change-body' });
    assert.equal(r.x.primitiveVerification[0].verdict, 'PASS');
    assert.equal(r.x.preservationVerification[0].verdict, 'FAIL', ev(r.x));
  });
}

test('DELETE PLAN refusals: unknown field (newText does not belong to delete_footnote/delete_endnote), missing text, blank text -- before any dispatch', () => {
  const bad = [
    { ...df('a'), newText: 'b' }, { ...df('a'), id: 's0', resolved: true, extra: 1 },
    { intent: 'delete_footnote' }, df(''), df('  '), de(''),
  ];
  for (const step of bad) assert.equal(planOperations(task(step)).ok, false, JSON.stringify(step));
  assert.equal(planOperations(task(df('a'))).ok, true);
});

test('NO SELECTION SURFACE: deleteNoteCommandBody never calls Select / SelectNoteReference / GetCurrentFootEndnote -- the LIVE-measured broken path -- and re-checks the live reference-map precondition before Delete()', () => {
  for (const kind of ['footnote', 'endnote']) {
    const body = notes.deleteNoteCommandBody({ kind, text: 'a' });
    for (const banned of ['.Select(', 'GetCurrentFootEndnote', 'SelectNoteReference']) assert.equal(body.includes(banned), false, `${kind}/${banned}`);
    assert.match(body, /refs\.length !== firsts\.length/);
    assert.match(body, /\.Delete\(\)/);
  }
});

test('DELETE evidence enrichment (GH #377 U2c LIVE r2, #2, direct state function): a null sumNoteRefs names the first unreadable block (index/kind/raw value) -- never a bare, undiagnosable "unverified"', () => {
  const primary = {
    blocks: [
      { kind: 'paragraph', text: 'Body heading', noteRefs: { footnote: 0, endnote: 0 } },
      // a childFailure paragraph (docx-driver.cjs): hyperlinks AND noteRefs both become the SAME
      // UNOBSERVABLE string for this one paragraph -- confirmed by code, module doc above
      { kind: 'paragraph', text: 'Body hyperlinked.', noteRefs: 'UNOBSERVABLE:child 2: GetScreenTipText threw' },
      { kind: 'paragraph', text: 'Body first.', noteRefs: { footnote: 1, endnote: 0 } },
    ],
    document: { footnotes: ['n'], footnoteChains: [{ paragraphs: ['n'], complete: true, stop: 'null' }] },
  };
  const s = notes.noteEditDeleteState(primary, df('n'));
  assert.equal(s.ok, false, JSON.stringify(s));
  assert.equal(s.reason, 'docx-note-reference-map-unverified');
  assert.equal(s.refTotal, null);
  assert.equal(s.listLength, 1);
  assert.deepEqual(s.unreadable, { blockIndex: 1, blockKind: 'paragraph', noteRefsValue: 'UNOBSERVABLE:child 2: GetScreenTipText threw' });
  // POSITIVE CONTROL: the same document without the unreadable paragraph verifies cleanly
  const ok = notes.noteEditDeleteState({ ...primary, blocks: [primary.blocks[0], primary.blocks[2]] }, df('n'));
  assert.equal(ok.ok, true, JSON.stringify(ok));
});

test('DELETE SAFETY (GH #377 U2c LIVE r2, #3, direct state function -- the fake driver cannot model a table-anchored note, CONFIRMED BY CODE instead: inventory.cjs\'s attachTo() is never called for a table cell paragraph, so sumNoteRefs structurally cannot see its reference): a table-anchored reference of this kind, sitting BEFORE the target in the note list, refuses closed rather than risk a position-based delete landing on the WRONG note', () => {
  // the note list has TWO entries: a table-anchored one FIRST (its own reference is nowhere in
  // `blocks` -- the SAME gap a real document has), the real target SECOND. If the map precondition
  // were skipped, a position-based delete would read index 1 against a `refs[]` built WITHOUT the
  // table note's own reference, landing on the WRONG run.
  const primary = {
    blocks: [{ kind: 'paragraph', text: 'Body first.', noteRefs: { footnote: 1, endnote: 0 } }],
    document: { footnotes: ['table-anchored', 'target'], footnoteChains: [{ paragraphs: ['table-anchored'], complete: true, stop: 'null' }, { paragraphs: ['target'], complete: true, stop: 'null' }] },
  };
  const s = notes.noteEditDeleteState(primary, df('target'));
  assert.equal(s.ok, false, JSON.stringify(s));
  assert.equal(s.reason, 'docx-note-reference-map-unverified');
  assert.equal(s.refTotal, 1);
  assert.equal(s.listLength, 2);
  const c = notes.classify(primary, df('target'));
  assert.equal(c.state, 'FAIL_CLOSED', JSON.stringify(c));
  assert.equal(c.evidence.reason, 'docx-note-reference-map-unverified', JSON.stringify(c));
  // POSITIVE CONTROL: the SAME shape without the table-anchored note verifies and would dispatch
  const healthy = { blocks: primary.blocks, document: { footnotes: ['target'], footnoteChains: [{ paragraphs: ['target'], complete: true, stop: 'null' }] } };
  const okClassify = notes.classify(healthy, df('target'));
  assert.equal(okClassify.state, 'APPLY', JSON.stringify(okClassify));
});

for (const [del, kind] of [[df, 'footnote'], [de, 'endnote']]) {
  test(`DELETE ${kind} FIXED (GH #377 fix5, direct state function): two top-level paragraphs sharing the SAME (empty) text -- attachTo()'s block-based noteRefs attach is ambiguous for BOTH, nulling sumNoteRefs for the WHOLE document (the bug a real document hits constantly: an empty paragraph after an image/shape/chart/table anchor) -- was reference-map-unverified, 0 writes; the raw, positional fallback sum (document.rawNoteRefs) now passes the precondition`, () => {
    const noteRefsOf = n => (kind === 'footnote' ? { footnote: n, endnote: 0 } : { footnote: 0, endnote: n });
    const dupBlocks = [
      { kind: 'paragraph', text: '', noteRefs: null }, // ambiguous: shares its (empty) text with the next block
      { kind: 'paragraph', text: '', noteRefs: null },
      { kind: 'paragraph', text: 'Body first.', noteRefs: noteRefsOf(1) },
    ];
    const primary = {
      blocks: dupBlocks,
      document: {
        [`${kind}s`]: ['n'], [`${kind}Chains`]: [{ paragraphs: ['n'], complete: true, stop: 'null' }],
        // the driver's own per-live-paragraph read: three entries, in document order, noteRefs
        // attached POSITIONALLY (never re-matched by text) -- unaffected by the two empty blocks above.
        rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(1)],
      },
    };
    // the component the bug actually lives in is STILL null -- this is the defect, confirmed, not fixed in isolation
    assert.equal(notes.sumNoteRefs(primary, kind), null, 'the block-based sum stays null -- the fix is the fallback around it, not this function');
    const s = notes.noteEditDeleteState(primary, del('n'));
    assert.equal(s.ok, true, JSON.stringify(s));
    assert.equal(s.refTotal, 1);
    assert.equal(s.refTotalSource, 'raw-fallback');
    const c = notes.classify(primary, del('n'));
    assert.equal(c.state, 'APPLY', JSON.stringify(c));
    assert.equal(c.evidence.refTotalSource, 'raw-fallback', JSON.stringify(c));

    // NEGATIVE CONTROL: if the raw list is ALSO inconsistent, both sums fail and the precondition
    // still refuses, named, with BOTH sums (block-based null AND the raw mismatch) in the evidence.
    const bothBad = { ...primary, document: { ...primary.document, rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(0)] } };
    const bad = notes.noteEditDeleteState(bothBad, del('n'));
    assert.equal(bad.ok, false, JSON.stringify(bad));
    assert.equal(bad.reason, 'docx-note-reference-map-unverified');
    assert.equal(bad.refTotal, null);
    assert.equal(bad.refTotalRaw, 0);
    const badClassify = notes.classify(bothBad, del('n'));
    assert.equal(badClassify.state, 'FAIL_CLOSED', JSON.stringify(badClassify));
    assert.equal(badClassify.evidence.refTotalRaw, 0);
  });
}

for (const [del, kind] of [[df, 'footnote'], [de, 'endnote']]) {
  test(`DELETE ${kind} FIXED (GH #377 fix3, direct state function): the SAME ambiguous-text-paragraph shape fix5 fixed in the precondition also nulls the block-based sum on the AFTER-side read (classifyDeleteOutcome) and in the final L2 check (wholeTaskChecks) -- both now fall back to the SAME raw, positional sum, for BOTH genuine outcomes (A: stale list, B: already-shrunk list)`, () => {
    const noteRefsOf = n => (kind === 'footnote' ? { footnote: n, endnote: 0 } : { footnote: 0, endnote: n });
    const ambiguousPair = [
      { kind: 'paragraph', text: '', noteRefs: null }, // ambiguous: shares its (empty) text with the next block
      { kind: 'paragraph', text: '', noteRefs: null },
    ];
    const beforePrimary = {
      blocks: [...ambiguousPair, { kind: 'paragraph', text: 'Body first.', noteRefs: noteRefsOf(1) }],
      document: {
        [`${kind}s`]: ['n'], [`${kind}Chains`]: [{ paragraphs: ['n'], complete: true, stop: 'null' }],
        rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(1)],
      },
    };
    const b = notes.noteEditDeleteState(beforePrimary, del('n'));
    assert.equal(b.ok, true, JSON.stringify(b));
    assert.equal(b.refTotalSource, 'raw-fallback');

    // outcome A (stale): the list is UNCHANGED, the body reference count is one short.
    const afterA = {
      blocks: [...ambiguousPair, { kind: 'paragraph', text: 'Body first.', noteRefs: noteRefsOf(0) }],
      document: { ...beforePrimary.document, rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(0)] },
    };
    assert.equal(notes.sumNoteRefs(afterA, kind), null, 'the block-based sum stays null on the AFTER side too -- same defect, one layer later');
    const vA = notes.verifyPrimitive(del('n'), { primary: beforePrimary }, { primary: afterA });
    assert.equal(vA.ok, true, JSON.stringify(vA));
    assert.equal(vA.evidence.outcome, 'A');
    assert.equal(vA.evidence.refsAfterSource, 'raw-fallback');
    assert.equal(vA.evidence.anchorSource, 'raw-fallback');

    // outcome B (updated): the list already shrank, the reference count already matches it.
    const afterB = {
      blocks: [...ambiguousPair, { kind: 'paragraph', text: 'Body first.', noteRefs: noteRefsOf(0) }],
      document: { [`${kind}s`]: [], [`${kind}Chains`]: [], rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(0)] },
    };
    const vB = notes.verifyPrimitive(del('n'), { primary: beforePrimary }, { primary: afterB });
    assert.equal(vB.ok, true, JSON.stringify(vB));
    assert.equal(vB.evidence.outcome, 'B');
    assert.equal(vB.evidence.refsAfterSource, 'raw-fallback');

    // wholeTaskChecks (L2): the SAME final read, no "before" -- both outcomes still pass via the fallback.
    const w = notes.wholeTaskChecks(del('n'), { primary: afterA });
    assert.equal(w[0].ok, true, JSON.stringify(w));
    const w2 = notes.wholeTaskChecks(del('n'), { primary: afterB });
    assert.equal(w2[0].ok, true, JSON.stringify(w2));

    // NEGATIVE CONTROL: a malformed end-state (shorter list, but the TARGET is still listed --
    // neither stale nor updated) must still FAIL, even once the raw fallback supplies a refsAfter.
    const twoNoteBefore = {
      blocks: [...ambiguousPair, { kind: 'paragraph', text: 'Body first.', noteRefs: noteRefsOf(2) }],
      document: {
        [`${kind}s`]: ['n1', 'n2'], [`${kind}Chains`]: [{ paragraphs: ['n1'], complete: true, stop: 'null' }, { paragraphs: ['n2'], complete: true, stop: 'null' }],
        rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(2)],
      },
    };
    const malformedAfter = {
      blocks: [...ambiguousPair, { kind: 'paragraph', text: 'Body first.', noteRefs: noteRefsOf(1) }],
      document: { [`${kind}s`]: ['n2'], [`${kind}Chains`]: [{ paragraphs: ['n2'], complete: true, stop: 'null' }], rawNoteRefs: [noteRefsOf(0), noteRefsOf(0), noteRefsOf(1)] },
    };
    const vBad = notes.verifyPrimitive(del('n2'), { primary: twoNoteBefore }, { primary: malformedAfter });
    assert.equal(vBad.ok, false, JSON.stringify(vBad));
    assert.equal(vBad.evidence.outcome, null);
    assert.equal(vBad.evidence.refsAfterSource, 'raw-fallback'); // the fallback DID supply a number -- it still correctly fails
    const wBad = notes.wholeTaskChecks(del('n2'), { primary: malformedAfter });
    assert.equal(wBad[0].ok, false, JSON.stringify(wBad)); // 'n2' still listed (stillListedStale), but refTotal(raw)=1 !== texts.length-1=0 -- neither stale nor updated
  });
}

// ---- shared ------------------------------------------------------------------------------------------

test('RELEASED (RELEASE-ACCEPTANCE harness docx-edit-delete-note-product.live.cjs LIVE PASS 12/12): the four intents are ROUTED (planOperations accepts a well-formed step and the schema/constraint tables carry them) AND on BOTH write allowlists', () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const W = require('../../src/server/write-tools.cjs');
  const T = require('../../src/server/tools.cjs');
  for (const i of ['edit_footnote', 'edit_endnote', 'delete_footnote', 'delete_endnote']) {
    assert.ok(D.DOCX_STEP_SCHEMAS_ALL[i] && D.DOCX_CONSTRAINTS_ALL[i], i);
    assert.equal(W.DOCX_WRITE_ALLOWLIST.includes(i), true, i);
    assert.equal(T.ACCEPTED_DOCX_WRITE_ALLOWLIST.includes(i), true, i);
    assert.ok(D.DOCX_STEP_SCHEMAS[i], i);
    assert.ok(D.DOCX_CONSTRAINTS[i], i);
  }
  assert.equal(planOperations(task(ef('a', 'b'))).ok, true);
  assert.equal(planOperations(task(ee('a', 'b'))).ok, true);
  assert.equal(planOperations(task(df('a'))).ok, true);
  assert.equal(planOperations(task(de('a'))).ok, true);
});

test('RELEASED, positive control of the former withheld check: the handler no longer refuses a WELL-FORMED step for the allowlist -- it reaches the RUNTIME stage exactly like an already-released intent (add_footnote)', async () => {
  const D = require('../../src/server/docx-write-tools.cjs');
  const tool = D.createDocxWriteTool({ createDriver: () => { throw new Error('must not be needed: the runtime stage stops first in this environment'); } });
  const ref = await tool.handler({ fileId: '1', task: { steps: [{ intent: 'add_footnote', selector: { text: 'p' }, text: 'n' }] } });
  assert.equal(ref.stage, 'RUNTIME', 'the released reference intent reaches the runtime stage here');
  for (const step of [ef('a', 'b'), ee('a', 'b'), df('a'), de('a')]) {
    assert.notEqual((D.validateDocxWriteRequest({ fileId: '1', task: { steps: [step] } }) || {}).code, 'REFUSED_NOT_ALLOWLISTED', step.intent);
    const r = await tool.handler({ fileId: '1', task: { steps: [step] } });
    assert.notEqual(r.code, 'REFUSED_NOT_ALLOWLISTED', step.intent);
    assert.equal(r.stage, ref.stage, `${step.intent}: past validation, same stage as a released intent`);
    assert.equal(r.code, ref.code, step.intent);
  }
});

test('the pre-existing state is not mutated by a refused run (snapshot equal), edit and delete', async () => {
  const snapshot = s => JSON.stringify([s.durable.map(p => p.text), s.durableDoc.footnotes, s.durableDoc.endnotes]);
  const s1 = withNote('footnote', 'n');
  const before1 = snapshot(s1);
  await run(s1, task(ef('Nope', 'x')));
  assert.equal(snapshot(s1), before1);
  const s2 = withNote('endnote', 'n');
  const before2 = snapshot(s2);
  await run(s2, task(de('Nope')));
  assert.equal(snapshot(s2), before2);
});
