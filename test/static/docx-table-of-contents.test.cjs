'use strict';

/**
 * GH #422 S2 (offline): the `update_table_of_contents` family
 * (src/adapters/docx/families/table-of-contents.cjs). plan/classify/resolve/verify against
 * fabricated `normalizeInventory` observations -- no editor, no VM -- EXCEPT the commandBody
 * mechanism test at the end, which runs the real generated string in a vm.Script against a minimal
 * fake editor (the SAME discipline docx-section-break-remove.test.cjs uses). GH #398's own LIVE
 * harness (test/live/docx-gh398-toc-refresh.live.cjs) already proved the real engine's own
 * zero-argument AddTableOfContents() refresh behaviour; this proves the STRING ITSELF (the
 * zero-argument call, the re-check guard) before a LIVE round spends it.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');

const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const toc = require('../../src/adapters/docx/families/table-of-contents.cjs');
const { planOperations } = require('../../src/adapters/docx/adapter.cjs');

function obsOf(html, tocField) {
  return { primary: normalizeInventory({ html, document: tocField !== undefined ? { toc: tocField } : {} }) };
}

const H1 = 'Intro heading';
const BODY = `<h1>${H1}</h1><p>Table of Contents placeholder</p><p>A body paragraph.</p>`;

// ---- plan -------------------------------------------------------------------------------------

test('plan: accepts update_table_of_contents with no fields beyond intent/id/dependsOn', () => {
  const p = toc.plan({ intent: 'update_table_of_contents' }, 0);
  assert.equal(p.ok, true, p.detail);
  // GH #422 v7: 'NONE', not 'PRIMITIVE_INTEGRAL' -- the executor's own generic integral-
  // preservation check used document.toc.index as a block POSITION, which it is not (a
  // content-control ordinal); this family now proves everything inside verifyPrimitive itself,
  // the same self-contained style delete_paragraph's own 'NONE' mode uses.
  assert.equal(p.operation.preservationMode, 'POST_PRIMITIVE');
  assert.deepEqual(p.operation.selector, { toc: true });
});

test('plan: refuses the wrong intent and any extra field', () => {
  assert.equal(toc.plan({ intent: 'remove_section_break' }, 0).ok, false, 'wrong intent');
  assert.equal(toc.plan({ intent: 'update_table_of_contents', index: 0 }, 0).ok, false, 'extra top-level field');
});

test('plan: dependsOn carries through, same as every other family', () => {
  const p = toc.plan({ intent: 'update_table_of_contents', dependsOn: ['s0'] }, 1);
  assert.equal(p.ok, true);
  assert.deepEqual(p.operation.dependsOn, ['s0']);
});

// ---- classify -----------------------------------------------------------------------------------

test('classify: APPLY when document.toc names an identifiable control', () => {
  const op = toc.plan({ intent: 'update_table_of_contents' }, 0).operation;
  const c = toc.classify(obsOf(BODY, { present: true, index: 1, gallery: 'Table of Contents' }).primary, op);
  assert.equal(c.state, 'APPLY', JSON.stringify(c.evidence));
  assert.equal(c.evidence.tocIndex, 1);
  assert.equal(c.evidence.gallery, 'Table of Contents');
});

test('classify: FAIL_CLOSED toc-not-identifiable when document.toc is null (NEM-MERT -- never a guess)', () => {
  const op = toc.plan({ intent: 'update_table_of_contents' }, 0).operation;
  const c = toc.classify(obsOf(BODY, null).primary, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'toc-not-identifiable');
});

test('classify: FAIL_CLOSED toc-not-identifiable when document.toc is absent entirely (undefined)', () => {
  const op = toc.plan({ intent: 'update_table_of_contents' }, 0).operation;
  const c = toc.classify(obsOf(BODY).primary, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'toc-not-identifiable');
});

test('classify: FAIL_CLOSED toc-not-identifiable on a malformed toc shape (present without an integer index)', () => {
  const op = toc.plan({ intent: 'update_table_of_contents' }, 0).operation;
  const c = toc.classify(obsOf(BODY, { present: true, index: 'one' }).primary, op);
  assert.equal(c.state, 'FAIL_CLOSED');
  assert.equal(c.evidence.reason, 'toc-not-identifiable');
});

// ---- resolve / preDispatchCheck ------------------------------------------------------------------

test('resolve / preDispatchCheck: round-trip through the real planOperations pipeline', () => {
  const planned = planOperations({ steps: [{ intent: 'update_table_of_contents' }] });
  assert.equal(planned.ok, true, planned.detail);
  const op = planned.operations[0];
  const r = toc.resolve(obsOf(BODY, { present: true, index: 1, gallery: 'TOC' }).primary, op.selector, { operation: op });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.target.index, 1);
  assert.equal(toc.preDispatchCheck(op, r.target).ok, true);
  assert.equal(toc.preDispatchCheck(op, { kind: 'paragraph', index: 1 }).ok, false, 'wrong kind');
  assert.equal(toc.preDispatchCheck(op, { kind: 'toc', index: 'x' }).ok, false, 'non-integer index');
});

test('resolve: AMBIGUOUS-equivalent -- TOC_NOT_IDENTIFIABLE when document.toc is null', () => {
  const planned = planOperations({ steps: [{ intent: 'update_table_of_contents' }] });
  const op = planned.operations[0];
  const r = toc.resolve(obsOf(BODY, null).primary, op.selector, { operation: op });
  assert.equal(r.ok, false);
  assert.equal(r.ambiguity, 'TOC_NOT_IDENTIFIABLE');
});

// ---- verifyPrimitive (L1) -----------------------------------------------------------------------
// GH #422 v6 (a maintainer's own U4 LIVE review, point 3): "the TOC remains identifiable" is true for an
// UNCHANGED TOC too (v5's own bug: a no-op passed this check). L1 now also compares the TOC's own
// entryTexts against the CURRENT heading texts, in order.

test('verifyPrimitive: ok -- the TOC\'s own entries contain every current heading text, in order', () => {
  const op = {};
  const before = obsOf(BODY, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(BODY, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('verifyPrimitive: FAILS (NOT a pass) when the TOC is no longer identifiable after the refresh', () => {
  const op = {};
  const before = obsOf(BODY, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(BODY, null);
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'toc-not-identifiable-after-refresh');
});

test('verifyPrimitive: FAILS, named, when entryTexts itself could not be read -- never a silent pass (the v5 bug this fixes)', () => {
  const op = {};
  const before = obsOf(BODY, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(BODY, { present: true, index: 1, gallery: 'TOC' }); // entryTexts absent -> null
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'toc-entry-texts-unobservable');
});

test('verifyPrimitive: FAILS when the TOC\'s own entries do NOT reflect a renamed heading -- the exact v5 no-op shape', () => {
  const op = {};
  const renamedHtml = `<h1>${H1} RENAMED</h1><p>Table of Contents placeholder</p><p>A body paragraph.</p>`;
  const before = obsOf(BODY, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  // the no-op case: the heading changed, but the TOC's own entries STILL show the OLD text --
  // exactly what a maintainer's LIVE run measured (AddTableOfContents() never actually ran).
  const after = obsOf(renamedHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'toc-entries-do-not-reflect-current-headings');
});

test('verifyPrimitive: FAILS when entries exist but in the WRONG order relative to the headings', () => {
  const op = {};
  const twoHeadingsHtml = `<h1>First</h1><h1>Second</h1><p>Table of Contents placeholder</p>`;
  const before = obsOf(twoHeadingsHtml, { present: true, index: 2, gallery: 'TOC', entryTexts: ['First\t1', 'Second\t1'] });
  // entries present for both headings, but reversed -- "in order" must fail this.
  const after = obsOf(twoHeadingsHtml, { present: true, index: 2, gallery: 'TOC', entryTexts: ['Second\t1', 'First\t1'] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
});

test('verifyPrimitive: ok when there are no headings at all -- vacuously satisfied, never a false failure', () => {
  const op = {};
  const noHeadingHtml = `<p>Table of Contents placeholder</p><p>A body paragraph.</p>`;
  const before = obsOf(noHeadingHtml, { present: true, index: 0, gallery: 'TOC', entryTexts: [] });
  const after = obsOf(noHeadingHtml, { present: true, index: 0, gallery: 'TOC', entryTexts: [] });
  assert.equal(toc.verifyPrimitive(op, before, after).ok, true);
});

// ---- verifyPrimitive (L1), the "outside the TOC is preserved" half -----------------------------
// GH #422 v7: folded into verifyPrimitive (plan() now declares 'NONE', not 'PRIMITIVE_INTEGRAL' --
// the executor's own generic integral check used document.toc.index as a block POSITION, which it
// is not). GH #422 v8: "outside the TOC" is now identified by the inventory's own per-block `toc`
// structural marker (inventory.cjs's normalizeInventory, block.toc === true), never by a fixed
// index or a text match -- v7's own substring match against entryTexts also classified the
// source HEADING block as "inside the TOC" (see docx-gh422-s1-fields-toc-vm.test.cjs for the
// marker's own POZ/NEG cases, including that exact heading-vs-entry distinction).

test('verifyPrimitive: ok -- every block OUTSIDE the TOC\'s own entries is unchanged (a page-number-only entry change)', () => {
  const op = {};
  const beforeHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph.</p>`;
  const afterHtml = `<h1>${H1}</h1><p>${H1}\t2</p><p>A body paragraph.</p>`;
  const before = obsOf(beforeHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(afterHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t2`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('verifyPrimitive: FAILS if a block OUTSIDE the TOC\'s own entries changed as a side effect', () => {
  const op = {};
  const beforeHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph.</p>`;
  const afterHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph CORRUPTED.</p>`;
  const before = obsOf(beforeHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(afterHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'non-toc-content-changed');
});

// GH #422 v13 (the review decision, tracker comment #ref): a heading-rewrite step dispatched in
// the SAME task right before update_table_of_contents is the natural product usage this family
// must support -- before v13, the before/after window spans the WHOLE task (executor.cjs's own
// groupObservation), so the sibling step's own legitimate heading-text change landed inside the
// "outside the TOC" set and failed this check as a false 'non-toc-content-changed'.

test('verifyPrimitive: ok -- a heading rewritten by a SIBLING step in the same task, reflected in the refreshed entry, no longer fails as "non-toc-content-changed" (GH #422 v13)', () => {
  const op = {};
  const beforeHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph.</p>`;
  const afterHtml = `<h1>${H1} RENAMED</h1><p>${H1} RENAMED\t1</p><p>A body paragraph.</p>`;
  const before = obsOf(beforeHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(afterHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1} RENAMED\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

test('verifyPrimitive: still FAILS if an UNRELATED, non-heading block changed alongside a legitimate heading rename -- v13 narrows the exclusion to headings, it does not remove the check', () => {
  const op = {};
  const beforeHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph.</p>`;
  const afterHtml = `<h1>${H1} RENAMED</h1><p>${H1} RENAMED\t1</p><p>A body paragraph CORRUPTED.</p>`;
  const before = obsOf(beforeHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(afterHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1} RENAMED\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'non-toc-content-changed');
});

test('verifyPrimitive: FAILS when the heading COUNT changes (a heading disappeared) -- the refresh itself never adds/removes a heading, so this is the family\'s own defect, not a sibling\'s (GH #422 v13)', () => {
  const op = {};
  const twoHeadingsHtml = `<h1>First</h1><h1>Second</h1><p>Table of Contents placeholder</p>`;
  const oneHeadingHtml = `<h1>Second</h1><p>Table of Contents placeholder</p>`;
  const before = obsOf(twoHeadingsHtml, { present: true, index: 2, gallery: 'TOC', entryTexts: ['First\t1', 'Second\t1'] });
  // entries ALSO shrink to match -- entriesReflectHeadings alone would pass, headingCountUnchanged must catch it.
  const after = obsOf(oneHeadingHtml, { present: true, index: 2, gallery: 'TOC', entryTexts: ['Second\t1'] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'heading-count-changed');
  assert.equal(v.evidence.headingCountUnchanged, false);
});

test('verifyPrimitive: FAILS if the outside block count changed', () => {
  const op = {};
  const beforeHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph.</p>`;
  const afterHtml = `<h1>${H1}</h1><p>${H1}\t1</p>`;
  const before = obsOf(beforeHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(afterHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, false);
  assert.equal(v.evidence.reason, 'non-toc-content-changed');
});

test('verifyPrimitive: v7 gap vs v13\'s own accepted tradeoff -- a heading-text change matched by its own refreshed entry is now INDISTINGUISHABLE from a legitimate sibling rename, by construction, and this family no longer tries', () => {
  // v7's own substring match (`matchesAnyEntry`) classified the heading as "inside the TOC" too
  // (its text is always a prefix of its own entry), so a refresh that corrupted the heading's
  // own text, and then regenerated an entry reflecting that SAME corrupted text, used to pass
  // BOTH halves of L1. v8 fixed that WITHOUT losing detection, because `block.toc` never matches
  // a heading -- the heading stayed in "outside", so a corrupted heading vs. its BEFORE state
  // was still compared and caught.
  // GH #422 v13 (the review decision, tracker comment #ref) deliberately gives this UP: a
  // heading rewritten by a SIBLING step in the SAME task is the natural product usage this
  // family must support, and from before/after snapshots ALONE, "a sibling step legitimately
  // renamed the heading, then the refresh correctly reflects it" and "the refresh itself wrote
  // garbage into the heading, then reflects ITS OWN garbage" are the SAME data shape -- no
  // before/after-only check can tell them apart without the task's own touched/sibling info,
  // which v13 explicitly does NOT add (a maintainer's own stated reason: the refresh mechanism itself
  // -- AddTableOfContents() -- structurally never writes paragraph text, only the TOC's own
  // content control, so "the refresh corrupts a heading" is not a reachable failure mode of
  // THIS family's own dispatch; headingCountUnchanged below still catches the one thing the
  // refresh call COULD do wrong on its own -- silently add or remove a heading paragraph).
  const op = {};
  const beforeHtml = `<h1>${H1}</h1><p>${H1}\t1</p><p>A body paragraph.</p>`;
  const afterHtml = `<h1>${H1} RENAMED</h1><p>${H1} RENAMED\t1</p><p>A body paragraph.</p>`;
  const before = obsOf(beforeHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1}\t1`] });
  const after = obsOf(afterHtml, { present: true, index: 1, gallery: 'TOC', entryTexts: [`${H1} RENAMED\t1`] });
  const v = toc.verifyPrimitive(op, before, after);
  assert.equal(v.ok, true, JSON.stringify(v.evidence));
});

// ---- wholeTaskChecks (L2) / producedText ---------------------------------------------------------

test('wholeTaskChecks: one named check, true only when the TOC remains identifiable', () => {
  const op = { id: 's0' };
  const pass = toc.wholeTaskChecks(op, obsOf(BODY, { present: true, index: 1, gallery: 'TOC' }));
  assert.equal(pass.length, 1);
  assert.equal(pass[0].ok, true);
  const fail = toc.wholeTaskChecks(op, obsOf(BODY, null));
  assert.equal(fail[0].ok, false);
});

test('producedText: always null -- the TOC\'s own rendered text is not addressed through this family', () => {
  assert.equal(toc.producedText({}, { index: 1 }), null);
});

// ---- commandBody mechanism (vm.Script, a minimal fake editor) -----------------------------------
// GH #422 v6 (a maintainer's own U4 LIVE review, point 1): v5's own `doc.GetTableOfContents()` guard
// measured LIVE as a method this engine does NOT have -- every real call fell through "no
// getter" and AddTableOfContents() never ran at all. The guard is now the SAME docPartObj/
// docPartGallery content-control walk docx-driver.cjs's own `propertyQuery()` uses for
// `document.toc` (GH #422 S1), re-measured in-session rather than reused by import (a DIFFERENT
// vm/sandbox context -- see the file-level comment). GH #422 v6 (a maintainer's own U4 LIVE review,
// point 2): the body now returns `{ok:true}`/`{ok:false,reason}` -- the `publicReceipt` shape
// `lower()` now wires in -- never a bare string the driver would otherwise read as success.

function fakeDocWithToc(hasToc) {
  const calls = { addTableOfContents: 0, addedArgs: [] };
  const cc = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'Table of Contents' } } }) };
  const doc = {
    GetAllContentControls: () => (hasToc ? [cc] : []),
    AddTableOfContents: (...args) => { calls.addTableOfContents += 1; calls.addedArgs.push(args); },
  };
  return { ctx: { Api: { GetDocument: () => doc } }, calls };
}

function runCommand(ctx, body) {
  return vm.runInNewContext(`(function(){ ${body} })()`, ctx);
}

test('commandBody: calls AddTableOfContents() with ZERO arguments, returns {ok:true}, when a TOC is confirmed present', () => {
  const { ctx, calls } = fakeDocWithToc(true);
  const body = toc.commandBody({ tocIndex: 1 });
  assert.doesNotMatch(body, /AddTableOfContents\(null\)/, 'must never pass null -- GH #398\'s own measured throw');
  assert.match(body, /doc\.AddTableOfContents\(\)/, 'must call with zero arguments');
  const result = runCommand(ctx, body);
  assert.equal(result.ok, true);
  assert.equal(Object.keys(result).length, 1, 'no extra fields on success');
  assert.equal(calls.addTableOfContents, 1);
  assert.deepEqual(calls.addedArgs, [[]], 'zero arguments, every call');
});

test('commandBody: refuses by name, never calls AddTableOfContents(), when no content control exposes the docPartObj/docPartGallery marker', () => {
  const { ctx, calls } = fakeDocWithToc(false);
  const body = toc.commandBody({ tocIndex: 1 });
  const result = runCommand(ctx, body);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'table-of-contents-not-identifiable-in-session');
  assert.equal(calls.addTableOfContents, 0, 'never calls the refresh blind -- that would BUILD a new TOC');
});

test('commandBody: refuses by name when GetAllContentControls is not even present on this engine surface', () => {
  const doc = { AddTableOfContents: () => {} };
  const ctx = { Api: { GetDocument: () => doc } };
  const body = toc.commandBody({ tocIndex: 1 });
  const result = runCommand(ctx, body);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'table-of-contents-not-identifiable-in-session');
});

test('commandBody: skips a content control whose ToJSON throws and still finds the marker on a LATER control', () => {
  const calls = { addTableOfContents: 0 };
  const bad = { ToJSON: () => { throw new Error('boom'); } };
  const good = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'TOC' } } }) };
  const doc = { GetAllContentControls: () => [bad, good], AddTableOfContents: () => { calls.addTableOfContents += 1; } };
  const ctx = { Api: { GetDocument: () => doc } };
  const body = toc.commandBody({ tocIndex: 1 });
  const result = runCommand(ctx, body);
  assert.equal(result.ok, true);
  assert.equal(calls.addTableOfContents, 1);
});

test('commandBody: a throw inside AddTableOfContents() itself is caught and named, never propagated', () => {
  const cc = { ToJSON: () => ({ sdtPr: { docPartObj: { docPartGallery: 'TOC' } } }) };
  const doc = { GetAllContentControls: () => [cc], AddTableOfContents: () => { throw new Error('boom'); } };
  const ctx = { Api: { GetDocument: () => doc } };
  const body = toc.commandBody({ tocIndex: 1 });
  const result = runCommand(ctx, body);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'table-of-contents-update-threw');
});
